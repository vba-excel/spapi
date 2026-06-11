// spapi/attachments_raw.go
package spapi

import (
	"bytes"
	"context"
	"encoding/json"
	"fmt"
	"io"
	"net/http"
	"net/url"
	"strings"
	"time"
)

// resposta do /_api/contextinfo (odata=verbose)
type requestDigestResponse struct {
	D struct {
		GetContextWebInformation struct {
			FormDigestValue string `json:"FormDigestValue"`
		} `json:"GetContextWebInformation"`
	} `json:"d"`
}

// AddAttachmentRaw faz upload de um anexo via REST “raw”, aceitando io.Reader.
// - listName: título da lista OU caminho server-relative (ex.: "/sites/XYZ/Lists/MinhaLista")
// - itemID: ID do item
// - fileName: nome do ficheiro no SharePoint
// - r: conteúdo do anexo
func (s *SPService) AddAttachmentRaw(
	ctx context.Context,
	listName string,
	itemID int,
	fileName string,
	r io.Reader,
) (AttachmentInfo, error) {

	var zero AttachmentInfo
	if listName == "" || itemID <= 0 || fileName == "" {
		return zero, fmt.Errorf("AddAttachmentRaw: argumentos inválidos")
	}
	if err := ctxAlive(ctx); err != nil {
		return zero, err
	}

	base := strings.TrimRight(s.spClient.AuthCnfg.GetSiteURL(), "/")

	digest, err := s.getRequestDigest(ctx)
	if err != nil {
		return zero, fmt.Errorf("AddAttachmentRaw: obter digest: %w", err)
	}

	escapedTitle := odataEscape(listName)
	escapedName := odataEscape(fileName)

	// Construção do endpoint (título vs caminho server-relative)
	var endpoint string
	if isLikelyPath(listName) {
		// /_api/web/GetList(@v)/items(ID)/AttachmentFiles/add(FileName='...')
		// com @v='server-relative-path' (url-escaped)
		v := url.QueryEscape(listName)
		endpoint = fmt.Sprintf(
			"%s/_api/web/GetList(@v)/items(%d)/AttachmentFiles/add(FileName='%s')?@v='%s'",
			base, itemID, escapedName, v,
		)
	} else {
		// /_api/web/lists/getbytitle('...')/items(ID)/AttachmentFiles/add(FileName='...')
		endpoint = fmt.Sprintf(
			"%s/_api/web/lists/getbytitle('%s')/items(%d)/AttachmentFiles/add(FileName='%s')",
			base, escapedTitle, itemID, escapedName,
		)
	}

	// Lemos o reader para []byte para garantir Content-Length (SharePoint é picuinhas…)
	data, err := io.ReadAll(r)
	if err != nil {
		return zero, fmt.Errorf("AddAttachmentRaw: ler conteúdo: %w", err)
	}
	reqBody := bytes.NewReader(data)

	headers := map[string]string{
		"Accept":          "application/json;odata=verbose",
		"Content-Type":    "application/octet-stream",
		"X-RequestDigest": digest,
	}

	// Opcional: remover antes, se quiser garantir substituição
	_ = s.listHandle(listName).Items().GetByID(itemID).Attachments().GetByName(fileName).Delete()

	body, code, err := s.doAuthed(ctx, http.MethodPost, endpoint, headers, reqBody)
	if err != nil {
		return zero, err
	}
	if code < 200 || code >= 300 {
		return zero, fmt.Errorf("AddAttachmentRaw: HTTP %d: %s", code, string(body))
	}

	// resposta típica:
	// { "d": { "ServerRelativeUrl": "...", "FileName": "..." } }
	var parsed struct {
		D struct {
			ServerRelativeURL string `json:"ServerRelativeUrl"`
			FileName          string `json:"FileName"`
		} `json:"d"`
	}
	if err := json.Unmarshal(body, &parsed); err != nil {
		// alguns tenants podem devolver corpo mínimo; devolvemos pelo menos o FileName
		return AttachmentInfo{
			FileName:          fileName,
			ServerRelativeURL: "",
		}, nil
	}

	return AttachmentInfo{
		FileName:          parsed.D.FileName,
		ServerRelativeURL: parsed.D.ServerRelativeURL,
	}, nil
}

// getRequestDigest: POST /_api/contextinfo
func (s *SPService) getRequestDigest(ctx context.Context) (string, error) {
	base := strings.TrimRight(s.spClient.AuthCnfg.GetSiteURL(), "/")
	u := base + "/_api/contextinfo"

	headers := map[string]string{
		"Accept":       "application/json;odata=verbose",
		"Content-Type": "application/json;odata=verbose",
	}
	body, code, err := s.doAuthed(ctx, http.MethodPost, u, headers, bytes.NewReader([]byte("{}")))
	if err != nil {
		return "", err
	}
	if code == 403 {
		return "", fmt.Errorf("contextinfo: 403 Forbidden")
	}
	if code < 200 || code >= 300 {
		return "", fmt.Errorf("contextinfo: HTTP %d: %s", code, string(body))
	}

	var parsed requestDigestResponse
	if err := json.Unmarshal(body, &parsed); err != nil {
		return "", fmt.Errorf("contextinfo: decode: %w", err)
	}
	return parsed.D.GetContextWebInformation.FormDigestValue, nil
}

// doAuthed: aplica autenticação gosip e envia pedido
func (s *SPService) doAuthed(
	ctx context.Context,
	method, urlStr string,
	headers map[string]string,
	body io.Reader,
) ([]byte, int, error) {

	req, err := http.NewRequestWithContext(ctx, method, urlStr, body)
	if err != nil {
		return nil, 0, err
	}
	for k, v := range headers {
		req.Header.Set(k, v)
	}

	// muito importante: SetAuth em TODAS as requests
	if err := s.spClient.AuthCnfg.SetAuth(req, s.spClient); err != nil {
		return nil, 0, fmt.Errorf("autenticação: %w", err)
	}

	httpClient := s.spClient.Client
	if httpClient.Timeout == 0 {
		httpClient.Timeout = 60 * time.Second
	}

	resp, err := httpClient.Do(req)
	if err != nil {
		return nil, 0, err
	}
	defer resp.Body.Close()

	b, err := io.ReadAll(resp.Body)
	if err != nil {
		return nil, resp.StatusCode, err
	}
	return b, resp.StatusCode, nil
}

// OData escape (duplica apóstrofos)
func odataEscape(s string) string {
	return strings.ReplaceAll(s, "'", "''")
}

// heurística simples: parece caminho server-relative?
func isLikelyPath(name string) bool {
	n := strings.TrimSpace(name)
	return strings.HasPrefix(n, "/") || strings.Contains(n, "/") || strings.HasPrefix(n, "{")
}
