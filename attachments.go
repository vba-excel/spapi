// spapi/attachments.go
package spapi

import (
	"bytes"
	"context"
	"fmt"
	"io"
	"net/url"
	"strings"
)

// AttachmentInfo é um DTO minimal com o que o SP expõe para anexos de item.
type AttachmentInfo struct {
	FileName          string `json:"fileName"`
	ServerRelativeURL string `json:"serverRelativeUrl"`
}

type ListInfo struct {
	Title             string
	BaseTemplate      int
	EnableAttachments bool
}

func (s *SPService) GetListInfo(ctx context.Context, listName string) (*ListInfo, error) {
	if err := ctxAlive(ctx); err != nil { return nil, err }
	l := s.listHandle(listName)
	// pedimos só os campos necessários
	meta, err := l.Select("Title,BaseTemplate,EnableAttachments").Get()
	if err != nil { return nil, err }
	d := meta.Data()
	return &ListInfo{
		Title:             d.Title,
		BaseTemplate:      d.BaseTemplate,
		EnableAttachments: d.EnableAttachments,
	}, nil
}

// ListAttachments devolve a lista de anexos de um item.
func (s *SPService) ListAttachments(ctx context.Context, listName string, itemID int) ([]AttachmentInfo, error) {
	if listName == "" {
		return nil, fmt.Errorf("ListAttachments: listName vazio")
	}
	if itemID <= 0 {
		return nil, fmt.Errorf("ListAttachments: itemID inválido")
	}
	if err := ctxAlive(ctx); err != nil {
		return nil, err
	}

	item := s.listHandle(listName).Items().GetByID(itemID)
	resp, err := item.Attachments().Get()
	if err != nil {
		return nil, err
	}

	out := make([]AttachmentInfo, 0)
	for _, att := range resp.Data() {
		d := att.Data()
		out = append(out, AttachmentInfo{
			FileName:          d.FileName,
			ServerRelativeURL: d.ServerRelativeURL,
		})
	}
	return out, nil
}

// AddAttachment adiciona (ou substitui) um anexo ao item.
func (s *SPService) AddAttachment(ctx context.Context, listName string, itemID int, fileName string, r io.Reader) (AttachmentInfo, error) {
	if listName == "" {
		return AttachmentInfo{}, fmt.Errorf("AddAttachment: listName vazio")
	}
	if itemID <= 0 {
		return AttachmentInfo{}, fmt.Errorf("AddAttachment: itemID inválido")
	}
	if strings.TrimSpace(fileName) == "" {
		return AttachmentInfo{}, fmt.Errorf("AddAttachment: fileName vazio")
	}
	if r == nil {
		return AttachmentInfo{}, fmt.Errorf("AddAttachment: reader nulo")
	}
	if err := ctxAlive(ctx); err != nil {
		return AttachmentInfo{}, err
	}

	li, err := s.GetListInfo(ctx, listName)
	if err != nil {
		return AttachmentInfo{}, fmt.Errorf("obter info da lista: %w", err)
	}
	if li.BaseTemplate == 101 {
		return AttachmentInfo{}, fmt.Errorf(
			"‘%s’ é uma biblioteca de documentos (template 101): itens de biblioteca não suportam anexos. " +
				"Faz upload do ficheiro para a biblioteca ou usa um campo hiperligação.",
			li.Title,
		)
	}
	if !li.EnableAttachments {
		return AttachmentInfo{}, fmt.Errorf(
			"anexos estão desativados na lista ‘%s’. Ativa em List settings → Advanced settings → Attachments, " +
				"ou via API definindo EnableAttachments=true.",
			li.Title,
		)
	}

	// Lemos o reader para []byte para garantir Content-Length (SharePoint é picuinhas…)
	data, err := io.ReadAll(r)
	if err != nil {
		return AttachmentInfo{}, fmt.Errorf("AddAttachment: ler conteúdo: %w", err)
	}
	content := bytes.NewReader(data)

	item := s.listHandle(listName).Items().GetByID(itemID)
	// Opcional: remover antes, se quiser garantir substituição (Não há versionamento)
	_ = item.Attachments().GetByName(fileName).Delete()
	resp, err := item.Attachments().Add(fileName, content)

	if err != nil {
		return AttachmentInfo{}, err
	}
	d := resp.Data()
	return AttachmentInfo{
		FileName:          d.FileName,
		ServerRelativeURL: d.ServerRelativeURL,
	}, nil
}

// DownloadAttachment devolve o conteúdo do anexo (bytes) por nome.
func (s *SPService) DownloadAttachment(ctx context.Context, listName string, itemID int, fileName string) ([]byte, error) {
	if listName == "" {
		return nil, fmt.Errorf("DownloadAttachment: listName vazio")
	}
	if itemID <= 0 {
		return nil, fmt.Errorf("DownloadAttachment: itemID inválido")
	}
	if strings.TrimSpace(fileName) == "" {
		return nil, fmt.Errorf("DownloadAttachment: fileName vazio")
	}
	if err := ctxAlive(ctx); err != nil {
		return nil, err
	}

	item := s.listHandle(listName).Items().GetByID(itemID)
	return item.Attachments().GetByName(fileName).Download()
}

// DownloadAttachmentReader devolve um stream (io.ReadCloser) do anexo por nome.
func (s *SPService) DownloadAttachmentReader(ctx context.Context, listName string, itemID int, fileName string) (io.ReadCloser, error) {
	if listName == "" {
		return nil, fmt.Errorf("DownloadAttachmentReader: listName vazio")
	}
	if itemID <= 0 {
		return nil, fmt.Errorf("DownloadAttachmentReader: itemID inválido")
	}
	if strings.TrimSpace(fileName) == "" {
		return nil, fmt.Errorf("DownloadAttachmentReader: fileName vazio")
	}
	if err := ctxAlive(ctx); err != nil {
		return nil, err
	}

	item := s.listHandle(listName).Items().GetByID(itemID)
	// IMPORTANTE: método é GetReader(), não Reader()
	return item.Attachments().GetByName(fileName).GetReader()
}

// DeleteAttachment remove um anexo por nome.
func (s *SPService) DeleteAttachment(ctx context.Context, listName string, itemID int, fileName string) error {
	if listName == "" {
		return fmt.Errorf("DeleteAttachment: listName vazio")
	}
	if itemID <= 0 {
		return fmt.Errorf("DeleteAttachment: itemID inválido")
	}
	if strings.TrimSpace(fileName) == "" {
		return fmt.Errorf("DeleteAttachment: fileName vazio")
	}
	if err := ctxAlive(ctx); err != nil {
		return err
	}

	item := s.listHandle(listName).Items().GetByID(itemID)
	return item.Attachments().GetByName(fileName).Delete()
}

// DownloadByURL faz download (bytes) de um ficheiro via URL absoluto ou server-relative.
// Aceita:
//   - Absoluto: https://tenant.sharepoint.com/sites/X/Lists/…/Attachments/1/foo.txt
//   - Server-relative: /sites/X/Lists/…/Attachments/1/foo.txt
func (s *SPService) DownloadByURL(ctx context.Context, urlOrPath string) ([]byte, error) {
	if strings.TrimSpace(urlOrPath) == "" {
		return nil, fmt.Errorf("DownloadByURL: urlOrPath vazio")
	}
	if err := ctxAlive(ctx); err != nil {
		return nil, err
	}

	rel := toServerRelative(urlOrPath)
	return s.sp.Web().GetFile(rel).Download()
}

// DownloadByURLReader devolve um stream do ficheiro via URL absoluto ou server-relative.
func (s *SPService) DownloadByURLReader(ctx context.Context, urlOrPath string) (io.ReadCloser, error) {
	if strings.TrimSpace(urlOrPath) == "" {
		return nil, fmt.Errorf("DownloadByURLReader: urlOrPath vazio")
	}
	if err := ctxAlive(ctx); err != nil {
		return nil, err
	}

	rel := toServerRelative(urlOrPath)
	return s.sp.Web().GetFile(rel).GetReader()
}

// toServerRelative converte absoluto -> server-relative. Mantém se já começar por "/".
func toServerRelative(u string) string {
	u = strings.TrimSpace(u)
	if u == "" {
		return u
	}
	if strings.HasPrefix(u, "/") {
		return u
	}
	// "sites/…" → força prefixo "/"
	if !strings.HasPrefix(u, "http://") && !strings.HasPrefix(u, "https://") {
		return "/" + u
	}
	// absoluto → extrair .Path
	parsed, err := url.Parse(u)
	if err != nil {
		return u
	}
	if parsed.Path == "" {
		return "/"
	}
	return parsed.Path
}
