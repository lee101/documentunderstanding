package documentunderstanding

import (
	"bytes"
	"encoding/csv"
	"encoding/json"
	"io"
	"path/filepath"
	"regexp"
	"strings"

	"github.com/ledongthuc/pdf"
	"github.com/nguyenthenguyen/docx"
	"golang.org/x/net/html"
)

type Document struct {
	Content     string
	ContentType string
	Metadata    map[string]string
}

type ChunkOptions struct {
	MaxChunkSize int
	Overlap      int
}

func DefaultChunkOptions() ChunkOptions {
	return ChunkOptions{MaxChunkSize: 1000, Overlap: 100}
}

var mimeTypes = map[string]string{
	".pdf":  "application/pdf",
	".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
	".doc":  "application/msword",
	".html": "text/html",
	".htm":  "text/html",
	".txt":  "text/plain",
	".md":   "text/markdown",
	".csv":  "text/csv",
	".json": "application/json",
	".xml":  "application/xml",
	".rtf":  "application/rtf",
}

func DetectContentType(filename string) string {
	ext := strings.ToLower(filepath.Ext(filename))
	if ct, ok := mimeTypes[ext]; ok {
		return ct
	}
	return "text/plain"
}

func ParseBytes(data []byte, contentType string) (*Document, error) {
	var content string
	var err error

	switch contentType {
	case "application/pdf":
		content, err = parsePDF(data)
	case "application/vnd.openxmlformats-officedocument.wordprocessingml.document":
		content, err = parseDOCX(data)
	case "text/html":
		content, err = parseHTML(data)
	case "text/csv":
		content, err = parseCSV(data)
	case "application/json":
		content, err = parseJSON(data)
	default:
		content = string(data)
	}

	if err != nil {
		return nil, err
	}

	content = cleanText(content)
	return &Document{Content: content, ContentType: contentType, Metadata: make(map[string]string)}, nil
}

func parsePDF(data []byte) (string, error) {
	r, err := pdf.NewReader(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return "", err
	}

	var sb strings.Builder
	for i := 1; i <= r.NumPage(); i++ {
		p := r.Page(i)
		if p.V.IsNull() {
			continue
		}
		text, err := p.GetPlainText(nil)
		if err != nil {
			continue
		}
		sb.WriteString(text)
		sb.WriteString("\n")
	}
	return sb.String(), nil
}

func parseDOCX(data []byte) (string, error) {
	r, err := docx.ReadDocxFromMemory(bytes.NewReader(data), int64(len(data)))
	if err != nil {
		return "", err
	}
	defer r.Close()

	content := r.Editable().GetContent()
	content = stripXMLTags(content)
	return content, nil
}

func parseHTML(data []byte) (string, error) {
	doc, err := html.Parse(bytes.NewReader(data))
	if err != nil {
		return "", err
	}
	return extractText(doc), nil
}

func extractText(n *html.Node) string {
	if n.Type == html.TextNode {
		return n.Data
	}
	if n.Type == html.ElementNode {
		switch n.Data {
		case "script", "style", "noscript", "head", "meta", "link":
			return ""
		}
	}
	var sb strings.Builder
	for c := n.FirstChild; c != nil; c = c.NextSibling {
		sb.WriteString(extractText(c))
		if c.Type == html.ElementNode {
			switch c.Data {
			case "p", "div", "br", "li", "h1", "h2", "h3", "h4", "h5", "h6", "tr":
				sb.WriteString("\n")
			}
		}
	}
	return sb.String()
}

func parseCSV(data []byte) (string, error) {
	r := csv.NewReader(bytes.NewReader(data))
	records, err := r.ReadAll()
	if err != nil {
		return "", err
	}
	var sb strings.Builder
	for _, row := range records {
		sb.WriteString(strings.Join(row, " | "))
		sb.WriteString("\n")
	}
	return sb.String(), nil
}

func parseJSON(data []byte) (string, error) {
	var obj interface{}
	if err := json.Unmarshal(data, &obj); err != nil {
		return string(data), nil
	}
	return flattenJSON("", obj), nil
}

func flattenJSON(prefix string, v interface{}) string {
	var sb strings.Builder
	switch val := v.(type) {
	case map[string]interface{}:
		for k, v := range val {
			key := k
			if prefix != "" {
				key = prefix + "." + k
			}
			sb.WriteString(flattenJSON(key, v))
		}
	case []interface{}:
		for i, v := range val {
			sb.WriteString(flattenJSON(prefix, v))
			if i < len(val)-1 {
				sb.WriteString("\n")
			}
		}
	case string:
		if prefix != "" {
			sb.WriteString(prefix + ": ")
		}
		sb.WriteString(val)
		sb.WriteString("\n")
	default:
		if prefix != "" {
			sb.WriteString(prefix + ": ")
		}
		formatted, _ := json.Marshal(val)
		sb.WriteString(string(formatted))
		sb.WriteString("\n")
	}
	return sb.String()
}

var xmlTagRegex = regexp.MustCompile(`<[^>]+>`)
var multiSpaceRegex = regexp.MustCompile(`\s+`)
var multiNewlineRegex = regexp.MustCompile(`\n{3,}`)

func stripXMLTags(s string) string {
	return xmlTagRegex.ReplaceAllString(s, " ")
}

func cleanText(s string) string {
	s = strings.TrimSpace(s)
	s = multiSpaceRegex.ReplaceAllString(s, " ")
	s = multiNewlineRegex.ReplaceAllString(s, "\n\n")
	return s
}

func Chunk(content string, opts ChunkOptions) []string {
	if len(content) <= opts.MaxChunkSize {
		return []string{content}
	}

	var chunks []string
	sentences := splitSentences(content)
	var current strings.Builder

	for _, sent := range sentences {
		if current.Len()+len(sent) > opts.MaxChunkSize && current.Len() > 0 {
			chunks = append(chunks, strings.TrimSpace(current.String()))
			overlap := getOverlapText(current.String(), opts.Overlap)
			current.Reset()
			current.WriteString(overlap)
		}
		current.WriteString(sent)
		current.WriteString(" ")
	}

	if current.Len() > 0 {
		chunks = append(chunks, strings.TrimSpace(current.String()))
	}

	if len(chunks) == 0 {
		return byteChunk(content, opts)
	}
	return chunks
}

func splitSentences(text string) []string {
	re := regexp.MustCompile(`[.!?]+\s+`)
	parts := re.Split(text, -1)
	matches := re.FindAllString(text, -1)

	var result []string
	for i, p := range parts {
		if p == "" {
			continue
		}
		sent := p
		if i < len(matches) {
			sent += matches[i]
		}
		result = append(result, sent)
	}
	return result
}

func getOverlapText(text string, size int) string {
	if len(text) <= size {
		return text
	}
	start := len(text) - size
	spaceIdx := strings.Index(text[start:], " ")
	if spaceIdx != -1 {
		start += spaceIdx + 1
	}
	return text[start:]
}

func byteChunk(content string, opts ChunkOptions) []string {
	var chunks []string
	for i := 0; i < len(content); i += opts.MaxChunkSize - opts.Overlap {
		end := i + opts.MaxChunkSize
		if end > len(content) {
			end = len(content)
		}
		chunks = append(chunks, content[i:end])
		if end == len(content) {
			break
		}
	}
	return chunks
}

func Parse(r io.Reader, filename string) (*Document, error) {
	data, err := io.ReadAll(r)
	if err != nil {
		return nil, err
	}
	return ParseBytes(data, DetectContentType(filename))
}

func ParseAndChunk(r io.Reader, filename string, opts ChunkOptions) ([]string, error) {
	doc, err := Parse(r, filename)
	if err != nil {
		return nil, err
	}
	return Chunk(doc.Content, opts), nil
}
