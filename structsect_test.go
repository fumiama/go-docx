package docx_test

import (
	"archive/zip"
	"bytes"
	"encoding/xml"
	"io/fs"
	"reflect"
	"testing"

	"github.com/fumiama/go-docx"
)

const sectionDocument = `<w:document xmlns:w="` + docx.XMLNS_W + `" xmlns:rel="` + docx.XMLNS_R + `" xmlns:x="urn:other">
	<w:body>
		<w:p><w:pPr><w:sectPr>
			<w:headerReference x:id="other" rel:id="rId7" w:type="default"/>
			<w:headerReference rel:id="rId8" w:type="first"/>
			<w:headerReference rel:id="rId9" w:type="even"/>
			<w:footerReference rel:id="rId10" w:type="default"/>
			<w:footerReference rel:id="rId11" w:type="first"/>
			<w:footerReference rel:id="rId12" w:type="even"/>
			<w:pgSz w:w="210mm" w:h="297mm"/>
			<w:pgMar w:left="1in"/>
			<w:cols w:space="36pt"><w:col w:w="3600"/><w:col w:w="4800"/></w:cols>
			<w:titlePg/>
		</w:sectPr></w:pPr></w:p>
		<w:p><w:pPr><w:sectPr/></w:pPr></w:p>
		<w:sectPr>
			<w:headerReference rel:id="rId13" w:type="default"/>
			<w:type w:val="oddPage"/>
			<w:pgSz w:w="12240" w:h="15840"/>
			<w:titlePg w:val="0"/>
		</w:sectPr>
	</w:body></w:document>`

func parseSections(t *testing.T) *docx.Docx {
	t.Helper()
	var in bytes.Buffer
	zw := zip.NewWriter(&in)
	w, err := zw.Create("word/document.xml")
	if err != nil {
		t.Fatal(err)
	}
	if _, err := w.Write([]byte(sectionDocument)); err != nil {
		t.Fatal(err)
	}
	if err := zw.Close(); err != nil {
		t.Fatal(err)
	}
	doc, err := docx.Parse(bytes.NewReader(in.Bytes()), int64(in.Len()))
	if err != nil {
		t.Fatal(err)
	}
	return doc
}

func TestSectionReferencesRoundTrip(t *testing.T) {
	doc := parseSections(t)

	items := doc.Document.Body.Items
	items[0].(*docx.Paragraph).Style("Heading1").AddText("updated")
	items[2].(*docx.SectPr).PgSz.W = 11000

	saved := savedDocumentXML(t, doc)
	for _, want := range []string{`w:w="210mm"`, `w:h="297mm"`, `w:left="1in"`, `w:space="36pt"`,
		`w:w="3600"`, `w:w="4800"`, `w:w="11000"`, "Heading1", "updated"} {
		if !bytes.Contains(saved, []byte(want)) {
			t.Errorf("lost %q in %s", want, saved)
		}
	}
	// Check the saved XML independently, including the empty section that inherits its references.
	type reference struct {
		Type string `xml:"http://schemas.openxmlformats.org/wordprocessingml/2006/main type,attr"`
		ID   string `xml:"http://schemas.openxmlformats.org/officeDocument/2006/relationships id,attr"`
	}
	type value struct {
		Val string `xml:"http://schemas.openxmlformats.org/wordprocessingml/2006/main val,attr"`
	}
	type section struct {
		Headers []reference `xml:"headerReference"`
		Footers []reference `xml:"footerReference"`
		Type    *value      `xml:"type"`
		TitlePg *value      `xml:"titlePg"`
	}
	type sections struct {
		Breaks []section `xml:"body>p>pPr>sectPr"`
		Final  *section  `xml:"body>sectPr"`
	}
	var want, got sections
	if err := xml.Unmarshal([]byte(sectionDocument), &want); err != nil {
		t.Fatal(err)
	}
	if err := xml.Unmarshal(saved, &got); err != nil {
		t.Fatal(err)
	}
	if !reflect.DeepEqual(got, want) {
		t.Errorf("section references changed after saving: %s", saved)
	}
}

func TestSectionBreakWithoutFormatting(t *testing.T) {
	doc := parseSections(t)
	p := doc.Document.Body.Items[0].(*docx.Paragraph)
	p.Properties = nil
	saved := savedDocumentXML(t, doc)
	if !bytes.Contains(saved, []byte("<w:pPr><w:sectPr><w:headerReference")) || !bytes.Contains(saved, []byte("rId7")) {
		t.Errorf("lost section after clearing paragraph formatting: %s", saved)
	}
	if p.Properties != nil {
		t.Error("saving modified the source paragraph")
	}
}

func TestSectionReferencesStayInPackage(t *testing.T) {
	doc := parseSections(t)
	before := savedDocumentXML(t, doc)
	// Copies have their own relationship IDs. Dropping references there must
	// not change either the paragraph or the final section in the source.
	parts := doc.SplitByParagraph(func(*docx.Paragraph) bool { return false })
	if len(parts) != 1 {
		t.Fatalf("got %d parts, want 1", len(parts))
	}
	appended := docx.New().WithDefaultTheme()
	appended.AppendFile(doc)
	loaded := docx.LoadBodyItems(doc.Document.Body.Items, nil).WithDefaultTheme()
	assigned := parseSections(t)
	assigned.Document.Body = doc.Document.Body
	for _, copied := range []*docx.Docx{parts[0], appended, loaded, assigned} {
		saved := savedDocumentXML(t, copied)
		if bytes.Contains(saved, []byte("headerReference")) || bytes.Contains(saved, []byte("footerReference")) {
			t.Errorf("copied a reference without its relationship: %s", saved)
		}
	}

	if !bytes.Equal(before, savedDocumentXML(t, doc)) {
		t.Error("copying changed the original sections")
	}
	replaced := savedDocumentXML(t, doc.WithDefaultTheme())
	if bytes.Contains(replaced, []byte("Reference")) || bytes.Count(replaced, []byte("<w:sectPr>")) != 3 {
		t.Errorf("replacing the template must keep breaks without stale references: %s", replaced)
	}
}

func TestEmbeddedBodyXML(t *testing.T) {
	type extendedBody struct {
		docx.Body
		Metadata string
	}
	data, err := xml.Marshal(extendedBody{Metadata: "keep"})
	if err != nil {
		t.Fatal(err)
	}
	if !bytes.Contains(data, []byte("<Metadata>keep</Metadata>")) {
		t.Errorf("lost outer field: %s", data)
	}
}

func savedDocumentXML(t *testing.T, doc *docx.Docx) []byte {
	t.Helper()
	var out bytes.Buffer
	if _, err := doc.WriteTo(&out); err != nil {
		t.Fatal(err)
	}
	zr, err := zip.NewReader(bytes.NewReader(out.Bytes()), int64(out.Len()))
	if err != nil {
		t.Fatal(err)
	}
	saved, err := fs.ReadFile(zr, "word/document.xml")
	if err != nil {
		t.Fatal(err)
	}
	return saved
}
