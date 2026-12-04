/** Minimal WordprocessingML builders + flat-OPC packaging for insertOoxml. */

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

export function xmlEscape(s: string): string {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

/** Wraps `<w:body>` children in a flat-OPC package with just /_rels/.rels and /word/document.xml. */
export function flatOpc(bodyXml: string): string {
  return (
    '<?xml version="1.0" standalone="yes"?>' +
    '<?mso-application progid="Word.Document"?>' +
    '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
    '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">' +
    "<pkg:xmlData>" +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
    "</Relationships>" +
    "</pkg:xmlData>" +
    "</pkg:part>" +
    '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">' +
    "<pkg:xmlData>" +
    `<w:document xmlns:w="${W_NS}"><w:body>${bodyXml}</w:body></w:document>` +
    "</pkg:xmlData>" +
    "</pkg:part>" +
    "</pkg:package>"
  );
}

export function para(...runs: string[]): string {
  return `<w:p>${runs.join("")}</w:p>`;
}

export function run(text: string, rPr = ""): string {
  return `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ""}<w:t xml:space="preserve">${xmlEscape(text)}</w:t></w:r>`;
}

export function hiddenRun(text: string): string {
  return run(text, "<w:vanish/>");
}

export interface RevisionMeta {
  id: number;
  author: string;
  date: string;
}

function revAttrs(m: RevisionMeta): string {
  return `w:id="${m.id}" w:author="${xmlEscape(m.author)}" w:date="${m.date}"`;
}

export function ins(m: RevisionMeta, text: string): string {
  return `<w:ins ${revAttrs(m)}>${run(text)}</w:ins>`;
}

export function del(m: RevisionMeta, text: string): string {
  return `<w:del ${revAttrs(m)}><w:r><w:delText xml:space="preserve">${xmlEscape(text)}</w:delText></w:r></w:del>`;
}

/** A complex field: begin / instrText / separate / cached result / end. */
export function complexField(instr: string, result: string): string {
  return (
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
    `<w:r><w:instrText xml:space="preserve">${xmlEscape(instr)}</w:instrText></w:r>` +
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
    run(result) +
    '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
  );
}
