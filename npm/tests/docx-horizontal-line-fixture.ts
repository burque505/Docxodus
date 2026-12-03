import { R_NS, storedZip, W_NS, xml } from './docx-zip.js';

/** Word's horizontal line (a VML rectangle marked o:hr), twice, before a paragraph's text in the same paragraph, as
 *  Word leaves an HTML page's <hr> lines; then a plain paragraph. */
export function horizontalLineDocx(): Uint8Array {
  const line = '<w:r><w:pict><v:rect xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" ' +
    'style="width:0;height:1.5pt" o:hralign="center" o:hrstd="t" o:hr="t" fillcolor="#a0a0a0" stroked="f"/></w:pict></w:r>';
  const relations = (value: string) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${value}</Relationships>`;
  return storedZip([
    { name: '[Content_Types].xml', data: xml(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>
      <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
      <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`) },
    { name: '_rels/.rels', data: xml(relations(`<Relationship Id="main" Type="${R_NS}/officeDocument" Target="word/document.xml"/>`)) },
    { name: 'word/_rels/document.xml.rels', data: xml(relations(`<Relationship Id="styles" Type="${R_NS}/styles" Target="styles.xml"/>`)) },
    { name: 'word/styles.xml', data: xml(`<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:pPrDefault/></w:docDefaults></w:styles>`) },
    { name: 'word/document.xml', data: xml(`<w:document xmlns:w="${W_NS}"><w:body>
      <w:p>${line}${line}<w:r><w:t>Parties named above.</w:t></w:r></w:p>
      <w:p><w:r><w:t>Closing paragraph.</w:t></w:r></w:p>
      <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
      </w:body></w:document>`) },
  ]);
}
