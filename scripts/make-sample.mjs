// Generates a sample .docx (headings, bold/italic, list, table) for testing, then checks mammoth parses it.
import JSZip from 'jszip';
import mammoth from 'mammoth';
import { writeFileSync } from 'node:fs';

const p = (text, style) =>
  `<w:p>${style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : ''}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const runs = (parts) =>
  `<w:p>${parts.map(([t, b, i]) => `<w:r><w:rPr>${b ? '<w:b/>' : ''}${i ? '<w:i/>' : ''}</w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`).join('')}</w:p>`;
const li = (text) => `<w:p><w:pPr><w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const cell = (t) => `<w:tc><w:p><w:r><w:t>${t}</w:t></w:r></w:p></w:tc>`;
const row = (cells) => `<w:tr>${cells.map(cell).join('')}</w:tr>`;

let body = p('Hatsoff Media — Project Proposal', 'Title');
body += p('Digital marketing growth plan', 'Subtitle');
body += p('1. Overview', 'Heading1');
body += runs([['This document is a ', false, false], ['sample Word file', true, false], [' used to test the ', false, false], ['Word to PDF', false, true], [' converter.', false, false]]);
body += p('2. Deliverables', 'Heading1');
['SEO audit and keyword strategy', 'Google Ads and Meta Ads campaigns', 'Social media content calendar', 'Monthly performance reports'].forEach((t) => (body += li(t)));
body += p('3. Timeline', 'Heading1');
body += `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/></w:tblPr>${row(['Phase', 'Activity', 'Duration'])}${row(['1', 'Onboarding', '1 week'])}${row(['2', 'Execution', '8 weeks'])}${row(['3', 'Review & Delivery', '1 week'])}</w:tbl>`;
for (let i = 1; i <= 25; i++) body += p(`Filler paragraph ${i}: Lorem ipsum dolor sit amet, consectetur adipiscing elit. Sed do eiusmod tempor incididunt ut labore et dolore magna aliqua, ensuring the PDF spans multiple pages.`);
body += p('4. Conclusion', 'Heading1');
body += p('Thank you for reviewing this proposal.');

const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}</w:body></w:document>`;

const numberingXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl></w:abstractNum>
<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`;

const style = (id, name) => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/></w:style>`;
const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
${style('Title', 'Title')}${style('Subtitle', 'Subtitle')}${style('Heading1', 'heading 1')}${style('ListParagraph', 'List Paragraph')}
<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/></w:style></w:styles>`;

const zip = new JSZip();
zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
</Types>`);
zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`);
zip.file('word/_rels/document.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>`);
zip.file('word/document.xml', documentXml);
zip.file('word/styles.xml', stylesXml);
zip.file('word/numbering.xml', numberingXml);

const buf = await zip.generateAsync({ type: 'nodebuffer' });
const out = process.argv[2] || 'sample.docx';
writeFileSync(out, buf);

const { value, messages } = await mammoth.convertToHtml({ buffer: buf });
console.log('Wrote', out, buf.length, 'bytes');
console.log('Has h1:', value.includes('<h1'), '| has list:', value.includes('<ul>'), '| has table:', value.includes('<table>'), '| bold:', value.includes('<strong>'));
console.log('Warnings:', messages.length);
