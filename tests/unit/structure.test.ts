// The fidelity bench's document reader: each case is a way an earlier version misread a document.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { normaliseText, structureOf } from '../bench/structure.js';

async function zipOf(files: Record<string, string>): Promise<Buffer> {
  const zip = new JSZip();
  for (const [name, body] of Object.entries(files)) zip.file(name, body);
  return Buffer.from(await zip.generateAsync({ type: 'uint8array' }));
}

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const docx = (body: string, comments?: string, styles?: string) =>
  zipOf({
    'word/document.xml': `<w:document ${W}><w:body>${body}</w:body></w:document>`,
    ...(comments ? { 'word/comments.xml': `<w:comments ${W}>${comments}</w:comments>` } : {}),
    ...(styles ? { 'word/styles.xml': `<w:styles ${W}>${styles}</w:styles>` } : {}),
  });
const odt = (body: string, automaticStyles = '', styles = '') =>
  zipOf({
    'content.xml': `<office:document-content><office:automatic-styles>${automaticStyles}</office:automatic-styles><office:body><office:text>${body}</office:text></office:body></office:document-content>`,
    ...(styles ? { 'styles.xml': `<office:document-styles><office:styles>${styles}</office:styles></office:document-styles>` } : {}),
  });

describe('structureOf (.docx)', () => {
  it('decodes entities and character references in text', async () => {
    const s = await structureOf(await docx('<w:p><w:r><w:t>Tom &amp; Jerry&apos;s &lt;b&gt; &#x2014; &#169;</w:t></w:r></w:p>'));
    expect(s.text).toBe("Tom & Jerry's <b> — ©");
  });

  it('counts a self-closed empty paragraph without merging it into the next one', async () => {
    const s = await structureOf(await docx('<w:p w14:paraId="1"/><w:p><w:r><w:t>one</w:t></w:r></w:p><w:p/><w:p><w:r><w:t>two</w:t></w:r></w:p>'));
    expect(s.paragraphs).toBe(4);
    expect(s.text).toBe('\none\n\ntwo');
  });

  it('counts tracked changes and leaves deleted text out', async () => {
    const s = await structureOf(
      await docx('<w:p><w:r><w:t xml:space="preserve">kept </w:t></w:r><w:ins w:id="1" w:author="A"><w:r><w:t>added</w:t></w:r></w:ins><w:del w:id="2" w:author="A"><w:r><w:delText>gone</w:delText></w:r></w:del></w:p>'),
    );
    expect(s.trackedChanges).toBe(2);
    expect(s.text).toBe('kept added');
  });

  it('counts bold runs, not a bold paragraph mark', async () => {
    const s = await structureOf(
      await docx('<w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r><w:r><w:rPr><w:b w:val="true"/></w:rPr><w:t>also</w:t></w:r><w:r><w:rPr><w:b w:val="0"/></w:rPr><w:t>not</w:t></w:r><w:r><w:t>plain</w:t></w:r></w:p>'),
    );
    expect(s.boldRuns).toBe(2);
  });

  it('counts list items numbered by their paragraph style, as well as directly', async () => {
    const para = (style: string, numPr = '') => `<w:p><w:pPr><w:pStyle w:val="${style}"/>${numPr}</w:pPr><w:r><w:t>x</w:t></w:r></w:p>`;
    const s = await structureOf(
      await docx(
        para('ListBullet') + // numbered by its style
          para('MyList') + // by the style it's based on
          para('ListBullet', '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr>') + // numbering removed
          para('Normal', '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="4"/></w:numPr>') + // numbered directly
          para('Subtitle'), // a level, but no list
        undefined,
        '<w:style w:type="paragraph" w:styleId="Normal"/>' + // self-closed: must not swallow the next style
          '<w:style w:type="paragraph" w:styleId="ListBullet"><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>' +
          '<w:style w:type="paragraph" w:styleId="MyList"><w:basedOn w:val="ListBullet"/></w:style>' +
          '<w:style w:type="paragraph" w:styleId="Subtitle"><w:pPr><w:numPr><w:ilvl w:val="1"/></w:numPr></w:pPr></w:style>',
      ),
    );
    expect(s.listItems).toBe(3);
  });

  it('counts headings, list items, tables, pictures and comments', async () => {
    const s = await structureOf(
      await docx(
        '<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr></w:p><w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr></w:p>' +
          '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr></w:pPr></w:p>' +
          '<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>' +
          '<w:p><w:r><w:drawing><pic:pic xmlns:pic="p"/></w:drawing></w:r><w:r><w:pict><v:imagedata r:id="1"/></w:pict></w:r></w:p>',
        '<w:comment w:id="0"><w:p/></w:comment>',
      ),
    );
    expect(s).toMatchObject({ format: 'docx', headings: 2, listItems: 1, tables: 1, pictures: 2, comments: 1, trackedChanges: 0 });
  });
});

describe('structureOf (.odt)', () => {
  it('puts each paragraph and heading on its own line, keeping its text', async () => {
    const s = await structureOf(await odt('<text:h text:outline-level="1">Title</text:h><text:p>First<text:s/>line &amp; more</text:p><text:p/><text:p text:style-name="P1">Last</text:p>'));
    expect(s.text).toBe('Title\nFirst line & more\n\nLast');
    expect(s).toMatchObject({ format: 'odt', paragraphs: 4, headings: 1 });
  });

  it("keeps comments and the change log out of the text, but counts them", async () => {
    const s = await structureOf(
      await odt(
        '<text:tracked-changes><text:changed-region text:id="c1"><text:deletion><office:change-info><dc:creator>Ann</dc:creator><dc:date>2026-01-01</dc:date></office:change-info><text:p>gone</text:p></text:deletion></text:changed-region></text:tracked-changes>' +
          '<text:p>Body<office:annotation><dc:creator>Bob</dc:creator><text:p>a remark</text:p></office:annotation> text</text:p>',
      ),
    );
    expect(s.text).toBe('Body text');
    expect(s).toMatchObject({ paragraphs: 1, comments: 1, trackedChanges: 1 });
  });

  it('counts spans whose style is bold, from automatic or named styles', async () => {
    const s = await structureOf(
      await odt(
        '<text:p><text:span text:style-name="T1">a</text:span><text:span text:style-name="T1">b</text:span><text:span text:style-name="Strong">c</text:span><text:span text:style-name="T2">d</text:span></text:p>',
        '<style:style style:name="T1" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style><style:style style:name="T2" style:family="text"><style:text-properties fo:font-style="italic"/></style:style><style:style style:name="P1" style:family="paragraph"/>',
        '<style:style style:name="Strong" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>',
      ),
    );
    expect(s.boldRuns).toBe(3);
  });

  it('counts list items, tables and pictures', async () => {
    const s = await structureOf(await odt('<text:list><text:list-item><text:p>a</text:p></text:list-item></text:list><table:table table:name="T"><table:table-row/></table:table><text:p><draw:frame><draw:image xlink:href="x.png"/></draw:frame></text:p>'));
    expect(s).toMatchObject({ listItems: 1, tables: 1, pictures: 1 });
  });
});

describe('structureOf', () => {
  it('refuses a zip that is neither', async () => {
    await expect(structureOf(await zipOf({ 'a.txt': 'x' }))).rejects.toThrow('neither .docx nor .odt');
  });
});

describe('normaliseText', () => {
  it('collapses whitespace and drops empty lines', () => {
    expect(normaliseText('  a \t b \n\n\n c  \n')).toBe('a b\nc');
  });
});
