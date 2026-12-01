// The fidelity bench's document reader: each case is a way an earlier version misread a document.
import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { normaliseText, structureOf, type DocumentStructure, type WorkbookStructure } from '../bench/structure.js';

const documentOf = async (bytes: Buffer) => (await structureOf(bytes)) as DocumentStructure;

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
    const s = await documentOf(await docx('<w:p><w:r><w:t>Tom &amp; Jerry&apos;s &lt;b&gt; &#x2014; &#169;</w:t></w:r></w:p>'));
    expect(s.text).toBe("Tom & Jerry's <b> — ©");
  });

  it('counts a self-closed empty paragraph without merging it into the next one', async () => {
    const s = await documentOf(await docx('<w:p w14:paraId="1"/><w:p><w:r><w:t>one</w:t></w:r></w:p><w:p/><w:p><w:r><w:t>two</w:t></w:r></w:p>'));
    expect(s.paragraphs).toBe(4);
    expect(s.text).toBe('\none\n\ntwo');
  });

  it('counts tracked changes and leaves deleted text out', async () => {
    const s = await documentOf(
      await docx('<w:p><w:r><w:t xml:space="preserve">kept </w:t></w:r><w:ins w:id="1" w:author="A"><w:r><w:t>added</w:t></w:r></w:ins><w:del w:id="2" w:author="A"><w:r><w:delText>gone</w:delText></w:r></w:del></w:p>'),
    );
    expect(s.trackedChanges).toBe(2);
    expect(s.text).toBe('kept added');
  });

  it('counts bold runs, not a bold paragraph mark', async () => {
    const s = await documentOf(
      await docx('<w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r><w:r><w:rPr><w:b w:val="true"/></w:rPr><w:t>also</w:t></w:r><w:r><w:rPr><w:b w:val="0"/></w:rPr><w:t>not</w:t></w:r><w:r><w:t>plain</w:t></w:r></w:p>'),
    );
    expect(s.boldRuns).toBe(2);
  });

  it('counts list items numbered by their paragraph style, as well as directly', async () => {
    const para = (style: string, numPr = '') => `<w:p><w:pPr><w:pStyle w:val="${style}"/>${numPr}</w:pPr><w:r><w:t>x</w:t></w:r></w:p>`;
    const s = await documentOf(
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
    const s = await documentOf(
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
    const s = await documentOf(await odt('<text:h text:outline-level="1">Title</text:h><text:p>First<text:s/>line &amp; more</text:p><text:p/><text:p text:style-name="P1">Last</text:p>'));
    expect(s.text).toBe('Title\nFirst line & more\n\nLast');
    expect(s).toMatchObject({ format: 'odt', paragraphs: 4, headings: 1 });
  });

  it("keeps comments and the change log out of the text, but counts them", async () => {
    const s = await documentOf(
      await odt(
        '<text:tracked-changes><text:changed-region text:id="c1"><text:deletion><office:change-info><dc:creator>Ann</dc:creator><dc:date>2026-01-01</dc:date></office:change-info><text:p>gone</text:p></text:deletion></text:changed-region></text:tracked-changes>' +
          '<text:p>Body<office:annotation><dc:creator>Bob</dc:creator><text:p>a remark</text:p></office:annotation> text</text:p>',
      ),
    );
    expect(s.text).toBe('Body text');
    expect(s).toMatchObject({ paragraphs: 1, comments: 1, trackedChanges: 1 });
  });

  it('counts spans whose style is bold, from automatic or named styles', async () => {
    const s = await documentOf(
      await odt(
        '<text:p><text:span text:style-name="T1">a</text:span><text:span text:style-name="T1">b</text:span><text:span text:style-name="Strong">c</text:span><text:span text:style-name="T2">d</text:span></text:p>',
        '<style:style style:name="T1" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style><style:style style:name="T2" style:family="text"><style:text-properties fo:font-style="italic"/></style:style><style:style style:name="P1" style:family="paragraph"/>',
        '<style:style style:name="Strong" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>',
      ),
    );
    expect(s.boldRuns).toBe(3);
  });

  it('counts list items, tables and pictures', async () => {
    const s = await documentOf(await odt('<text:list><text:list-item><text:p>a</text:p></text:list-item></text:list><table:table table:name="T"><table:table-row/></table:table><text:p><draw:frame><draw:image xlink:href="x.png"/></draw:frame></text:p>'));
    expect(s).toMatchObject({ listItems: 1, tables: 1, pictures: 1 });
  });
});

const SHEET_NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const xlsx = (sheets: Record<string, string>, extra: Record<string, string> = {}, workbookExtra = '') =>
  zipOf({
    'xl/workbook.xml': `<workbook ${SHEET_NS}><sheets>${Object.keys(sheets)
      .map((name, i) => `<sheet name="${name}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`)
      .join('')}</sheets>${workbookExtra}</workbook>`,
    // Target before Id, as openpyxl writes them.
    'xl/_rels/workbook.xml.rels': `<Relationships>${Object.keys(sheets)
      .map((_, i) => `<Relationship Target="/xl/worksheets/sheet${i + 1}.xml" Id="rId${i + 1}" Type="worksheet"/>`)
      .join('')}</Relationships>`,
    ...Object.fromEntries(Object.values(sheets).map((xml, i) => [`xl/worksheets/sheet${i + 1}.xml`, `<worksheet ${SHEET_NS}>${xml}</worksheet>`])),
    ...extra,
  });

describe('structureOf (.xlsx)', () => {
  it('reads shared strings, inline strings and numbers, a row per line; formulas are counted, not read', async () => {
    const s = (await structureOf(
      await xlsx(
        { Budget: '<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="inlineStr"><is><t>Qty &amp; price</t></is></c></row><row r="2"><c r="A2"><v>10.0</v></c><c r="B2"><f>A2*2</f><v>20</v></c><c r="C2"/></row></sheetData>' },
        { 'xl/sharedStrings.xml': '<sst><si><t>Item</t></si></sst>' },
      ),
    )) as WorkbookStructure;
    expect(s.text).toBe('Budget\nA1=Item B1=Qty & price\nA2=10');
    expect(s).toMatchObject({ format: 'xlsx', sheets: 1, cells: 3, formulas: 1 });
  });

  it('counts merges, conditional formats, validations, names (not built-in ones), charts, comments and frozen panes', async () => {
    const s = await structureOf(
      await xlsx(
        {
          One: '<sheetViews><sheetView><pane ySplit="1" topLeftCell="A2" state="frozen"/></sheetView></sheetViews><sheetData/><mergeCells><mergeCell ref="A7:D7"/></mergeCells><conditionalFormatting sqref="D2:D4"><cfRule type="cellIs"/></conditionalFormatting><dataValidations><dataValidation type="whole" sqref="B2:B4"/></dataValidations>',
          Two: '<sheetData/>',
        },
        { 'xl/charts/chart1.xml': '<c:chartSpace/>', 'xl/comments1.xml': '<comments><commentList><comment ref="A2"/></commentList></comments>' },
        '<definedNames><definedName name="GrandTotal">Budget!$D$5</definedName><definedName name="_xlnm.Print_Area">One!$A$1</definedName></definedNames>',
      ),
    );
    expect(s).toMatchObject({ sheets: 2, merges: 1, conditionalFormats: 1, validations: 1, names: 1, charts: 1, comments: 1, frozenPanes: 1 });
  });

  it('leaves out the cell holding a marker a test typed', async () => {
    const book = await xlsx({ S: '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>keep</t></is></c><c r="H1" t="inlineStr"><is><t>RTMARK</t></is></c></row></sheetData>' });
    expect(await structureOf(book, 'RTMARK')).toMatchObject({ cells: 1, text: 'S\nA1=keep' });
    expect(await structureOf(book)).toMatchObject({ cells: 2 });
  });
});

const DECK_NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const pptx = (slides: string[], extra: Record<string, string> = {}) =>
  zipOf({
    // Slides listed out of file order: the reader follows the presentation's order.
    'ppt/presentation.xml': `<p:presentation ${DECK_NS}><p:sldIdLst>${slides.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${slides.length - i}"/>`).join('')}</p:sldIdLst></p:presentation>`,
    'ppt/_rels/presentation.xml.rels': `<Relationships>${slides.map((_, i) => `<Relationship Target="slides/slide${i + 1}.xml" Id="rId${slides.length - i}"/>`).join('')}</Relationships>`,
    ...Object.fromEntries(slides.map((xml, i) => [`ppt/slides/slide${i + 1}.xml`, `<p:sld ${DECK_NS}><p:cSld><p:spTree>${xml}</p:spTree></p:cSld></p:sld>`])),
    ...extra,
  });
const sp = (...paragraphs: string[]) => `<p:sp><p:txBody>${paragraphs.map((t) => (t ? `<a:p><a:r><a:t>${t}</a:t></a:r></a:p>` : '<a:p/>')).join('')}</p:txBody></p:sp>`;

describe('structureOf (.pptx)', () => {
  it('reads each slide’s paragraphs in the presentation’s order, and counts tables, pictures and charts', async () => {
    const s = await structureOf(
      await pptx([
        sp('Quarterly &amp; yearly', '', 'Second line'),
        `${sp('Budget')}<p:graphicFrame><a:graphic><a:graphicData><a:tbl><a:tr><a:tc><a:txBody><a:p><a:r><a:t>Cell</a:t></a:r></a:p></a:txBody></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame><p:pic></p:pic><p:graphicFrame><a:graphic><a:graphicData><c:chart r:id="rId9"/></a:graphicData></a:graphic></p:graphicFrame>`,
      ]),
    );
    expect(s).toMatchObject({ format: 'pptx', slides: 2, tables: 1, pictures: 1, charts: 1, notes: 0 });
    expect(s.text).toBe('Quarterly & yearly\nSecond line\nBudget\nCell');
  });

  it('counts slides with speaker notes: text in the notes body, not the slide image or number', async () => {
    const notes = (body: string) =>
      `<p:notes ${DECK_NS}><p:cSld><p:spTree><p:sp><p:nvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr></p:sp><p:sp><p:nvSpPr><p:nvPr><p:ph type="body"/></p:nvPr></p:nvSpPr><p:txBody><a:p><a:r><a:t>${body}</a:t></a:r></a:p></p:txBody></p:sp><p:sp><p:nvSpPr><p:nvPr><p:ph type="sldNum"/></p:nvPr></p:nvSpPr><p:txBody><a:p><a:r><a:t>2</a:t></a:r></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:notes>`;
    const s = await structureOf(
      await pptx([sp('One'), sp('Two')], {
        'ppt/slides/_rels/slide1.xml.rels': '<Relationships><Relationship Id="rId2" Target="../notesSlides/notesSlide1.xml"/></Relationships>',
        'ppt/notesSlides/notesSlide1.xml': notes('Mention the numbers'),
        'ppt/slides/_rels/slide2.xml.rels': '<Relationships><Relationship Id="rId2" Target="../notesSlides/notesSlide2.xml"/></Relationships>',
        'ppt/notesSlides/notesSlide2.xml': notes(' '),
      }),
    );
    expect(s).toMatchObject({ slides: 2, notes: 1, text: 'One\nTwo' });
  });

  it('drops a marker a test typed from the text', async () => {
    expect(await structureOf(await pptx([sp('Title RTMARK', 'RTMARK')]), 'RTMARK')).toMatchObject({ text: 'Title' });
  });
});

describe('structureOf', () => {
  it('refuses a zip that is none of them', async () => {
    await expect(structureOf(await zipOf({ 'a.txt': 'x' }))).rejects.toThrow('neither .docx, .xlsx, .pptx nor .odt');
  });
});

describe('normaliseText', () => {
  it('collapses whitespace and drops empty lines', () => {
    expect(normaliseText('  a \t b \n\n\n c  \n')).toBe('a b\nc');
  });
});
