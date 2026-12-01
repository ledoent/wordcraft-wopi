// What a round trip can lose, counted from the file's own XML. Documents: paragraphs, headings,
// list items, tables, pictures, comments, tracked changes, bold runs and the text. Workbooks:
// sheets, cells, formulas, merged ranges, conditional formats, validations, names, charts,
// comments and frozen panes. Decks: slides, tables, pictures, charts, speaker notes and the text.
import JSZip from 'jszip';

export type Structure = DocumentStructure | WorkbookStructure | DeckStructure;

export interface DocumentStructure {
  format: 'docx' | 'odt';
  /** The body's text, one line per paragraph: no comments, no deleted text, no change metadata. */
  text: string;
  paragraphs: number;
  headings: number;
  listItems: number;
  tables: number;
  pictures: number;
  comments: number;
  trackedChanges: number;
  boldRuns: number;
}

export interface WorkbookStructure {
  format: 'xlsx';
  /** Each sheet's name, then its cells (`A1=value`), a row per line. Formula cells are left out:
   * their cached values are the writer's choice (openpyxl writes none), the formulas are counted. */
  text: string;
  sheets: number;
  cells: number;
  formulas: number;
  merges: number;
  conditionalFormats: number;
  validations: number;
  names: number;
  charts: number;
  comments: number;
  frozenPanes: number;
}

export interface DeckStructure {
  format: 'pptx';
  /** Each slide's paragraphs, a line each, slides in order. Speaker notes are counted, not read. */
  text: string;
  slides: number;
  tables: number;
  pictures: number;
  charts: number;
  /** Slides with speaker notes. */
  notes: number;
}

const count = (s: string, re: RegExp) => (s.match(re) ?? []).length;
/** XML character references and the five predefined entities, as text. */
const unescapeXml = (s: string) =>
  s
    .replace(/&#x([0-9a-f]+);/gi, (_, h: string) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, d: string) => String.fromCodePoint(Number(d)))
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&');

// WordprocessingML. An empty paragraph may be written self-closed (`<w:p w14:paraId="…"/>`); that
// alternative comes first so it can't open a match that swallows the next paragraph.
const W_PARAGRAPH = /<w:p\b[^>]*\/>|<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g;
const W_TEXT = /<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g; // <w:delText> (deleted text) doesn't match
const W_RUN = /<w:r(?:\s[^>]*)?>[\s\S]*?<\/w:r>/g;
const W_BOLD = /<w:b\/>|<w:b w:val="(?:1|true|on)"\/>/;
const pPrOf = (xml: string) => /<w:pPr>[\s\S]*?<\/w:pPr>/.exec(xml)?.[0] ?? '';
/** true or false if these paragraph properties set numbering (numId 0 removes it), null if they don't say. */
const numbering = (pPr: string): boolean | null => {
  const id = /<w:numPr>[\s\S]*?<w:numId w:val="(\d+)"/.exec(pPr)?.[1];
  return id === undefined ? null : id !== '0';
};

/** Paragraph styles that number their paragraphs, directly or through the style they're based on. */
function numberedStyles(styles: string): Set<string> {
  const own = new Map<string, { numbered: boolean | null; basedOn?: string }>();
  // Self-closed styles first, so one can't open a match that runs into the next style's body.
  for (const m of styles.matchAll(/<w:style\b([^>]*?)(?:\/>|>([\s\S]*?)<\/w:style>)/g)) {
    const id = /w:styleId="([^"]+)"/.exec(m[1]!)?.[1];
    const body = m[2] ?? '';
    if (id) own.set(id, { numbered: numbering(pPrOf(body)), basedOn: /<w:basedOn w:val="([^"]+)"/.exec(body)?.[1] });
  }
  const resolve = (id: string | undefined, depth = 0): boolean => {
    const s = id === undefined ? undefined : own.get(id);
    return !s || depth > 20 ? false : (s.numbered ?? resolve(s.basedOn, depth + 1));
  };
  return new Set([...own.keys()].filter((id) => resolve(id)));
}

/** A list item: numbered by its own properties, or else by its paragraph style. */
function isListItem(paragraph: string, numberedStyle: Set<string>): boolean {
  const pPr = pPrOf(paragraph);
  return numbering(pPr) ?? numberedStyle.has(/<w:pStyle w:val="([^"]+)"/.exec(pPr)?.[1] ?? '');
}

async function docx(zip: JSZip, doc: string): Promise<DocumentStructure> {
  const comments = (await zip.file('word/comments.xml')?.async('string')) ?? '';
  const numberedStyle = numberedStyles((await zip.file('word/styles.xml')?.async('string')) ?? '');
  const paras = doc.match(W_PARAGRAPH) ?? [];
  return {
    format: 'docx',
    text: unescapeXml(paras.map((p) => [...p.matchAll(W_TEXT)].map((t) => t[1]).join('')).join('\n')),
    paragraphs: paras.length,
    headings: count(doc, /<w:pStyle w:val="(?:Heading\d|heading\d|Title)"/g),
    // python-docx's "List Bullet" numbers through the style; LibreOffice writes <w:numPr> on each.
    listItems: paras.filter((p) => isListItem(p, numberedStyle)).length,
    tables: count(doc, /<w:tbl>/g),
    pictures: count(doc, /<pic:pic[ >]|<v:imagedata /g),
    comments: count(comments, /<w:comment /g),
    trackedChanges: count(doc, /<w:(?:ins|del)\b/g),
    // Runs only: a bold paragraph mark (<w:pPr><w:rPr><w:b/>) formats no text.
    boldRuns: (doc.match(W_RUN) ?? []).filter((r) => W_BOLD.test(/<w:rPr>[\s\S]*?<\/w:rPr>/.exec(r)?.[0] ?? '')).length,
  };
}

/** Names of the ODF styles (content.xml and styles.xml) that make text bold. */
function boldStyles(...xml: string[]): Set<string> {
  const names = new Set<string>();
  for (const s of xml)
    for (const m of s.matchAll(/<style:style\b([^>]*?)(?:\/>|>([\s\S]*?)<\/style:style>)/g)) {
      const name = /style:name="([^"]+)"/.exec(m[1] ?? '')?.[1];
      if (name && /fo:font-weight="bold"/.test(m[2] ?? '')) names.add(name);
    }
  return names;
}

async function odt(zip: JSZip, content: string): Promise<DocumentStructure> {
  const styles = (await zip.file('styles.xml')?.async('string')) ?? '';
  const body = content.slice(content.indexOf('<office:body'));
  // Comments and the tracked-changes log hold paragraphs, authors and dates that aren't body text.
  const text = body.replace(/<office:annotation\b[\s\S]*?<\/office:annotation>/g, '').replace(/<text:tracked-changes\b[\s\S]*?<\/text:tracked-changes>/g, '');
  const bold = boldStyles(content, styles);
  return {
    format: 'odt',
    // A line break before each paragraph or heading, keeping the tag itself intact.
    text: unescapeXml(
      text
        .replace(/<text:(p|h)[ >/]/g, (m) => `\n${m}`)
        .replace(/<text:s\/>/g, ' ')
        .replace(/<[^>]+>/g, ''),
    ).trim(),
    paragraphs: count(text, /<text:[ph][ >/]/g),
    headings: count(text, /<text:h[ >/]/g),
    listItems: count(text, /<text:list-item[ >]/g),
    tables: count(text, /<table:table /g),
    pictures: count(text, /<draw:image /g),
    comments: count(body, /<office:annotation[ >]/g),
    trackedChanges: count(body, /<text:changed-region\b/g),
    boldRuns: [...text.matchAll(/<text:span\b[^>]*\btext:style-name="([^"]+)"/g)].filter((m) => bold.has(m[1]!)).length,
  };
}

/** Relationship Id → target, whatever order the attributes are written in. */
const relationships = (xml: string) => new Map([...xml.matchAll(/<Relationship\b([^>]*)>/g)].map((m) => [/\bId="([^"]+)"/.exec(m[1]!)?.[1], /\bTarget="([^"]+)"/.exec(m[1]!)?.[1]] as const));
const files = (zip: JSZip, re: RegExp) => Object.keys(zip.files).filter((f) => re.test(f));

async function xlsx(zip: JSZip, workbook: string, ignore?: string): Promise<WorkbookStructure> {
  const read = async (path: string) => (await zip.file(path)?.async('string')) ?? '';
  const shared = [...(await read('xl/sharedStrings.xml')).matchAll(/<si>([\s\S]*?)<\/si>/g)].map((m) => [...m[1]!.matchAll(/<t(?:\s[^>]*)?>([^<]*)<\/t>/g)].map((t) => t[1]).join(''));
  const rels = relationships(await read('xl/_rels/workbook.xml.rels'));
  const sheets = [...workbook.matchAll(/<sheet\b([^>]*)\/?>/g)].map((m) => ({
    name: /\bname="([^"]+)"/.exec(m[1]!)?.[1] ?? '',
    path: `xl/${(rels.get(/\br:id="([^"]+)"/.exec(m[1]!)?.[1]) ?? '').replace(/^\/?(xl\/)?/, '')}`,
  }));
  const s: WorkbookStructure = { format: 'xlsx', text: '', sheets: sheets.length, cells: 0, formulas: 0, merges: 0, conditionalFormats: 0, validations: 0, names: 0, charts: 0, comments: 0, frozenPanes: 0 };
  const lines: string[] = [];
  for (const sheet of sheets) {
    const xml = await read(sheet.path);
    lines.push(sheet.name);
    for (const row of xml.match(/<row\b[\s\S]*?<\/row>/g) ?? []) {
      const cells: string[] = [];
      for (const c of row.matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const body = c[2] ?? '';
        if (/<f\b/.test(body)) {
          s.formulas++;
          continue;
        }
        const type = /\bt="(\w+)"/.exec(c[1]!)?.[1];
        const v = /<v>([^<]*)<\/v>/.exec(body)?.[1];
        const value = type === 's' ? shared[Number(v)] : type === 'inlineStr' ? [...body.matchAll(/<t(?:\s[^>]*)?>([^<]*)<\/t>/g)].map((t) => t[1]).join('') : type === 'str' || type === 'b' || v === undefined ? v : String(Number(v));
        if (value === undefined || value === '' || (ignore && unescapeXml(value).includes(ignore))) continue;
        s.cells++;
        cells.push(`${/\br="([A-Z]+\d+)"/.exec(c[1]!)?.[1]}=${value}`);
      }
      if (cells.length) lines.push(cells.join(' '));
    }
    s.merges += count(xml, /<mergeCell /g);
    s.conditionalFormats += count(xml, /<cfRule /g);
    s.validations += count(xml, /<dataValidation /g);
    s.frozenPanes += count(xml, /<pane\b[^>]*state="frozen"/g);
  }
  // Excel writes xl/comments1.xml, openpyxl xl/comments/comment1.xml.
  for (const f of files(zip, /^xl\/comments(?:\/comment)?\d*\.xml$/)) s.comments += count(await read(f), /<comment /g);
  s.charts = files(zip, /^xl\/charts\/chart\d+\.xml$/).length;
  s.names = [...workbook.matchAll(/<definedName\b[^>]*\bname="([^"]+)"/g)].filter((m) => !m[1]!.startsWith('_xlnm')).length;
  s.text = unescapeXml(lines.join('\n'));
  return s;
}

const A_PARAGRAPH = /<a:p(?:\s[^>]*)?>[\s\S]*?<\/a:p>|<a:p\/>/g;
const A_TEXT = /<a:t(?:\s[^>]*)?>([^<]*)<\/a:t>/g;

async function pptx(zip: JSZip, presentation: string, ignore?: string): Promise<DeckStructure> {
  const read = async (path: string) => (await zip.file(path)?.async('string')) ?? '';
  const rels = relationships(await read('ppt/_rels/presentation.xml.rels'));
  const slides = [...presentation.matchAll(/<p:sldId\b([^>]*)\/?>/g)].map((m) => `ppt/${(rels.get(/\br:id="([^"]+)"/.exec(m[1]!)?.[1]) ?? '').replace(/^\/?(ppt\/)?/, '')}`);
  const s: DeckStructure = { format: 'pptx', text: '', slides: slides.length, tables: 0, pictures: 0, charts: 0, notes: 0 };
  const lines: string[] = [];
  for (const path of slides) {
    const xml = await read(path);
    for (const p of xml.match(A_PARAGRAPH) ?? []) {
      let line = unescapeXml([...p.matchAll(A_TEXT)].map((t) => t[1]).join(''));
      if (ignore) line = line.replaceAll(ignore, '').trim();
      if (line) lines.push(line);
    }
    s.tables += count(xml, /<a:tbl>/g);
    s.pictures += count(xml, /<p:pic>/g);
    s.charts += count(xml, /<c:chart\b/g);
    const slideRels = await read(path.replace(/([^/]+)$/, '_rels/$1.rels'));
    const notesTarget = /Target="([^"]*notesSlide\d+\.xml)"/.exec(slideRels)?.[1];
    if (notesTarget) {
      const notes = await read(`ppt/notesSlides/${notesTarget.split('/').pop()}`);
      // A notes page's body placeholder holds the notes; the slide image and number aren't notes.
      const body = [...notes.matchAll(/<p:sp>[\s\S]*?<\/p:sp>/g)].map((m) => m[0]).filter((sp) => /<p:ph type="body"/.test(sp));
      if (body.some((sp) => [...sp.matchAll(A_TEXT)].some((t) => t[1]!.trim()))) s.notes++;
    }
  }
  s.text = lines.join('\n');
  return s;
}

/** What `bytes` hold: a .docx, .odt, .xlsx or .pptx. `ignore`: text a test typed to force a save,
 * left out of what is compared (a workbook cell holding it isn't counted; a deck drops it from its
 * paragraphs). */
export async function structureOf(bytes: Buffer, ignore?: string): Promise<Structure> {
  const zip = await JSZip.loadAsync(bytes);
  const doc = await zip.file('word/document.xml')?.async('string');
  if (doc) return docx(zip, doc);
  const workbook = await zip.file('xl/workbook.xml')?.async('string');
  if (workbook) return xlsx(zip, workbook, ignore);
  const presentation = await zip.file('ppt/presentation.xml')?.async('string');
  if (presentation) return pptx(zip, presentation, ignore);
  const content = await zip.file('content.xml')?.async('string');
  if (content) return odt(zip, content);
  throw new Error('neither .docx, .xlsx, .pptx nor .odt');
}

/** The text of a .docx or .odt (one line per paragraph), an .xlsx (a row of cells per line) or a
 * .pptx (a paragraph per line). */
export async function documentText(bytes: Buffer): Promise<string> {
  return (await structureOf(bytes)).text;
}

/** Normalise text for comparison: whitespace runs collapsed, empty lines dropped. */
export function normaliseText(text: string): string {
  return text
    .split('\n')
    .map((l) => l.replace(/\s+/g, ' ').trim())
    .filter(Boolean)
    .join('\n');
}
