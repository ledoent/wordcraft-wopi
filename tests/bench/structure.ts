// What a round trip can lose, counted from the document's own XML: paragraphs, headings, list
// items, tables, pictures, comments, tracked changes, bold runs, and the text itself.
import JSZip from 'jszip';

export interface Structure {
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

async function docx(zip: JSZip, doc: string): Promise<Structure> {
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

async function odt(zip: JSZip, content: string): Promise<Structure> {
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

export async function structureOf(bytes: Buffer): Promise<Structure> {
  const zip = await JSZip.loadAsync(bytes);
  const doc = await zip.file('word/document.xml')?.async('string');
  if (doc) return docx(zip, doc);
  const content = await zip.file('content.xml')?.async('string');
  if (content) return odt(zip, content);
  throw new Error('neither .docx nor .odt');
}

/** The body text of a .docx or .odt, one line per paragraph. */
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
