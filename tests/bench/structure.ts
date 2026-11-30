// What a round trip can lose, counted from the document's own XML: paragraphs, headings, list
// items, tables, pictures, comments, emphasis, and the text itself.
import JSZip from 'jszip';

export interface Structure {
  format: 'docx' | 'odt';
  text: string;
  paragraphs: number;
  headings: number;
  listItems: number;
  tables: number;
  pictures: number;
  comments: number;
  boldRuns: number;
  pages?: number;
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

export async function structureOf(bytes: Buffer): Promise<Structure> {
  const zip = await JSZip.loadAsync(bytes);
  const doc = await zip.file('word/document.xml')?.async('string');
  if (doc) {
    const comments = (await zip.file('word/comments.xml')?.async('string')) ?? '';
    const paras = [...doc.matchAll(/<w:p[ >][\s\S]*?<\/w:p>/g)].map((m) => m[0]);
    return {
      format: 'docx',
      text: unescapeXml(paras.map((p) => [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g)].map((t) => t[1]).join('')).join('\n')),
      paragraphs: paras.length,
      headings: count(doc, /<w:pStyle w:val="(?:Heading\d|heading\d|Title)"/g),
      listItems: count(doc, /<w:numPr>/g),
      tables: count(doc, /<w:tbl>/g),
      pictures: count(doc, /<pic:pic[ >]|<v:imagedata /g),
      comments: count(comments, /<w:comment /g),
      boldRuns: count(doc, /<w:b\/>|<w:b w:val="(?:1|true)"\/>/g),
    };
  }
  const content = await zip.file('content.xml')?.async('string');
  if (!content) throw new Error('neither .docx nor .odt');
  const body = content.slice(content.indexOf('<office:body'));
  return {
    format: 'odt',
    // A line break before each paragraph or heading, keeping the tag itself intact.
    text: unescapeXml(
      body
        .replace(/<text:(p|h)[ >/]/g, (m) => `\n${m}`)
        .replace(/<text:s\/>/g, ' ')
        .replace(/<[^>]+>/g, ''),
    ).trim(),
    paragraphs: count(body, /<text:p[ >/]/g) + count(body, /<text:h[ >]/g),
    headings: count(body, /<text:h[ >]/g),
    listItems: count(body, /<text:list-item[ >]/g),
    tables: count(body, /<table:table /g),
    pictures: count(body, /<draw:image /g),
    comments: count(body, /<office:annotation[ >]/g),
    boldRuns: count(content, /fo:font-weight="bold"/g),
  };
}

/** Normalise text for comparison: whitespace runs collapsed, empty lines dropped. */
export function normaliseText(text: string): string {
  return text
    .split('\n')
    .map((l) => l.replace(/\s+/g, ' ').trim())
    .filter(Boolean)
    .join('\n');
}
