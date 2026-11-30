// WOPI passes file names in headers as UTF-7 (RFC 2152): X-WOPI-SuggestedTarget and
// X-WOPI-RequestedName. richdocuments decodes them with mb_convert_encoding(…, 'UTF-8', 'UTF-7').

/** RFC 2152 "directly encoded" characters, plus space and the optional set minus `+` and `\`. */
const DIRECT = /[A-Za-z0-9'(),\-./:? \t\r\n!"#$%&*;<=>@[\]^_`{|}]/;

export function encodeUtf7(text: string): string {
  let out = '';
  let pending: number[] = [];
  const flush = () => {
    if (!pending.length) return;
    const bytes = Buffer.alloc(pending.length * 2);
    pending.forEach((unit, i) => bytes.writeUInt16BE(unit, i * 2));
    out += `+${bytes.toString('base64').replace(/=+$/, '')}-`;
    pending = [];
  };
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]!;
    if (DIRECT.test(ch)) {
      flush();
      out += ch;
    } else if (ch === '+') {
      flush();
      out += '+-';
    } else {
      pending.push(text.charCodeAt(i)); // UTF-16 code units, surrogates included
    }
  }
  flush();
  return out;
}
