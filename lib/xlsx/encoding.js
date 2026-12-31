// XML that is not UTF-8. Excel writes none, but reads what other programs write: ISO-8859-1, windows-1252, UTF-16...
// Here a part becomes UTF-8 before anybody reads it.
const HEAD = 200;
const DECLARED = /^(<\?xml\s[^>]*?\bencoding\s*=\s*)(["'])([A-Za-z][\w.:-]*)\2/;

// the encoding of the first bytes of a part, or undefined for UTF-8 and for what is no XML
const encodingOf = bytes => {
  if (!bytes || bytes.length < 4) return undefined;
  // a file may have many parts, and an iterator takes longer
  const a = bytes[0];
  const b = bytes[1];
  const c = bytes[2];
  const d = bytes[3];
  if ((a === 0xff && b === 0xfe) || (a === 0x3c && !b && c === 0x3f && !d)) return 'utf-16le';
  if ((a === 0xfe && b === 0xff) || (!a && b === 0x3c && !c && d === 0x3f)) return 'utf-16be';
  // the first three bytes of UTF-8 say more than the name
  if (a !== 0x3c || b !== 0x3f) return undefined;
  const head = bytes.subarray(0, HEAD);
  const text = head.latin1Slice ? head.latin1Slice() : String.fromCharCode(...head);
  if (text.includes('encoding="UTF-8"')) return undefined;
  const [, , , name] = DECLARED.exec(text) || [];
  // UTF-16 cannot be true here, and all others say ASCII for UTF-8
  return name && !/^(?:utf-?8|us-ascii|ascii|utf-?16.*|unicode)$/i.test(name) ? name : undefined;
};

// undefined for UTF-8, and if nobody here knows the encoding
const decoderOf = encoding => {
  if (!encoding || typeof TextDecoder === 'undefined') return undefined;
  try {
    // eslint-disable-next-line node/no-unsupported-features/node-builtins
    return new TextDecoder(encoding);
  } catch (error) {
    return undefined;
  }
};

// the same bytes if they are UTF-8, or if nobody here knows the encoding
const toUtf8 = bytes => {
  const decoder = decoderOf(encodingOf(bytes));
  return decoder ? Buffer.from(decoder.decode(bytes).replace(DECLARED, '$1$2UTF-8$2')) : bytes;
};

module.exports = {encodingOf, decoderOf, toUtf8};
