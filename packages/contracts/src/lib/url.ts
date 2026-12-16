/**
 * Addresses a document brings with it, judged before anything acts on them.
 * The document itself is never rewritten: a link or a linked picture goes back
 * into the file exactly as it came.
 */

/**
 * Is this picture source an address to fetch, rather than bytes the document
 * carries (a `data:` / `blob:` URL)? A linked picture is fetched from the
 * reader's machine: it tells its server the file was opened, and it can be
 * aimed at the reader's own network. A plain relative path — the host's own
 * asset, which no .docx produces — is not external.
 */
export function isExternalImage(src: string): boolean {
  if (src === '' || /^(?:data|blob):/i.test(src)) return false;
  // No scheme, no authority, and none of the characters a browser drops or
  // rewrites on the way to one ("ht\ntps:", "/\host").
  return !/^(?![\\/]{2})[^:\\\s\p{Cc}]*$/u.test(src);
}

const SAFE_SCHEMES = new Set(['http', 'https', 'mailto', 'tel']);

/**
 * May this link be followed or put on an `<a href>`? Web, mail and phone
 * addresses, `#anchors` and scheme-less ones; not `javascript:`, `file:`, or
 * whatever handler a custom scheme would start.
 */
export function isSafeHref(href: string): boolean {
  // Browsers ignore these wherever they stand: "java\nscript:" is one word.
  const scheme = /^([^/?#:]*):/.exec(href.replace(/[\s\p{Cc}]/gu, ''))?.[1];
  return scheme === undefined || SAFE_SCHEMES.has(scheme.toLowerCase());
}
