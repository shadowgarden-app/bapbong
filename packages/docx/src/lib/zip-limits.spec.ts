import JSZip from 'jszip';
import { importFailure } from './crypto-docx.spec-helper';
import { importDocx } from './docx';
import { writePartClosure, partSink, type CarriedPart } from './package-parts';
import { DocxImportError } from './sniff';
import { openDocxZip, readEntry, ZIP_LIMITS } from './zip-limits';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const DOCUMENT_XML = `<w:document xmlns:w="${W_NS}"><w:body><w:p><w:r><w:t>hello</w:t></w:r></w:p></w:body></w:document>`;

const zipOf = (files: Record<string, string | Uint8Array>) => {
  const zip = new JSZip();
  for (const [path, data] of Object.entries(files)) zip.file(path, data);
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
};

/** Rewrite the unpacked size `path`'s directory record states. */
const restate = (bytes: Uint8Array, path: string, size: number) => {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  for (let i = 0; i + 46 <= bytes.length; i++) {
    if (view.getUint32(i, true) !== 0x02014b50) continue;
    const len = view.getUint16(i + 28, true);
    const name = new TextDecoder().decode(bytes.subarray(i + 46, i + 46 + len));
    if (name === path) view.setUint32(i + 24, size, true);
  }
  return bytes;
};

const kindOf = (p: Promise<unknown>) =>
  p.then(
    () => 'opened',
    (e) => (e instanceof DocxImportError ? e.kind : e),
  );

describe('package limits', () => {
  it('refuses an entry that states more than a document holds, unread', async () => {
    const bomb = restate(
      await zipOf({ 'word/document.xml': DOCUMENT_XML }),
      'word/document.xml',
      0x7fffffff,
    );
    const err = await importFailure(importDocx(bomb));
    expect(err.kind).toBe('too-large');
  });

  it('stops an entry that unpacks past the size it states', async () => {
    const liar = restate(
      await zipOf({
        'word/document.xml': DOCUMENT_XML,
        'word/media/image1.png': new Uint8Array(4 * 1024 * 1024),
      }),
      'word/media/image1.png',
      10,
    );
    expect(await kindOf(importDocx(liar))).toBe('corrupt-zip');
    // Every form of read is held to it.
    const zip = await openDocxZip(liar);
    const entry = zip.file('word/media/image1.png')!;
    for (const type of ['string', 'base64', 'uint8array'] as const)
      expect(await kindOf(readEntry(entry, type))).toBe('corrupt-zip');
  });

  it('counts entries, one part, the whole, and the packing', async () => {
    const zeros = await zipOf({
      'word/document.xml': ' '.repeat(100_000),
      'word/media/a.bmp': new Uint8Array(100_000),
    });
    const within = (over: Partial<typeof ZIP_LIMITS>) =>
      kindOf(openDocxZip(zeros, { ...ZIP_LIMITS, ...over }));
    expect(await within({})).toBe('opened');
    expect(await within({ entries: 1 })).toBe('too-large');
    expect(await within({ part: 99_999 })).toBe('too-large');
    expect(await within({ xmlPart: 99_999 })).toBe('too-large');
    expect(await within({ total: 199_999 })).toBe('too-large');
    expect(await within({ ratioFloorXmlPart: 1000 })).toBe('too-large');
    expect(await within({ ratioFloorTotal: 1000, ratio: 50 })).toBe(
      'too-large',
    );
  });

  it('lets a large report of pictures through: they do not compress', async () => {
    const photo = new Uint8Array(300_000);
    for (let i = 0; i < photo.length; i += 65_536)
      crypto.getRandomValues(photo.subarray(i, i + 65_536));
    const bytes = await zipOf({
      'word/document.xml': DOCUMENT_XML,
      'word/media/a.jpg': photo,
    });
    expect(
      await kindOf(
        openDocxZip(bytes, { ...ZIP_LIMITS, ratioFloorTotal: 1000 }),
      ),
    ).toBe('opened');
  });

  it('reads the same as JSZip', async () => {
    const bytes = await zipOf({ 'a.xml': '<a>Việt Nam 𝑥</a>' });
    const entry = (await openDocxZip(bytes)).file('a.xml')!;
    expect(await readEntry(entry, 'string')).toBe('<a>Việt Nam 𝑥</a>');
    expect(await readEntry(entry, 'base64')).toBe(await entry.async('base64'));
    expect(await readEntry(entry, 'uint8array')).toEqual(
      await entry.async('uint8array'),
    );
  });

  it('writes a chain of parts of any length', () => {
    const n = 50_000;
    const parts: CarriedPart[] = Array.from({ length: n }, (_, i) => ({
      path: `word/charts/p${i}x.xml`,
      contentType: 'application/xml',
      data: '<a/>',
      ...(i + 1 < n && {
        rels: [{ id: 'rId1', type: 't', target: `word/charts/p${i + 1}x.xml` }],
      }),
    }));
    const sink = partSink();
    expect(writePartClosure('word/charts/p0x.xml', parts, sink)).not.toBeNull();
    expect(sink.overrides).toHaveLength(n);
  });
});
