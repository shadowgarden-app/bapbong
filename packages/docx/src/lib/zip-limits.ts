/**
 * How much a .docx may unpack to, and reading its entries within that.
 *
 * A zip states each entry's unpacked size in its directory, and deflate packs
 * a thousand to one: a file of a few hundred KB can ask for gigabytes and take
 * the whole tab (or the shell's process) down with it. So the package is
 * weighed by its directory BEFORE anything is unpacked, and every read is held
 * to the size the directory stated — an entry that states a small size and
 * unpacks to a large one stops there.
 *
 * The limits are set from real documents, not from what is comfortable: photo
 * reports of a few hundred MB exist and must open. Pictures barely compress,
 * so size alone does not mark a bomb — size together with a compression no
 * real package of that size reaches does.
 */
import JSZip from 'jszip';
import { DocxImportError, IMPORT_ERROR_MESSAGES } from './sniff.js';

const MB = 1024 * 1024;

export interface ZipLimits {
  /** Entries in the package. */
  entries: number;
  /** All entries unpacked, bytes. */
  total: number;
  /** One entry unpacked, bytes. A picture becomes a base64 data URL, and
   *  V8 holds no string above ~512 MB. */
  part: number;
  /** One XML part unpacked, bytes: parsed, it costs many times its size. */
  xmlPart: number;
  /** Unpacked : packed, judged only above the two floors below. Word's own
   *  XML packs 10–60 to one. */
  ratio: number;
  ratioFloorTotal: number;
  ratioFloorXmlPart: number;
}

export const ZIP_LIMITS: ZipLimits = {
  entries: 65_535,
  total: 1024 * MB,
  part: 256 * MB,
  xmlPart: 128 * MB,
  ratio: 200,
  ratioFloorTotal: 256 * MB,
  ratioFloorXmlPart: 16 * MB,
};

/** What JSZip keeps of an entry it loaded (absent on one added by hand). */
interface LoadedData {
  uncompressedSize?: number;
  compressedSize?: number;
}

const dataOf = (entry: JSZip.JSZipObject): LoadedData =>
  (entry as unknown as { _data?: LoadedData })._data ?? {};

const tooLarge = (detail: string): DocxImportError =>
  new DocxImportError('too-large', IMPORT_ERROR_MESSAGES['too-large'], detail);

const corrupt = (detail: string): DocxImportError =>
  new DocxImportError(
    'corrupt-zip',
    IMPORT_ERROR_MESSAGES['corrupt-zip'],
    detail,
  );

/**
 * Open a package, refusing one that would unpack past `limits`. Throws a
 * classified {@link DocxImportError}: `corrupt-zip` when the archive will not
 * open, `too-large` when it would unpack to more than a document does.
 * Nothing is unpacked here — read entries with {@link readEntry}.
 */
export async function openDocxZip(
  bytes: ArrayBuffer | Uint8Array,
  limits: ZipLimits = ZIP_LIMITS,
): Promise<JSZip> {
  let zip: JSZip;
  try {
    zip = await JSZip.loadAsync(bytes);
  } catch (err) {
    // A PK header whose archive won't open: truncated download/copy.
    throw corrupt(err instanceof Error ? err.message : String(err));
  }
  const entries = Object.values(zip.files);
  if (entries.length > limits.entries)
    throw tooLarge(`${entries.length} entries`);
  let total = 0;
  for (const entry of entries) {
    if (entry.dir) continue;
    const { uncompressedSize: size = 0, compressedSize: packed = 0 } =
      dataOf(entry);
    total += size;
    const xml = /\.(?:xml|rels|vml)$/i.test(entry.name);
    if (
      size > (xml ? limits.xmlPart : limits.part) ||
      (xml && size > limits.ratioFloorXmlPart && size > packed * limits.ratio)
    )
      throw tooLarge(`${entry.name}: ${size} bytes unpacked from ${packed}`);
  }
  if (
    total > limits.total ||
    (total > limits.ratioFloorTotal && total > bytes.byteLength * limits.ratio)
  )
    throw tooLarge(`${total} bytes unpacked from ${bytes.byteLength}`);
  return zip;
}

/** JSZip's own streaming read (what `async()` is built on); its typings
 *  leave it out. */
interface StreamingEntry {
  internalStream(type: 'string' | 'base64' | 'uint8array'): {
    on(event: 'data', cb: (chunk: { length: number }) => void): unknown;
    pause(): unknown;
    accumulate(): Promise<unknown>;
  };
}

/** `entry.async(type)`, stopped as soon as the entry unpacks to more than its
 *  directory record stated — the size {@link openDocxZip} weighed. */
export function readEntry<T extends 'string' | 'base64' | 'uint8array'>(
  entry: JSZip.JSZipObject,
  type: T,
): Promise<T extends 'uint8array' ? Uint8Array : string> {
  type Out = T extends 'uint8array' ? Uint8Array : string;
  const stated = dataOf(entry).uncompressedSize;
  if (stated === undefined) return entry.async(type) as Promise<Out>;
  return new Promise<Out>((resolve, reject) => {
    const stream = (entry as unknown as StreamingEntry).internalStream(type);
    let got = 0;
    // Chunks are bytes, or text decoded from them — never longer than the
    // bytes it came from. (Base64 is encoded at the end, from bytes.)
    stream.on('data', (chunk) => {
      got += chunk.length;
      if (got <= stated) return;
      stream.pause();
      reject(corrupt(`${entry.name}: unpacks past its stated ${stated} bytes`));
    });
    stream.accumulate().then((out) => resolve(out as Out), reject);
  });
}
