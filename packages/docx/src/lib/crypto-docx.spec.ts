import { CfbReader, writeCfb } from './cfb';
import {
  decryptOfficeFile,
  decryptPackage,
  parseEncryptionInfo,
  reencryptOfficeFile,
  unlockOfficeFile,
  verifyPassword,
  WrongPasswordError,
} from './crypto-docx';
import { buildCfb, buildEncryptedDocx } from './crypto-docx.spec-helper';

// ── Tests ───────────────────────────────────────────────────────────

describe('CfbReader', () => {
  it('reads streams from both the mini-FAT and the FAT', async () => {
    const small = new TextEncoder().encode('a small stream, under the cutoff');
    const big = crypto.getRandomValues(new Uint8Array(9000)); // > 4096 → FAT
    const cfb = buildCfb([
      { name: 'EncryptionInfo', data: small },
      { name: 'EncryptedPackage', data: big },
    ]);
    const r = new CfbReader(cfb);
    expect(r.streamNames().sort()).toEqual([
      'EncryptedPackage',
      'EncryptionInfo',
    ]);
    expect(r.readStream('EncryptionInfo')).toEqual(small);
    expect(r.readStream('EncryptedPackage')).toEqual(big);
    expect(r.readStream('Nope')).toBeNull();
  });

  it('links the directory tree, so conforming readers can see the streams', () => {
    // Regression: entries used to be written with empty child/sibling
    // pointers. A linear scan (ours) still found them; every reader that
    // walks the tree from the root — Word included — saw an EMPTY container.
    const file = writeCfb([
      { name: 'EncryptionInfo', data: new Uint8Array(300).fill(7) },
      { name: 'EncryptedPackage', data: new Uint8Array(9000).fill(9) },
    ]);
    const view = new DataView(file.buffer);
    const dir = 512 + 1 * 512; // sector 1 holds the directory
    const CHILD = 76;
    const RIGHT = 72;
    const rootChild = view.getUint32(dir + 0 * 128 + CHILD, true);
    expect(rootChild).not.toBe(0xffffffff); // the root must point at something
    // …and that entry chains on to the second, ordered by name length
    // (EncryptionInfo = 14 before EncryptedPackage = 16).
    const next = view.getUint32(dir + rootChild * 128 + RIGHT, true);
    expect(next).not.toBe(0xffffffff);
    const nameAt = (slot: number) => {
      const off = dir + slot * 128;
      const len = view.getUint16(off + 64, true);
      let n = '';
      for (let i = 0; i + 1 < len - 2; i += 2)
        n += String.fromCharCode(view.getUint16(off + i, true));
      return n;
    };
    expect(nameAt(rootChild)).toBe('EncryptionInfo');
    expect(nameAt(next)).toBe('EncryptedPackage');
    // And it still round-trips through our own reader.
    const r = new CfbReader(file);
    expect(r.readStream('EncryptionInfo')?.length).toBe(300);
    expect(r.readStream('EncryptedPackage')?.length).toBe(9000);
  });

  it('allocates what the file holds, not what it states', () => {
    const file = buildCfb([
      { name: 'EncryptedPackage', data: new Uint8Array(5000).fill(9) },
      { name: 'EncryptionInfo', data: new Uint8Array(300).fill(7) },
    ]);
    const view = new DataView(file.buffer);
    const dir = 512 + 1 * 512;
    for (let slot = 1; slot <= 2; slot++)
      view.setUint32(dir + slot * 128 + 120, 400 * 1024 * 1024, true);
    const r = new CfbReader(file);
    expect(r.readStream('EncryptedPackage')!.length).toBeLessThanOrEqual(
      file.length,
    );
    expect(r.readStream('EncryptionInfo')!.length).toBeLessThanOrEqual(
      file.length,
    );
  });

  it('ends a chain that loops after the sectors the file has', () => {
    const file = buildCfb([
      { name: 'EncryptedPackage', data: new Uint8Array(9000).fill(9) },
    ]);
    const view = new DataView(file.buffer);
    // The directory's own FAT entry, and the DIFAT, point at themselves.
    view.setUint32(512 + 1 * 4, 1, true);
    view.setUint32(68, 1, true);
    const r = new CfbReader(file);
    // Root + stream, once per sector the file has room for at most.
    expect(r.streamNames().length).toBeLessThan(file.length / 512);
  });

  it('rejects bytes that are not a compound file', () => {
    expect(() => new CfbReader(new TextEncoder().encode('PK not ole'))).toThrow(
      /compound file/,
    );
  });
});

describe('Agile decryption', () => {
  const plain = () => {
    // Something longer than one 4096-byte segment, so segment IV derivation
    // is exercised rather than assumed.
    const b = crypto.getRandomValues(new Uint8Array(10_000));
    b.set([0x50, 0x4b, 0x03, 0x04]); // looks like the zip it stands in for
    return b;
  };

  it('round-trips a password-protected package', async () => {
    const source = plain();
    const file = await buildEncryptedDocx(source, 'hùng lâm 123');
    const r = new CfbReader(file);
    const info = parseEncryptionInfo(r.readStream('EncryptionInfo')!);
    expect(info.password.spinCount).toBe(50);
    expect(info.keyData.keyBits).toBe(256);

    const key = await verifyPassword('hùng lâm 123', info);
    const out = await decryptPackage(
      r.readStream('EncryptedPackage')!,
      key,
      info.keyData,
    );
    expect(out.length).toBe(source.length);
    expect(out).toEqual(source);
  });

  it('rejects a wrong password locally, before any bulk work', async () => {
    const file = await buildEncryptedDocx(plain(), 'correct horse');
    const r = new CfbReader(file);
    const info = parseEncryptionInfo(r.readStream('EncryptionInfo')!);
    await expect(verifyPassword('battery staple', info)).rejects.toBeInstanceOf(
      WrongPasswordError,
    );
  });

  it('decryptOfficeFile unwraps straight to the inner bytes', async () => {
    const source = plain();
    const file = await buildEncryptedDocx(source, 'mật khẩu');
    expect(await decryptOfficeFile(file, 'mật khẩu')).toEqual(source);
    await expect(decryptOfficeFile(file, 'sai')).rejects.toBeInstanceOf(
      WrongPasswordError,
    );
  });

  it('re-encrypts edited content so the SAME password still opens it', async () => {
    const original = plain();
    const file = await buildEncryptedDocx(original, 'giữ nguyên mật khẩu');
    const { plain: got, material } = await unlockOfficeFile(
      file,
      'giữ nguyên mật khẩu',
    );
    expect(got).toEqual(original);

    // Edit, save, reopen — with the password the user already knows.
    const edited = plain();
    const saved = await reencryptOfficeFile(edited, material);
    const reopened = await decryptOfficeFile(saved, 'giữ nguyên mật khẩu');
    expect(reopened).toEqual(edited);
    // …and only that password.
    await expect(decryptOfficeFile(saved, 'khác')).rejects.toBeInstanceOf(
      WrongPasswordError,
    );
  });

  it('gives every save a fresh package key and salt', async () => {
    // Same content saved twice must not produce the same ciphertext: the
    // keyData salt derives the segment IVs, so reusing it would leak which
    // parts of a document changed between two versions.
    const file = await buildEncryptedDocx(plain(), 'pw');
    const { material } = await unlockOfficeFile(file, 'pw');
    const content = plain();
    const a = await reencryptOfficeFile(content, material);
    const b = await reencryptOfficeFile(content, material);
    const pkg = (f: Uint8Array) =>
      new CfbReader(f).readStream('EncryptedPackage')!;
    expect(pkg(a)).not.toEqual(pkg(b));
    // Both still open, and to the same content.
    expect(await decryptOfficeFile(a, 'pw')).toEqual(content);
    expect(await decryptOfficeFile(b, 'pw')).toEqual(content);
  });

  it('re-encrypting keeps the original key-derivation parameters', async () => {
    const file = await buildEncryptedDocx(plain(), 'pw', 77);
    const { material } = await unlockOfficeFile(file, 'pw');
    const saved = await reencryptOfficeFile(plain(), material);
    const info = parseEncryptionInfo(
      new CfbReader(saved).readStream('EncryptionInfo')!,
    );
    expect(info.password.spinCount).toBe(77); // not silently weakened
    expect(info.keyData.keyBits).toBe(256);
  });

  it('refuses key parameters no reader should spend time on', async () => {
    const file = await buildEncryptedDocx(plain(), 'pw');
    const info = new CfbReader(file).readStream('EncryptionInfo')!;
    const xml = new TextDecoder().decode(info.subarray(8));
    const withXml = (next: string) => {
      const body = new TextEncoder().encode(next);
      const out = new Uint8Array(8 + body.length);
      out.set(info.subarray(0, 8));
      out.set(body, 8);
      return out;
    };
    const swap = (from: string, to: string) => {
      expect(xml).toContain(from);
      return () => parseEncryptionInfo(withXml(xml.replaceAll(from, to)));
    };
    // Office's own ceiling is ten million rounds.
    expect(swap('spinCount="50"', 'spinCount="10000000"')).not.toThrow();
    expect(swap('spinCount="50"', 'spinCount="10000001"')).toThrow(/spin/);
    expect(swap('spinCount="50"', 'spinCount="1e999"')).toThrow(/spin/);
    expect(swap('spinCount="50"', 'spinCount="-1"')).toThrow(/spin/);
    expect(swap('hashSize="64"', 'hashSize="1e12"')).toThrow(/hash size/);
    expect(swap('keyBits="256"', 'keyBits="8e12"')).toThrow(/key size/);
    expect(swap('blockSize="16"', 'blockSize="8e12"')).toThrow(/block size/);
    expect(() =>
      parseEncryptionInfo(withXml(xml + ' '.repeat(70_000))),
    ).toThrow(/too long/);
  });

  it('refuses non-Agile encryption instead of guessing', () => {
    const legacy = new Uint8Array(16);
    new DataView(legacy.buffer).setUint16(0, 3, true); // Standard, not Agile
    new DataView(legacy.buffer).setUint16(2, 2, true);
    expect(() => parseEncryptionInfo(legacy)).toThrow(/only Agile/);
  });
});
