import { schema } from '@shadow-garden/bapbong-model';
import {
  RenderCore,
  BapbongView,
  collectExternalImages,
  collectFontFamilies,
} from '../index.js';

// RenderCore / BapbongView wire a canvas + DOM, exercised end-to-end in the
// playground; here we assert the public surface plus the pure helpers (the
// node test env has no DOM, so construction is covered in-browser).
describe('bapbong-view exports', () => {
  it('exposes RenderCore + BapbongView as classes', () => {
    expect(typeof RenderCore).toBe('function');
    expect(typeof BapbongView).toBe('function');
  });
});

describe('collectFontFamilies', () => {
  it('always includes the engine default (Arial)', () => {
    const doc = schema.node('doc', null, [
      schema.node('paragraph', null, [schema.text('hi')]),
    ]);
    expect(collectFontFamilies(doc)).toContain('Arial');
  });

  it('gathers distinct fontFamily marks across documents', () => {
    const para = (text: string, family: string) =>
      schema.node('paragraph', null, [
        schema.text(text, [schema.marks['fontFamily'].create({ family })]),
      ]);
    const a = schema.node('doc', null, [para('x', 'Calibri')]);
    const b = schema.node('doc', null, [
      para('y', 'Times New Roman'),
      para('z', 'Calibri'),
    ]);
    const fams = collectFontFamilies(a, b, undefined);
    expect(fams).toContain('Calibri');
    expect(fams).toContain('Times New Roman');
    expect(fams).toContain('Arial');
    // distinct (Calibri appears in both docs but once in the result)
    expect(fams.filter((f) => f === 'Calibri')).toHaveLength(1);
  });
});

describe('collectExternalImages', () => {
  it('finds linked pictures wherever a node keeps them, once each', () => {
    const image = (attrs: Record<string, unknown>) =>
      schema.node('image', { src: '', ...attrs });
    const inside = (src: string) =>
      schema.node('paragraph', null, [image({ src })]).toJSON();
    const doc = schema.node('doc', null, [
      schema.node('paragraph', null, [
        image({ src: 'https://a.vn/1.png' }),
        image({ src: 'https://a.vn/1.png' }),
        image({ src: 'data:image/png;base64,AAAA' }),
        image({ textbox: { blocks: [inside('http://b.vn/2.png')] } }),
        image({
          frames: [{ x: 0, y: 0, blocks: [inside('http://c.vn/3.png')] }],
          vector: { ops: [{ kind: 'image', src: 'http://d.vn/4.png' }] },
        }),
      ]),
    ]);
    expect(collectExternalImages(doc, undefined).sort()).toEqual([
      'http://b.vn/2.png',
      'http://c.vn/3.png',
      'http://d.vn/4.png',
      'https://a.vn/1.png',
    ]);
  });
});
