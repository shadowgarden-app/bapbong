import { pastedCarry, safeCarry } from './carry';
import { schema } from './model';

describe('safeCarry', () => {
  it('keeps what the importer carries, to the byte', () => {
    const rPr =
      '<w:bCs/><w:szCs w:val="26"/><w:lang w:val="vi-VN" w:eastAsia="ja-JP"/><w:rtl/>';
    expect(safeCarry('rPr', rPr)).toBe(rPr);
    const tblPr =
      '<w:tblpPr w:leftFromText="180" w:vertAnchor="text"/><w:tblW w:w="0" w:type="auto"/><w:tblCaption w:val="A &amp; B &lt;&quot;&gt;"/>';
    expect(safeCarry('tblPr', tblPr)).toBe(tblPr);
    const sdtPr =
      '<w:rPr><w:b/><w:sz w:val="22"/></w:rPr><w:alias w:val="Mục lục"/><w:id w:val="-12"/>' +
      '<w:docPartObj>\n  <w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/></w:docPartObj>';
    expect(safeCarry('sdtPr', sdtPr)).toBe(sdtPr);
  });

  it('drops what a property bag cannot hold, and keeps its neighbours', () => {
    // A field code, behind a property that is fine.
    expect(
      safeCarry(
        'pPr',
        '<w:bidi/><w:rPr/><w:r><w:instrText>DDEAUTO c:\\\\cmd</w:instrText></w:r>',
      ),
    ).toBeNull(); // … its text alone makes it no property bag
    expect(
      safeCarry(
        'pPr',
        '<w:bidi/><w:fldSimple w:instr="INCLUDEPICTURE http://x.vn"/><w:kinsoku/>',
      ),
    ).toBe('<w:bidi/><w:kinsoku/>');
    // Inside an element that is allowed.
    expect(
      safeCarry('tblPr', '<w:tblW w:w="1"><w:fldChar/></w:tblW><w:tblInd/>'),
    ).toBe('<w:tblInd/>');
    // Another bag's property would make the file unreadable in Word.
    expect(safeCarry('rPr', '<w:tblW w:w="1"/>')).toBeNull();
    // Nothing that points at a relationship or brings a namespace.
    expect(safeCarry('rPr', '<w:rtl r:id="rId1"/>')).toBeNull();
    expect(safeCarry('rPr', '<w:rtl xmlns:w="urn:x"/>')).toBeNull();
    expect(safeCarry('rPr', '<a:blip r:link="rId1"/>')).toBeNull();
  });

  it.each([
    ['closes its container', '</w:pPr><w:r><w:t>x</w:t></w:r><w:pPr>'],
    ['never closes', '<w:bidi>'],
    ['closes out of order', '<w:framePr><w:bidi></w:framePr></w:bidi>'],
    ['has text', '<w:bidi/>hello'],
    ['has a comment', '<!-- x --><w:bidi/>'],
    ['has an instruction', '<?x y?><w:bidi/>'],
    ['states an attribute twice', '<w:bidi w:val="1" w:val="0"/>'],
    ['has an unquoted attribute', '<w:bidi w:val=1/>'],
    ['names an entity', '<w:divId w:val="&x;"/>'],
    ['has a character XML has not', '<w:divId w:val="\u0001"/>'],
  ])('drops a fragment that %s', (_what, xml) => {
    expect(safeCarry('pPr', xml)).toBeNull();
  });
});

describe('pasted attributes', () => {
  const el = (attrs: Record<string, string>) => ({
    getAttribute: (n: string) => attrs[n] ?? null,
  });
  const read = (spec: unknown, attrs: Record<string, string>) =>
    (
      spec as { parseDOM: { getAttrs: (el: unknown) => unknown }[] }
    ).parseDOM[0].getAttrs(el(attrs)) as Record<string, unknown>;
  const { paragraph, table, table_row, table_cell, page_field } = schema.nodes;

  it('carry comes back with only its own fragments', () => {
    expect(
      pastedCarry(
        {
          pPr: '<w:bidi/>',
          tblPr: '<w:tblInd/>',
          other: 1,
          sdtStart: { pr: '<w:tag w:val="a"/>', endPr: '<w:r/>' },
          sdtEnd: 'yes',
        },
        ['pPr', 'markRPr'],
        true,
      ),
    ).toEqual({
      pPr: '<w:bidi/>',
      sdtStart: { pr: '<w:tag w:val="a"/>', endPr: null },
    });
    expect(pastedCarry('<w:bidi/>', ['pPr'])).toBeNull();
    const evil = { 'data-carry': '{"pPr":"</w:pPr><w:r/>"}' };
    expect(read(paragraph.spec, evil)['carry']).toBeNull();
    expect(
      read(schema.marks.carryRPr.spec, { 'data-carry-rpr': '<w:r/>' }),
    ).toBe(false);
  });

  it('values that are written into XML have the type they are written as', () => {
    const quote = '"/><w:r/><w:x w:y="';
    const side = (over: object) =>
      JSON.stringify({
        top: { width: 1, style: 'solid', color: '#000000', ...over },
      });
    const cell = (attrs: Record<string, string>) =>
      read(table_cell.spec, attrs);
    expect(cell({ 'data-borders': side({ color: quote }) })['borders']).toBe(
      null,
    );
    expect(cell({ 'data-borders': side({ width: quote }) })['borders']).toBe(
      null,
    );
    expect(cell({ 'data-borders': side({ style: quote }) })['borders']).toEqual(
      { top: { width: 1, style: 'solid', color: '#000000' } },
    );
    expect(cell({ 'data-borders': '{"left":false}' })['borders']).toEqual({
      left: false,
    });
    expect(
      cell({ style: `background-color: red${quote}` })['background'],
    ).toBeNull();
    expect(cell({ style: 'background-color: rgb(255, 0, 0)' })).toMatchObject({
      background: '#FF0000',
    });
    expect(cell({ 'data-valign': quote })['vAlign']).toBeNull();
    expect(cell({ 'data-colwidth': '[80,"x"]' })['colwidth']).toBeNull();
    expect(cell({ colspan: '2000000000' })['colspan']).toBe(1000);
    expect(read(table.spec, { 'data-align': quote })['align']).toBeNull();
    expect(
      read(table_row.spec, { 'data-height': '{"value":"9"}' })['height'],
    ).toBeNull();
    expect(
      read(schema.marks.footnote.spec, {
        'data-footnote': '1',
        'data-footnote-id': quote,
      }),
    ).toEqual({ num: 1, id: null });
  });

  it('a page number field comes back from the clipboard', () => {
    expect(read(page_field.spec, { 'data-page-field': 'pages' })).toEqual({
      kind: 'pages',
    });
    expect(read(page_field.spec, { 'data-page-field': 'x' })).toEqual({
      kind: 'page',
    });
  });
});
