import { isExternalImage, isSafeHref } from './url.js';

describe('isExternalImage', () => {
  it.each([
    'https://example.com/pixel.png',
    'http://192.168.1.1/reboot',
    'HTTP:example.com/a',
    '//example.com/a.png',
    '\\\\server\\share\\a.png',
    '/\\example.com/a.png',
    ' https://example.com/a.png',
    'ht\ntps://example.com/a.png',
    'file:///etc/passwd',
  ])('%j is fetched', (src) => {
    expect(isExternalImage(src)).toBe(true);
  });

  it.each(['', 'data:image/png;base64,AAAA', 'blob:x', '/assets/a.png?v=1'])(
    '%j is at hand',
    (src) => {
      expect(isExternalImage(src)).toBe(false);
    },
  );
});

describe('isSafeHref', () => {
  it.each([
    'https://x.vn/a',
    'mailto:a@x.vn',
    'tel:+84901',
    '#_Toc1',
    'www.google.com',
    'docs/a.docx?x=a:b',
  ])('follows %j', (href) => {
    expect(isSafeHref(href)).toBe(true);
  });

  it.each([
    'javascript:alert(1)',
    ' JavaScript:alert(1)',
    'java\nscript:alert(1)',
    '\u0001javascript:alert(1)',
    'data:text/html,x',
    'vbscript:x',
    'file:///C:/a.exe',
    'ms-word:ofe|u|https://x.vn/a.docx',
  ])('does not follow %j', (href) => {
    expect(isSafeHref(href)).toBe(false);
  });
});
