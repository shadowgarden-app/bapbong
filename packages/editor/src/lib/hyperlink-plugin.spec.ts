import { hyperlinkPlugin } from './hyperlink-plugin';

describe('following a link', () => {
  const opened: string[] = [];
  beforeEach(() => {
    opened.length = 0;
    vi.stubGlobal('window', { open: (url: string) => opened.push(url) });
  });
  afterEach(() => {
    vi.unstubAllGlobals();
  });

  it.each([
    ['https://x.vn/a', 'https://x.vn/a'],
    ['mailto:a@x.vn', 'mailto:a@x.vn'],
    ['tel:113', 'tel:113'],
    ['www.google.com', 'https://www.google.com'],
    ['localhost:8080/a', 'https://localhost:8080/a'],
  ])('%s opens %s', (href, url) => {
    expect(hyperlinkPlugin().follow(href)).toBe(true);
    expect(opened).toEqual([url]);
  });

  it.each([
    'javascript:alert(1)',
    'JAVASCRIPT:1+alert(1)',
    'file:///C:/a.exe',
    'data:text/html,x',
    'ms-word:ofe|u|https://x.vn/a.docx',
  ])('%s opens nothing', (href) => {
    expect(hyperlinkPlugin().follow(href)).toBe(false);
    expect(opened).toEqual([]);
  });
});
