const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

function createContext(tokens) {
  const source = fs.readFileSync(path.join(__dirname, '..', 'admin.js'), 'utf8');
  const end = source.indexOf('// ---- Event wiring');
  assert.ok(end > 0);
  const context = vm.createContext({
    CONFIG: { clientId: 'test' },
    window: { location: { origin: 'https://gallery.example', pathname: '/', href: 'https://gallery.example/' } },
    URL,
    console,
    marked: { lexer: () => [{ type: 'paragraph', tokens }] },
  });
  vm.runInContext(source.slice(0, end), context);
  return context;
}

function createDocument() {
  const output = [];
  let style = 'normal';
  return {
    output,
    getFont: () => ({ fontName: 'helvetica' }),
    setFont: (name, value) => { style = value; },
    setFontSize: () => {},
    setTextColor: () => {},
    getTextWidth: (text) => Array.from(text).length,
    text: (text, x, y) => output.push({ text, x, y, style }),
    textWithLink: (text, x, y, { url }) => output.push({ text, x, y, style, url }),
  };
}

test('PDF captions preserve formatting and clickable links across wrapped lines', () => {
  const tokens = [
    { type: 'text', text: 'See ' },
    { type: 'strong', tokens: [{ type: 'text', text: 'photos' }] },
    { type: 'text', text: ' ' },
    { type: 'link', href: 'https://example.com/trip', tokens: [{ type: 'text', text: 'here today' }] },
  ];
  const doc = createDocument();
  const context = createContext(tokens);
  const lines = context.layoutPdfCaption(doc, 'description', 12);
  const end = context.drawPdfCaption(doc, lines, 0, 10);
  const links = doc.output.filter((run) => run.url);
  assert.equal(end, 32);
  assert.equal(links.map((run) => run.text).join(''), 'here today');
  assert.ok(links.every((run) => run.url === 'https://example.com/trip'));
  assert.ok(doc.output.some((run) => run.text === 'photos' && run.style === 'bold'));
  assert.ok(doc.output.every((run) => run.x + run.text.length <= 12));
});

test('PDF captions retain long link text across multiple lines', () => {
  const tokens = [
    { type: 'link', href: 'https://example.com/', tokens: [{ type: 'text', text: 'abcdefghijklmnopqrstuv' }] },
  ];
  const doc = createDocument();
  const context = createContext(tokens);
  const lines = context.layoutPdfCaption(doc, 'description', 8);
  const end = context.drawPdfCaption(doc, lines, 0, 10);
  assert.equal(end, 43);
  assert.equal(doc.output.map((run) => run.text).join(''), 'abcdefghijklmnopqrstuv');
  assert.ok(doc.output.filter((run) => run.url).every((run) => run.url === 'https://example.com/'));
});

test('PDF captions do not create links for unsafe URLs', () => {
  const tokens = [
    { type: 'link', href: 'javascript:alert(1)', tokens: [{ type: 'text', text: 'unsafe' }] },
  ];
  const doc = createDocument();
  const context = createContext(tokens);
  context.drawPdfCaption(doc, context.layoutPdfCaption(doc, 'description', 100), 0, 10);
  assert.equal(doc.output.map((run) => run.text).join(''), 'unsafe');
  assert.ok(doc.output.every((run) => !run.url));
});

class PdfDocument {
  constructor() {
    this.pages = [[]];
    this.page = 0;
    this.fontSize = 10;
    this.fontStyle = 'normal';
    this.internal = {
      pageSize: { getWidth: () => 595, getHeight: () => 842 },
      getNumberOfPages: () => this.pages.length,
    };
  }

  addPage() { this.pages.push([]); this.page = this.pages.length - 1; }
  setPage(page) { this.page = page - 1; }
  getFont() { return { fontName: 'helvetica', fontStyle: this.fontStyle }; }
  getFontSize() { return this.fontSize; }
  setFont(name, style) { this.fontStyle = style; }
  setFontSize(size) { this.fontSize = size; }
  setTextColor() {}
  getTextWidth(text) { return Array.from(text).length; }
  splitTextToSize(text) { return [text]; }
  text(text, x, y) { this.pages[this.page].push({ text, x, y }); }
  textWithLink(text, x, y, { url }) { this.pages[this.page].push({ text, x, y, url }); }
}

test('PDF renders Markdown list links in gallery, day, and media descriptions', async () => {
  const list = {
    type: 'list',
    ordered: false,
    items: [
      { tokens: [{ type: 'text', text: '[Crocodile](https://example.com/croc)(young)', tokens: [
        { type: 'link', href: 'https://example.com/croc', tokens: [{ type: 'text', text: 'Crocodile' }] },
        { type: 'text', text: '(young)' },
      ] }] },
      { tokens: [{ type: 'text', text: '[Macaca](https://example.com/macaca)', tokens: [
        { type: 'link', href: 'https://example.com/macaca', tokens: [{ type: 'text', text: 'Macaca' }] },
      ] }] },
    ],
  };
  const context = createContext([]);
  context.marked.lexer = () => [list];
  context.window.jspdf = { jsPDF: PdfDocument };
  context.groups = [{
    key: '2026-07-12', label: 'Sunday, July 12, 2026',
    items: [{ name: 'photo.jpg', description: 'list' }],
  }];
  vm.runInContext(
    "photos = groups[0].items; groupPhotosByDate = () => groups; galleryDescriptionText = 'list'; dayDescriptionTexts = { '2026-07-12': 'list' };",
    context
  );
  const doc = await context.generateGalleryPdf();
  for (const page of doc.pages) {
    assert.ok(page.some((entry) => entry.text === 'Crocodile' && entry.url === 'https://example.com/croc'));
    assert.ok(page.some((entry) => entry.text === 'Macaca' && entry.url === 'https://example.com/macaca'));
    assert.ok(page.every((entry) => !entry.text.includes('[Crocodile]')));
    const crocodile = page.find((entry) => entry.text === 'Crocodile');
    const young = page.find((entry) => entry.text === '(young)');
    assert.equal(young.x, crocodile.x + crocodile.text.length);
  }
});

test('PDF captions keep literal bullet lines and their links', () => {
  const context = createContext([
    { type: 'text', text: 'Intro\n• ' },
    { type: 'link', href: 'https://example.com/one', tokens: [{ type: 'text', text: 'One' }] },
    { type: 'text', text: '\n• ' },
    { type: 'link', href: 'https://example.com/two', tokens: [{ type: 'text', text: 'Two' }] },
  ]);
  const doc = createDocument();
  const lines = context.layoutPdfCaption(doc, 'description', 100);
  context.drawPdfCaption(doc, lines, 0, 10);
  assert.equal(lines.length, 3);
  assert.equal(doc.output.find((entry) => entry.text === 'One').url, 'https://example.com/one');
  assert.equal(doc.output.find((entry) => entry.text === 'Two').url, 'https://example.com/two');
  assert.notEqual(doc.output.find((entry) => entry.text === 'One').y, doc.output.find((entry) => entry.text === 'Two').y);
});

test('PDF gallery descriptions place literal bullet links on separate lines', async () => {
  const context = createContext([
    { type: 'text', text: 'Intro\n• ' },
    { type: 'link', href: 'https://example.com/one', tokens: [{ type: 'text', text: 'One' }] },
    { type: 'text', text: '\n• ' },
    { type: 'link', href: 'https://example.com/two', tokens: [{ type: 'text', text: 'Two' }] },
  ]);
  context.window.jspdf = { jsPDF: PdfDocument };
  vm.runInContext("photos = []; galleryDescriptionText = 'description';", context);
  const doc = await context.generateGalleryPdf();
  const intro = doc.pages[0].find((entry) => entry.text === 'Intro');
  const one = doc.pages[0].find((entry) => entry.text === 'One');
  const two = doc.pages[0].find((entry) => entry.text === 'Two');
  assert.ok(intro.y < one.y && one.y < two.y);
  assert.equal(one.url, 'https://example.com/one');
  assert.equal(two.url, 'https://example.com/two');
});

test('PDF repeats the day header on every photo page without individual timestamps', async () => {
  const context = createContext([{ type: 'text', text: 'caption' }]);
  context.window.jspdf = { jsPDF: PdfDocument };
  context.groups = [
    { key: '2026-07-12', label: 'Sunday, July 12, 2026', items: Array.from({ length: 5 }, (_, i) => ({
      name: `photo${i}.jpg`, description: 'caption', photo: { takenDateTime: '2026-07-12T14:30:00Z' },
      location: { latitude: 10, longitude: 20 },
    })) },
    { key: 'unknown', label: 'Unknown date', items: [{ name: 'unknown.jpg', description: 'caption' }] },
  ];
  vm.runInContext('photos = groups.flatMap(group => group.items); groupPhotosByDate = () => groups;', context);
  const doc = await context.generateGalleryPdf();
  assert.equal(doc.pages.length, 6);
  assert.ok(doc.pages.slice(1, 4).every((page) => page.some((entry) => entry.text === 'Sunday, July 12, 2026' && entry.y === 40)));
  assert.ok(doc.pages.slice(4).every((page) => page.some((entry) => entry.text === 'Unknown date' && entry.y === 40)));
  assert.ok(doc.pages.flat().every((entry) => !entry.text.startsWith('Taken:')));
  assert.equal(doc.pages.flat().filter((entry) => entry.text === 'View on map').length, 5);
  for (const page of [doc.pages[2], doc.pages[3], doc.pages[5]]) {
    assert.ok(page.filter((entry) => entry.text === '(image unavailable)').every((entry) => entry.y > 64));
  }
});

test('PDF export excludes hidden photos and videos', async () => {
  const context = createContext([{ type: 'text', text: 'caption' }]);
  context.window.jspdf = { jsPDF: PdfDocument };
  context.items = [
    { name: 'visible.jpg', description: 'caption' },
    { name: 'hidden.jpg', description: 'caption' },
    { name: 'hidden.mp4', description: 'caption' },
  ];
  vm.runInContext(`
    photos = items;
    centralizedData = { 'HIDDEN.JPG': { hidden: true }, 'hidden.mp4': { hidden: true } };
    groupPhotosByDate = (list) => [{ key: 'unknown', label: 'Unknown date', items: list }];
  `, context);
  const progress = [];
  const doc = await context.generateGalleryPdf((current, total) => progress.push([current, total]));
  assert.deepEqual(progress, [[1, 1]]);
  assert.equal(doc.pages.flat().filter((entry) => entry.text === '(image unavailable)').length, 1);
});

test('a caption longer than two lines stays with its photo when space permits', async () => {
  const caption = 'abcdefgh'.repeat(140);
  const context = createContext([{ type: 'text', text: caption }]);
  context.window.jspdf = { jsPDF: PdfDocument };
  context.groups = [{
    key: '2026-07-12', label: 'Sunday, July 12, 2026',
    items: [{ name: 'photo.jpg', description: caption }],
  }];
  vm.runInContext('photos = groups[0].items; groupPhotosByDate = () => groups;', context);
  const doc = await context.generateGalleryPdf();
  const photoPage = doc.pages[2];
  assert.equal(doc.pages.length, 3);
  assert.equal(photoPage.filter((entry) => /^[a-h]+$/.test(entry.text)).map((entry) => entry.text).join(''), caption);
  assert.ok(!photoPage.some((entry) => entry.text.includes('continued')));
});

test('long PDF captions continue in full across pages without losing links or photos', async () => {
  const caption = 'abcdefgh'.repeat(5000);
  const secondCaption = 'ijklmnop'.repeat(5000);
  const context = createContext([]);
  context.marked.lexer = (source) => [{
    type: 'paragraph',
    tokens: source === caption || source === secondCaption
      ? [{ type: 'link', href: source === caption ? 'https://example.com/long' : 'https://example.com/second', tokens: [{ type: 'text', text: source }] }]
      : [{ type: 'text', text: source }],
  }];
  context.window.jspdf = { jsPDF: PdfDocument };
  context.groups = [{
    key: '2026-07-12',
    label: 'Sunday, July 12, 2026',
    items: Array.from({ length: 5 }, (_, i) => ({
      name: `photo${i}.jpg`, description: i === 0 ? caption : i === 1 ? secondCaption : `caption${i}`,
      location: { latitude: 10, longitude: 20 },
    })),
  }];
  vm.runInContext('photos = groups[0].items; groupPhotosByDate = () => groups;', context);
  const doc = await context.generateGalleryPdf();
  const all = doc.pages.flat();
  const linkRuns = all.filter((entry) => entry.url === 'https://example.com/long');
  assert.equal(linkRuns.map((entry) => entry.text).join(''), caption);
  assert.equal(all.filter((entry) => entry.url === 'https://example.com/second').map((entry) => entry.text).join(''), secondCaption);
  assert.ok(doc.pages.length >= 6);
  assert.ok(doc.pages.slice(1).every((page) => page.some((entry) => entry.text === 'Sunday, July 12, 2026')));
  for (const number of [1, 2]) {
    assert.ok(all.some((entry) => entry.text === `(description continued: item ${number})`));
    assert.ok(all.some((entry) => entry.text === `Item ${number} (description continued)`));
  }
  assert.ok(all.every((entry) => !entry.text.includes('.jpg')));
  assert.equal(all.filter((entry) => entry.text === '(image unavailable)').length, 5);
  assert.equal(all.filter((entry) => entry.text === 'View on map').length, 5);
  assert.ok(all.every((entry) => entry.y <= 842 - 20));
});
