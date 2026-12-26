const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

function createContext() {
  const source = fs.readFileSync(path.join(__dirname, '..', 'admin.js'), 'utf8');
  const end = source.indexOf('// ---- Event wiring');
  assert.ok(end > 0);
  const marked = {
    Renderer: class {},
    lexer: (text) => {
      if (text === 'gallery') return [
        { type: 'text', text: 'Gallery ' },
        { type: 'image', href: 'https://example.com/map.png', text: 'Map' },
        { type: 'html', text: '<script>unsafe()</script>' },
      ];
      if (text === 'caption') return [
        { type: 'link', href: 'https://example.com/info', text: 'Info' },
        { type: 'link', href: 'javascript:unsafe()', text: 'unsafe' },
      ];
      return [{ type: 'text', text }];
    },
    walkTokens: (tokens, callback) => tokens.forEach(callback),
    parser: (tokens, { renderer }) => tokens.map((token) => {
      if (token.type === 'image') return renderer.image(token.href, null, token.text);
      if (token.type === 'link') return renderer.link(token.href, null, token.text);
      if (token.type === 'html') return renderer.html(token.text);
      return token.text;
    }).join(''),
  };
  const context = vm.createContext({
    CONFIG: { clientId: 'test' },
    window: { location: { origin: 'https://gallery.example', pathname: '/', href: 'https://gallery.example/' } },
    URL,
    marked,
    testPhotos: [
      { name: 'photo.jpg', description: 'caption', location: { latitude: 78.2, longitude: 15.6 }, thumbnails: [{ large: { url: 'https://example.com/photo.jpg' } }] },
      { name: 'video.mp4', thumbnails: [{ medium: { url: 'https://example.com/video.jpg' } }] },
      { name: 'hidden.jpg', thumbnails: [{ large: { url: 'https://example.com/hidden.jpg' } }] },
    ],
    fetched: [],
  });
  vm.runInContext(source.slice(0, end), context);
  vm.runInContext(`
    photos = testPhotos;
    centralizedData = { 'HIDDEN.JPG': { hidden: true } };
    galleryDescriptionText = 'gallery';
    dayDescriptionTexts = { '2026-07-12': 'day description' };
    groupPhotosByDate = (items) => [{ key: '2026-07-12', label: 'Day', items }];
    fetchImageAsDataUrl = async (url) => {
      fetched.push(url);
      return 'data:image/png;base64,QUJD';
    };
    getImageDimensions = async () => ({ width: 1, height: 1 });
  `, context);
  return context;
}

test('HTML export embeds thumbnails and description images, preserving safe links', async () => {
  const context = createContext();
  const progress = [];
  const html = await context.generateGalleryHtml((current, total) => progress.push([current, total]));
  assert.deepEqual(progress, [[1, 2], [2, 2]]);
  assert.deepEqual(context.fetched, [
    'https://example.com/photo.jpg',
    'https://example.com/video.jpg',
    'https://example.com/map.png',
  ]);
  assert.equal((html.match(/<img src="data:image\/png;base64,QUJD"/g) || []).length, 3);
  assert.match(html, /Video thumbnail/);
  assert.match(html, /day description/);
  const captions = Array.from(html.matchAll(/<figcaption>(.*?)<\/figcaption>/gs), (match) => match[1]);
  assert.ok(captions.every((caption) => !/photo\.jpg|video\.mp4/.test(caption)));
  assert.match(html, /<a target="_blank" href="https:\/\/example\.com\/info" rel="noopener noreferrer">Info<\/a>/);
  assert.match(html, /<a target="_blank" href="https:\/\/www\.google\.com\/maps\?q=78\.2,15\.6" rel="noopener noreferrer">View on map<\/a>/);
  assert.doesNotMatch(html, /javascript:unsafe|<script>|hidden\.jpg|<video|<link|<script\s/);
  assert.match(html, /&lt;script&gt;unsafe\(\)&lt;\/script&gt;/);
  assert.match(html, /default-src 'none'; img-src data:/);
});

test('HTML export fails explicitly if an image cannot be embedded', async () => {
  const missing = createContext();
  missing.testPhotos[0].thumbnails = [];
  await assert.rejects(missing.generateGalleryHtml(), /No thumbnail available for "photo\.jpg"/);

  const failed = createContext();
  vm.runInContext("fetchImageAsDataUrl = async () => { throw new Error('HTTP 403'); }", failed);
  await assert.rejects(failed.generateGalleryHtml(), /photo\.jpg.*HTTP 403/);

  const unsupported = createContext();
  vm.runInContext("fetchImageAsDataUrl = async () => 'data:image/svg+xml;base64,QUJD'", unsupported);
  await assert.rejects(unsupported.generateGalleryHtml(), /supported raster image/);
});

test('HTML export reports failures for images embedded in descriptions', async () => {
  const context = createContext();
  vm.runInContext(`
    fetchImageAsDataUrl = async (url) => {
      if (url.endsWith('map.png')) throw new Error('HTTP 404');
      return 'data:image/png;base64,QUJD';
    };
  `, context);
  await assert.rejects(context.generateGalleryHtml(), /description image.*HTTP 404/);
});
