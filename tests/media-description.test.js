const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

function createContext(marked) {
  const source = fs.readFileSync(path.join(__dirname, '..', 'app.js'), 'utf8');
  const helperEnd = source.indexOf('// ---- MSAL Auth');
  const escapeStart = source.indexOf('function escapeHtml(');
  const escapeEnd = source.indexOf('\n}', escapeStart) + 2;
  assert.ok(helperEnd > 0 && escapeStart > helperEnd && escapeEnd > escapeStart);
  const context = vm.createContext({
    CONFIG: { clientId: 'test' },
    window: { location: { origin: 'https://gallery.example', pathname: '/', href: 'https://gallery.example/' } },
    URL,
    console,
    marked,
  });
  vm.runInContext(source.slice(0, helperEnd) + source.slice(escapeStart, escapeEnd), context);
  return context;
}

class Renderer {
  link(href, title, text) {
    return `<a href="${href}">${text}</a>`;
  }

  image(href, title, text) {
    return `<img src="${href}" alt="${text}">`;
  }
}

test('media descriptions render Markdown with safe links and escaped HTML', () => {
  const marked = {
    Renderer,
    parse: (text, { renderer }) => [
      '<strong>bold</strong>',
      renderer.link('https://example.com', null, 'safe'),
      renderer.link('javascript:alert(1)', null, 'unsafe'),
      renderer.image('data:text/html,unsafe', null, 'image'),
      renderer.html('<img src=x onerror=alert(1)>'),
    ].join(' '),
  };
  const element = {};
  createContext(marked).renderMediaDescription(element, '**bold**');
  assert.equal(element.hidden, false);
  assert.match(element.innerHTML, /<strong>bold<\/strong>/);
  assert.match(element.innerHTML, /target="_blank" rel="noopener noreferrer" href="https:\/\/example.com\/"/);
  assert.doesNotMatch(element.innerHTML, /href="javascript:|<img /);
  assert.match(element.innerHTML, /&lt;img src=x onerror=alert\(1\)&gt;/);
});

test('tooltips render formatting without links or images', () => {
  const marked = {
    Renderer,
    parse: (text, { renderer }) => [
      '<strong>bold</strong>',
      renderer.link('https://example.com', null, '<em>link label</em>'),
      renderer.image('https://example.com/image.jpg', null, 'image alt'),
      renderer.html('<script>alert(1)</script>'),
    ].join(' '),
  };
  const element = {};
  createContext(marked).renderMediaDescription(element, 'description', { allowLinks: false });
  assert.match(element.innerHTML, /<strong>bold<\/strong>/);
  assert.match(element.innerHTML, /<em>link label<\/em>/);
  assert.match(element.innerHTML, /image alt/);
  assert.doesNotMatch(element.innerHTML, /<a |<img |<script>/);
});

test('missing descriptions clear the previous caption', () => {
  const element = { textContent: 'Previous caption' };
  createContext(undefined).renderMediaDescription(element, '');
  assert.equal(element.hidden, true);
  assert.equal(element.textContent, '');
});

test('descriptions remain visible as text if the Markdown parser is unavailable', () => {
  const element = {};
  createContext(undefined).renderMediaDescription(element, '**caption**');
  assert.equal(element.hidden, false);
  assert.equal(element.textContent, '**caption**');
});

test('gallery omits tooltips for missing descriptions but keeps accessible filenames', () => {
  const source = fs.readFileSync(path.join(__dirname, '..', 'app.js'), 'utf8');
  const end = source.indexOf('// ---- Event Wiring');
  assert.ok(end > 0);
  const makeElement = () => ({
    children: [],
    attributes: {},
    classList: { add() {} },
    appendChild(child) { this.children.push(child); },
    setAttribute(name, value) { this.attributes[name] = value; },
    addEventListener() {},
    set innerHTML(value) { this.textContent = value; },
  });
  const grid = makeElement();
  const count = makeElement();
  const context = vm.createContext({
    CONFIG: { clientId: 'test' },
    window: { location: { origin: 'https://gallery.example', pathname: '/', href: 'https://gallery.example/' } },
    document: {
      getElementById: (id) => id === 'photo-grid' ? grid : count,
      createElement: makeElement,
    },
    URL,
    console,
    marked: { Renderer, parse: (text) => text },
  });
  vm.runInContext(source.slice(0, end), context);
  vm.runInContext("groupItemsByDate = (items) => [{ label: 'Day', items }]", context);
  const items = [
    { name: 'null.jpg', description: null },
    { name: 'missing.jpg' },
    { name: 'blank.jpg', description: '   ' },
    { name: 'caption.jpg', description: 'Caption' },
  ];
  context.renderGallery(items);
  const cards = grid.children[1].children;
  for (let i = 0; i < 3; i++) {
    assert.equal(cards[i].children.length, 0);
    assert.equal(cards[i].attributes['aria-label'], items[i].name);
  }
  assert.equal(cards[3].children[0].className, 'photo-tooltip markdown-body');
  assert.equal(cards[3].children[0].textContent, 'Caption');
  assert.equal(cards[3].attributes['aria-label'], 'Caption');
});

test('lightbox omits filenames for photos and videos while retaining descriptions and dates', () => {
  const source = fs.readFileSync(path.join(__dirname, '..', 'app.js'), 'utf8');
  const end = source.indexOf('// ---- Event Wiring');
  assert.ok(end > 0);
  const nodes = new Map();
  const context = vm.createContext({
    CONFIG: { clientId: 'test' },
    window: { location: { origin: 'https://gallery.example', pathname: '/' } },
    document: {
      getElementById(id) {
        if (!nodes.has(id)) nodes.set(id, {
          addEventListener() {},
          removeAttribute() {},
          pause() {},
          load() {},
        });
        return nodes.get(id);
      },
    },
    URL,
    console,
  });
  vm.runInContext(source.slice(0, end), context);
  vm.runInContext('renderMediaDescription = (el, text) => { el.textContent = text; }', context);

  context.showLightboxItem({
    name: 'photo.jpg',
    description: 'Photo description',
    photo: { takenDateTime: '2026-07-12T12:30:00Z' },
    '@microsoft.graph.downloadUrl': 'https://example.com/photo',
  });
  const info = nodes.get('lightbox-info');
  assert.match(info.textContent, /2026/);
  assert.doesNotMatch(info.textContent, /photo\.jpg/);
  assert.equal(info.hidden, false);
  assert.equal(nodes.get('lightbox-description').textContent, 'Photo description');

  context.showLightboxItem({
    name: 'video.mp4',
    description: 'Video description',
    '@microsoft.graph.downloadUrl': 'https://example.com/video',
  });
  assert.equal(info.textContent, '');
  assert.equal(info.hidden, true);
  assert.equal(nodes.get('lightbox-description').textContent, 'Video description');
});
