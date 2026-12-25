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
