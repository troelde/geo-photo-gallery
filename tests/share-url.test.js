const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

function createContext(url) {
  const nodes = new Map();
  const document = {
    getElementById(id) {
      if (!nodes.has(id)) nodes.set(id, {
        value: '',
        hidden: true,
        textContent: '',
        addEventListener(name, callback) { this[name] = callback; },
        focus() { this.focused = true; },
      });
      return nodes.get(id);
    },
  };
  const parsed = new URL(url);
  const location = {
    href: parsed.href,
    search: parsed.search,
    assign(value) { this.assigned = value; },
  };
  const context = vm.createContext({ document, window: { location }, URL, URLSearchParams });
  vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'share-url.js'), 'utf8'), context);
  context.setupShareUrlForm();
  return { context, nodes, location };
}

test('a valid query URL is used without prompting', () => {
  const shareUrl = 'https://1drv.ms/f/example?x=1&y=two';
  const { context, nodes } = createContext(`https://gallery.example/?shareUrl=${encodeURIComponent(shareUrl)}`);
  assert.equal(context.requestShareUrl(), shareUrl);
  assert.equal(nodes.get('share-url-form').hidden, true);
});

test('missing or invalid query URLs display the input form', () => {
  for (const search of ['', '?shareUrl=', '?shareUrl=http%3A%2F%2Fexample.com', '?shareUrl=not-a-url']) {
    const { context, nodes } = createContext(`https://gallery.example/${search}`);
    assert.equal(context.requestShareUrl(), null);
    assert.equal(nodes.get('share-url-form').hidden, false);
    if (search && search !== '?shareUrl=') {
      assert.match(nodes.get('share-url-error').textContent, /valid HTTPS/);
    }
  }
});

test('form validates input and preserves encoded share URL and page parameters', () => {
  const { context, nodes, location } = createContext('https://gallery.example/admin.html?other=1#section');
  context.requestShareUrl();
  const input = nodes.get('share-url-input');
  const submit = nodes.get('share-url-form').submit;
  const event = { preventDefault() {} };
  input.value = 'http://example.com/';
  submit(event);
  assert.equal(location.assigned, undefined);
  assert.equal(input.focused, true);
  assert.match(nodes.get('share-url-error').textContent, /valid HTTPS/);

  const shareUrl = 'https://1drv.ms/f/example?x=1&y=two';
  input.value = `  ${shareUrl}  `;
  submit(event);
  const destination = new URL(location.assigned);
  assert.equal(destination.pathname, '/admin.html');
  assert.equal(destination.searchParams.get('shareUrl'), shareUrl);
  assert.equal(destination.searchParams.get('other'), '1');
  assert.equal(destination.hash, '#section');
});
