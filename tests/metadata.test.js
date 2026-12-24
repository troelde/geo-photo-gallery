const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const root = path.join(__dirname, '..');
const graph = 'https://graph.microsoft.com/v1.0';
const albumUrl = 'https://1drv.ms/a/example';
const ref = { driveId: 'drive', id: 'root' };
const files = [
  { id: 'old-folder', name: 'metadata', folder: {}, parentReference: ref },
  { id: 'intro', name: 'description.md', file: {}, parentReference: ref },
  { id: 'day', name: '20260712-description.md', file: {}, parentReference: ref },
  { id: 'yaml', name: 'photos.yaml', file: {}, parentReference: ref },
];

function response(body, status = 200) {
  return {
    ok: status >= 200 && status < 300,
    status,
    text: async () => body,
    json: async () => JSON.parse(body),
  };
}

function loadFunctions(filename, fetch) {
  const source = fs.readFileSync(path.join(root, filename), 'utf8');
  const end = source.indexOf('// ---- MSAL Auth');
  assert.notEqual(end, -1);
  const context = vm.createContext({
    CONFIG: { clientId: 'test' },
    window: { location: { origin: 'http://localhost', pathname: '/' } },
    URL,
    URLSearchParams,
    btoa: (text) => Buffer.from(text).toString('base64'),
    jsyaml: { load: JSON.parse, dump: JSON.stringify },
    fetch,
  });
  vm.runInContext(source.slice(0, end), context);
  return context;
}

for (const filename of ['app.js', 'admin.js']) {
  test(`${filename} reads metadata from the root and ignores the old folder`, async () => {
    const requests = [];
    const contents = new Map([
      [`${graph}/drives/drive/items/root:/gallery.yaml:/content`, JSON.stringify({
        photoAlbum: { shareURL: albumUrl },
      })],
      [`${graph}/drives/drive/items/root:/photos.yaml:/content`, '{"photo.jpg":{"description":"caption"}}'],
      [`${graph}/drives/drive/items/intro/content`, 'Gallery intro'],
      [`${graph}/drives/drive/items/day/content`, 'Day intro'],
      [`${graph}/drives/drive/items/root:/description.md:/content`, 'Gallery intro'],
    ]);
    const context = loadFunctions(filename, async (url) => {
      requests.push(url);
      assert.ok(contents.has(url), `Unexpected request: ${url}`);
      return response(contents.get(url));
    });

    assert.equal(await context.fetchPhotoAlbumShareUrl(files, 'token'), albumUrl);
    const overrides = await context.fetchCentralizedMetadata(files, 'token');
    assert.equal(overrides['photo.jpg'].description, 'caption');
    if (filename === 'app.js') {
      const descriptions = await context.fetchDescriptions(files, 'token');
      assert.equal(descriptions.global, 'Gallery intro');
      assert.equal(descriptions.byDate.get('2026-07-12'), 'Day intro');
    } else {
      assert.equal(await context.fetchGalleryDescription(files, 'token'), 'Gallery intro');
      const days = await context.fetchDayDescriptions(files, 'token');
      assert.equal(days.get('2026-07-12'), 'Day intro');
    }
    assert.ok(requests.every((url) => !url.includes('/metadata/')));
  });

  test(`${filename} treats a missing root gallery.yaml as an unconfigured album`, async () => {
    const context = loadFunctions(filename, async () => response('', 404));
    assert.equal(await context.fetchPhotoAlbumShareUrl(files, 'token'), null);
  });
}

test('admin saves metadata to the shared folder, not the album or old subfolder', async () => {
  const requests = [];
  const context = loadFunctions('admin.js', async (url, options) => {
    requests.push({ url, ...options });
    return response('');
  });
  context.testFiles = files;
  vm.runInContext("sharedFolderItems = testFiles; lastAccessToken = 'token'; centralizedData = {'photo.jpg': {description: 'updated'}};", context);

  assert.equal(await context.saveCentralizedMetadata(), true);
  assert.equal(await context.saveGalleryDescription('Introduction'), true);
  assert.equal(await context.saveDayDescription('2026-07-12', 'Day'), true);
  assert.deepEqual(requests.map((request) => request.url), [
    `${graph}/drives/drive/items/root:/photos.yaml:/content`,
    `${graph}/drives/drive/items/root:/description.md:/content`,
    `${graph}/drives/drive/items/root:/20260712-description.md:/content`,
  ]);
  assert.ok(requests.every((request) => request.method === 'PUT'));
  assert.equal(requests[1].body, 'Introduction');
  assert.equal(requests[2].body, 'Day');
});

test('gallery reads root description files from subsequent listing pages', async () => {
  const context = loadFunctions('app.js', async (url) => {
    if (url.startsWith(`${graph}/shares/`)) {
      return response(JSON.stringify({ value: files.slice(0, 1), '@odata.nextLink': 'https://next-page' }));
    }
    if (url === 'https://next-page') return response(JSON.stringify({ value: files.slice(1) }));
    if (url === `${graph}/drives/drive/items/intro/content`) return response('Intro');
    if (url === `${graph}/drives/drive/items/day/content`) return response('Day');
    assert.fail(`Unexpected request: ${url}`);
  });
  const listing = await context.fetchShareChildren('token', 'https://1drv.ms/f/example');
  const descriptions = await context.fetchDescriptions(listing.items, 'token');
  assert.equal(descriptions.global, 'Intro');
  assert.equal(descriptions.byDate.get('2026-07-12'), 'Day');
});
