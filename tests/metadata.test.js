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

  test(`${filename} reports a missing root gallery.yaml`, async () => {
    const context = loadFunctions(filename, async () => response('', 404));
    await assert.rejects(context.fetchPhotoAlbumShareUrl(files, 'token'), /gallery\.yaml is required/);
  });

  test(`${filename} rejects missing album URLs and empty folders`, async () => {
    const context = loadFunctions(filename, async () => response('{"photoAlbum":{}}'));
    await assert.rejects(context.fetchPhotoAlbumShareUrl(files, 'token'), /photoAlbum\.shareURL/);
    await assert.rejects(context.fetchPhotoAlbumShareUrl([], 'token'), /Cannot locate gallery\.yaml/);
  });

  test(`${filename} rejects invalid album URLs`, async () => {
    for (const url of ['', '   ', 'http://example.com/', 'not a URL']) {
      const context = loadFunctions(filename, async () => response(JSON.stringify({
        photoAlbum: { shareURL: url },
      })));
      await assert.rejects(context.fetchPhotoAlbumShareUrl(files, 'token'), /gallery\.yaml/);
    }
  });
}

function loadForGalleryFlow(filename, galleryFile) {
  const source = fs.readFileSync(path.join(root, filename), 'utf8');
  const end = source.search(/\/\/ ---- Event [Ww]iring/);
  assert.ok(end > 0);
  const nodes = new Map();
  const context = vm.createContext({
    CONFIG: { clientId: 'test', shareUrl: 'https://1drv.ms/f/folder' },
    window: { location: { origin: 'http://localhost', pathname: '/', search: '' } },
    document: {
      getElementById: (id) => {
        if (!nodes.has(id)) nodes.set(id, { addEventListener() {} });
        return nodes.get(id);
      },
    },
    URL,
    URLSearchParams,
    btoa: (text) => Buffer.from(text).toString('base64'),
    jsyaml: { load: JSON.parse },
    fetch: async () => galleryFile,
    testErrors: [],
    testCalls: [],
    testResult: [],
    testFiles: files,
    testAlbumUrl: albumUrl,
  });
  vm.runInContext(source.slice(0, end), context);
  vm.runInContext(`
    username = 'test';
    getTokenRedirect = async () => 'token';
    showError = (message) => testErrors.push(message);
    clearError = () => {};
    showLoading = () => {};
    fetchCentralizedMetadata = async () => ({});
    ${filename === 'app.js' ? `
      fetchShareChildren = async (token, url) => {
        testCalls.push(url);
        return { ok: true, items: url === CONFIG.shareUrl
          ? [...testFiles, { name: 'folder.jpg', file: { mimeType: 'image/jpeg' } }]
          : [{ name: 'album.jpg', file: { mimeType: 'image/jpeg' } }] };
      };
      fetchDescriptions = async () => ({ global: null, byDate: new Map() });
      renderGallery = (items) => testResult.push(...items.map((item) => item.name));
      plotPhotosOnMap = () => {};
      renderGalleryDescription = () => {};
    ` : `
      fetchFolderChildren = async (token, url) => {
        testCalls.push(url);
        return { ok: true, items: url === CONFIG.shareUrl
          ? [...testFiles, { name: 'folder.jpg', file: { mimeType: 'image/jpeg' } }]
          : [{ name: 'album.jpg', file: { mimeType: 'image/jpeg' } }] };
      };
      fetchGalleryDescription = async () => '';
      fetchDayDescriptions = async () => new Map();
      computeDayDescriptionDates = () => [];
      renderDescriptionPreview = () => {};
      renderDayDescriptionList = () => {};
      switchTab = () => {};
      renderPhotoList = () => testResult.push(...photos.map((item) => item.name));
    `}
  `, context);
  return context;
}

for (const filename of ['app.js', 'admin.js']) {
  test(`${filename} uses only album media and reports missing album configuration`, async () => {
    const loadName = filename === 'app.js' ? 'loadPhotos' : 'loadAdminData';
    const missing = loadForGalleryFlow(filename, response('', 404));
    await missing[loadName]();
    assert.match(missing.testErrors[0], /gallery\.yaml is required/);
    assert.equal(missing.testCalls.length, 1);
    assert.deepEqual(missing.testResult, []);

    const configured = loadForGalleryFlow(filename, response(JSON.stringify({
      photoAlbum: { shareURL: albumUrl },
    })));
    await configured[loadName]();
    assert.deepEqual(configured.testErrors, []);
    assert.deepEqual(configured.testCalls, ['https://1drv.ms/f/folder', albumUrl]);
    assert.deepEqual(configured.testResult, ['album.jpg']);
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
