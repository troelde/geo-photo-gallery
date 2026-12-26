// ============================================================
// Geo Photo Gallery — Application Logic
//
// Auth pattern (redirect flow) adapted from Microsoft's official
// sample: ms-identity-javascript-v2 (app/authRedirect.js).
//
// We use full-page redirects instead of popups because popup-based
// auth relies on the opener window polling the popup's URL to detect
// completion and close it — this polling can be silently throttled
// or blocked by some browsers, leaving the popup open indefinitely
// even after a fully successful sign-in. Redirect flow avoids that
// class of problem entirely.
// ============================================================

const GRAPH_API = 'https://graph.microsoft.com/v1.0';

/** MSAL config - mirrors ms-identity-javascript-v2/app/authConfig.js */
const msalConfig = {
  auth: {
    clientId: CONFIG.clientId,
    authority: 'https://login.microsoftonline.com/consumers',
    // Redirect flow lands back on this same app page; handleRedirectPromise()
    // (called at boot) picks up the response after the round-trip.
    redirectUri: window.location.origin + window.location.pathname,
  },
  cache: {
    cacheLocation: 'sessionStorage',
    storeAuthStateInCookie: false,
  },
};

// Request both scopes at sign-in so a single consent screen covers
// everything the app needs (avoids a second redirect round-trip).
const loginRequest = { scopes: ['User.Read', 'Files.Read'] };
const tokenRequest = { scopes: ['Files.Read'] };

let msalInstance = null;
let username = '';
let homeAccountId = null; // more reliable account key than username; used with getAccount()
let leafletMap = null;
let lastMapBounds = null; // re-applied once the map tab becomes visible
let photoMarkers = new Map(); // item -> Leaflet marker, so the lightbox can jump to a photo's pin
let photos = [];
let sortedPhotos = []; // chronologically flattened order, used for lightbox prev/next
let currentPhotoIndex = -1; // index into sortedPhotos of the currently open lightbox photo
let currentLightboxItem = null;
let pendingAccessToken = null; // set when handleRedirectPromise() itself returns a Graph token
let lastAccessToken = null; // cached for on-demand full-res fetches from the lightbox

// ---- Helpers ------------------------------------------------

/** Encode a OneDrive share URL into the Graph API shareId format. */
function encodeShareUrl(url) {
  const b64 = btoa(url)
    .replace(/=+$/, '')
    .replace(/\//g, '_')
    .replace(/\+/g, '-');
  return 'u!' + b64;
}

/** Return true for MP4 files; the gallery intentionally supports MP4,
 *  rather than every possible video container, for broad browser playback
 *  compatibility. */
function isMp4Item(item) {
  return item?.file?.mimeType === 'video/mp4' ||
    /\.mp4$/i.test(item?.name ?? '');
}

function getFilenameTakenDate(name) {
  const match = name?.match(/(?:^|[^0-9])(\d{8})[_-](\d{6})(?=[^0-9]|$)/);
  if (!match) return null;

  const [, datePart, timePart] = match;
  const year = Number(datePart.slice(0, 4));
  const month = Number(datePart.slice(4, 6));
  const day = Number(datePart.slice(6, 8));
  const hour = Number(timePart.slice(0, 2));
  const minute = Number(timePart.slice(2, 4));
  const second = Number(timePart.slice(4, 6));
  const date = new Date(Date.UTC(year, month - 1, day, hour, minute, second));

  if (
    date.getUTCFullYear() !== year ||
    date.getUTCMonth() !== month - 1 ||
    date.getUTCDate() !== day ||
    date.getUTCHours() !== hour ||
    date.getUTCMinutes() !== minute ||
    date.getUTCSeconds() !== second
  ) {
    return null;
  }
  return date;
}

function getItemDateOverride(item, centralizedData) {
  const key = Object.keys(centralizedData ?? {}).find(
    (name) => name.toLowerCase() === item?.name?.toLowerCase()
  );
  const value = key == null ? null : centralizedData[key]?.date;
  if (value instanceof Date && !isNaN(value)) return value;
  if (typeof value === 'string') {
    const match = value.trim().match(/^(\d{4}-\d{2}-\d{2})(?:[T ](\d{2}:\d{2}))?$/);
    if (match) {
      const [, datePart, timePart] = match;
      const date = new Date(`${datePart}T${timePart ?? '00:00'}:00Z`);
      if (!isNaN(date)) return date;
    }
  }
  return null;
}

function getItemTakenDate(item, centralizedData) {
  const dateOverride = getItemDateOverride(item, centralizedData);
  if (dateOverride) return dateOverride;

  const filenameDate = getFilenameTakenDate(item?.name);
  if (isMp4Item(item) && filenameDate) return filenameDate;

  const taken = item?.photo?.takenDateTime;
  if (taken) {
    const date = new Date(taken);
    if (!isNaN(date)) return date;
  }
  if (filenameDate) return filenameDate;
  const created = item?.createdDateTime;
  if (created) {
    const date = new Date(created);
    if (!isNaN(date)) return date;
  }
  const modified = item?.lastModifiedDateTime;
  if (modified) {
    const date = new Date(modified);
    if (!isNaN(date)) return date;
  }
  return null;
}

/** Redeem a sharing link, then fetch its children, following nextLink pages. */
async function fetchShareChildren(token, shareUrl) {
  const shareId = encodeShareUrl(shareUrl);
  const headers = token ? { Authorization: `Bearer ${token}` } : {};
  const redemption = await fetch(`${GRAPH_API}/shares/${shareId}`, {
    headers: { ...headers, Prefer: 'redeemSharingLink' },
  });
  if (!redemption.ok) return { ok: false, status: redemption.status, stage: 'redemption' };

  const firstPage =
    `${GRAPH_API}/shares/${shareId}/driveItem/children` +
    `?$expand=thumbnails&$top=200`;

  const items = [];
  let url = firstPage;

  while (url) {
    const resp = await fetch(url, { headers });
    if (!resp.ok) return { ok: false, status: resp.status };
    const data = await resp.json();
    items.push(...(data.value ?? []));
    url = data['@odata.nextLink'] ?? null;
  }

  return { ok: true, items };
}

/** Reads the required photo album link from the shared folder's gallery.yaml. */
async function fetchGalleryConfig(rootItems, token) {
  if (!token) throw new Error('Sign in to read gallery.yaml.');

  const anyItem = rootItems.find((i) => i.parentReference?.driveId);
  const driveId = anyItem?.parentReference?.driveId;
  const rootId = anyItem?.parentReference?.id;
  if (!driveId || !rootId) {
    throw new Error('Cannot locate gallery.yaml in the shared folder. Add the file to the folder root.');
  }

  const url =
    `${GRAPH_API}/drives/${driveId}/items/${rootId}:/gallery.yaml:/content`;
  const resp = await fetch(url, {
    headers: { Authorization: `Bearer ${token}` },
  });
  if (resp.status === 404) {
    throw new Error('gallery.yaml is required in the shared folder root.');
  }
  if (!resp.ok) {
    throw new Error(`Could not read gallery.yaml (HTTP ${resp.status}).`);
  }
  if (typeof jsyaml === 'undefined') {
    throw new Error('Could not parse gallery.yaml because the YAML parser is unavailable.');
  }

  const data = jsyaml.load(await resp.text());
  if (data?.title != null && typeof data.title !== 'string') {
    throw new Error('gallery.yaml title must be a string.');
  }
  const shareUrl = data?.photoAlbum?.shareURL;
  if (typeof shareUrl !== 'string' || !shareUrl.trim()) {
    throw new Error('gallery.yaml must set photoAlbum.shareURL to an album URL.');
  }

  let parsedUrl;
  try {
    parsedUrl = new URL(shareUrl.trim());
  } catch {
    throw new Error('gallery.yaml contains an invalid photoAlbum.shareURL.');
  }
  if (parsedUrl.protocol !== 'https:') {
    throw new Error('gallery.yaml photoAlbum.shareURL must use HTTPS.');
  }

  return { photoAlbumShareUrl: parsedUrl.href, title: data?.title?.trim() || '' };
}

/** Looks in the shared folder for:
 *   - `description.md` — an overall gallery intro/description
 *   - `YYYYMMDD-description.md` — a per-day description, shown under that
 *     day's heading in the gallery (YYYYMMDD must match a date group's key)
 *  Returns { global: string|null, byDate: Map<'YYYY-MM-DD', string> }.
 *  Missing files or any failure just yields empty results — this
 *  is a nice-to-have, not required for the gallery to function. */
async function fetchDescriptions(rootItems, token) {
  const empty = { global: null, byDate: new Map() };

  if (!token) return empty;

  try {
    const files = rootItems.filter((c) => c.file);

    const fetchText = async (file) => {
      const driveId = file.parentReference?.driveId;
      if (!driveId) {
        console.error(`Missing drive ID for ${file.name}.`);
        return null;
      }
      const contentUrl = `${GRAPH_API}/drives/${driveId}/items/${file.id}/content`;
      const resp = await fetch(contentUrl, {
        headers: { Authorization: `Bearer ${token}` },
      });
      return resp.ok ? await resp.text() : null;
    };

    const globalFile = files.find(
      (c) => c.name?.toLowerCase() === 'description.md'
    );
    const dateFileRegex = /^(\d{8})-description\.md$/i;
    const dateFiles = files
      .map((c) => ({ file: c, match: c.name?.match(dateFileRegex) }))
      .filter((x) => x.match);

    const [globalText, ...dateTexts] = await Promise.all([
      globalFile ? fetchText(globalFile) : Promise.resolve(null),
      ...dateFiles.map((x) => fetchText(x.file)),
    ]);

    const byDate = new Map();
    dateFiles.forEach((x, i) => {
      const text = dateTexts[i];
      if (!text) return;
      const raw = x.match[1]; // YYYYMMDD
      const key = `${raw.slice(0, 4)}-${raw.slice(4, 6)}-${raw.slice(6, 8)}`;
      byDate.set(key, text);
    });

    return { global: globalText, byDate };
  } catch {
    return empty;
  }
}

/** Applies GPS/description/date override fields from a parsed YAML
 *  data object (the centralized photos.yaml entry) onto a
 *  photo, in place. Any field present (non-null) in the YAML data
 *  overrides the photo's real EXIF/OneDrive value for that field --
 *  this lets photos.yaml both fill gaps (missing EXIF) and correct
 *  wrong/undesired EXIF data. Fields omitted from the YAML entry are
 *  left untouched. A blank/whitespace-only description does NOT count
 *  as an override (falls back to the real EXIF/OneDrive description
 *  instead) -- this avoids silently hiding real captions left over
 *  from data that had an empty `description:` key written but no
 *  actual override intended. */
function applyYamlFallbackFields(photo, data) {
  if (!data) return;

  const pos = data.position ?? {};
  const lat = pos.lat ?? pos.latitude;
  const lon = pos.long ?? pos.lon ?? pos.lng ?? pos.longitude;
  if (typeof lat === 'number' && typeof lon === 'number') {
    photo.location = { latitude: lat, longitude: lon };
  }

  if (typeof data.description === 'string' && data.description.trim()) {
    photo.description = data.description;
  }

  if (data.date != null) {
    let isoDateTime = null;
    if (data.date instanceof Date && !isNaN(data.date)) {
      // js-yaml parses unquoted timestamps that include seconds
      // (e.g. YYYY-MM-DDTHH:MM:SS) as Date objects rather than
      // strings.
      isoDateTime = data.date.toISOString();
    } else if (typeof data.date === 'string') {
      // Accepts "YYYY-MM-DD" (date only) or "YYYY-MM-DDTHH:MM"
      // (date + time, no seconds) -- both stay strings under
      // js-yaml since neither matches its full timestamp regex.
      const match = data.date
        .trim()
        .match(/^(\d{4}-\d{2}-\d{2})(?:[T ](\d{2}:\d{2}))?$/);
      if (match) {
        const [, datePart, timePart] = match;
        isoDateTime = `${datePart}T${timePart ?? '00:00'}:00Z`;
      }
    }
    if (isoDateTime) {
      photo.photo = { ...photo.photo, takenDateTime: isoDateTime };
    }
  }
}

/** Fetches the centralized photos.yaml file, if present: a
 *  single YAML mapping of photo filename -> {position, description,
 *  date}. This is the sole source of GPS/description/date fallback
 *  data for the gallery (legacy per-photo <name>.yaml sidecars are no
 *  longer read here -- see applyYamlFallbacks below). Path-addressed
 *  directly off the shared folder's own root item, so no folder
 *  search is needed -- any child's parentReference already points at
 *  that root driveId/id. A missing file means no overrides. */
async function fetchCentralizedMetadata(rootItems, token) {
  if (!token) throw new Error('Sign in to read photos.yaml.');
  if (typeof jsyaml === 'undefined') throw new Error('Could not parse photos.yaml because the YAML parser is unavailable.');

  const anyItem = rootItems.find((i) => i.parentReference?.driveId);
  const driveId = anyItem?.parentReference?.driveId;
  const rootId = anyItem?.parentReference?.id;
  if (!driveId || !rootId) throw new Error('Cannot locate photos.yaml in the shared folder.');

  const url =
    `${GRAPH_API}/drives/${driveId}/items/${rootId}:/photos.yaml:/content`;
  const resp = await fetch(url, {
    headers: { Authorization: `Bearer ${token}` },
  });
  if (resp.status === 404) return {};
  if (!resp.ok) throw new Error(`Could not read photos.yaml (HTTP ${resp.status}).`);
  const data = jsyaml.load(await resp.text());
  if (data == null) return {};
  if (typeof data !== 'object' || Array.isArray(data)) {
    throw new Error('photos.yaml must contain a mapping of filenames to metadata.');
  }
  return data;
}

/** Looks up per-photo overrides in the centralized photos.yaml
 *  file (see fetchCentralizedMetadata) and applies them onto matching
 *  photos, in place. Per-photo entries can provide:
 *   - a `position` dict with `lat`/`long` (or `latitude`/`longitude`,
 *     decimal degrees) used as the photo's GPS location so it shows up
 *     on the map;
 *   - a `description` string used as the photo's subtitle;
 *   - a `date` string (`YYYY-MM-DD` or `YYYY-MM-DDTHH:MM`) used as the
 *     photo's taken date/time (for date-grouping/sorting).
 *  Any of these present (non-null) in a photo's YAML entry overrides
 *  that photo's real OneDrive/EXIF value for the same field -- this
 *  both fills gaps (missing EXIF) and lets you correct wrong/undesired
 *  EXIF data. Fields omitted from the YAML entry are left untouched. */
function applyYamlFallbacks(photos, centralizedData) {
  const centralizedByName = new Map(
    Object.keys(centralizedData || {}).map((name) => [
      name.toLowerCase(),
      centralizedData[name],
    ])
  );
  if (!centralizedByName.size) return;

  for (const photo of photos) {
    const centralEntry = centralizedByName.get(photo.name.toLowerCase());
    if (centralEntry) applyYamlFallbackFields(photo, centralEntry);
  }
}

/** Renders fetched markdown (if any) into the gallery description box. */
function renderGalleryDescription(markdown) {
  const el = document.getElementById('gallery-description');
  if (!markdown || typeof marked === 'undefined') {
    el.hidden = true;
    return;
  }
  el.innerHTML = marked.parse(markdown, { renderer: markdownLinkRenderer() });
  el.hidden = false;
}

/** A marked.js renderer that makes every link open in a new tab, so
 *  clicking a link in the gallery description doesn't navigate away
 *  from the gallery itself. */
function markdownLinkRenderer() {
  const renderer = new marked.Renderer();
  const defaultLink = renderer.link.bind(renderer);
  renderer.link = (href, title, text) =>
    defaultLink(href, title, text).replace(
      '<a ',
      '<a target="_blank" rel="noopener noreferrer" '
    );
  return renderer;
}

function renderMediaDescription(element, description, { allowLinks = true } = {}) {
  element.hidden = !description;
  if (!description) {
    element.textContent = '';
    return;
  }
  if (typeof marked === 'undefined') {
    console.warn('Markdown parser unavailable; displaying the media description as plain text.');
    element.textContent = description;
    return;
  }

  const renderer = markdownLinkRenderer();
  const renderLink = renderer.link.bind(renderer);
  const renderImage = renderer.image.bind(renderer);
  const safeUrl = (href, protocols) => {
    try {
      const url = new URL(href, window.location.href);
      return protocols.includes(url.protocol) ? url.href : null;
    } catch {
      return null;
    }
  };
  renderer.html = (html) => escapeHtml(html);
  renderer.link = (href, title, text) => {
    if (!allowLinks) return text;
    const url = safeUrl(href, ['http:', 'https:', 'mailto:']);
    return url ? renderLink(url, title, text) : text;
  };
  renderer.image = (href, title, text) => {
    if (!allowLinks) return escapeHtml(text);
    const url = safeUrl(href, ['http:', 'https:']);
    return url ? renderImage(url, title, text) : escapeHtml(text);
  };
  element.innerHTML = marked.parse(description, { renderer });
}

// ---- MSAL Auth ------------------------------------------------
// Pattern adapted from ms-identity-javascript-v2/app/authRedirect.js

function initMsal() {
  if (!CONFIG.clientId) return null;
  return new msal.PublicClientApplication(msalConfig);
}

/** Picks up a cached account (if any) after page load. */
function selectAccount() {
  if (!msalInstance) return;
  const currentAccounts = msalInstance.getAllAccounts();
  if (currentAccounts.length === 0) {
    return;
  } else if (currentAccounts.length > 1) {
    console.warn('Multiple accounts detected, using the first one.');
    username = currentAccounts[0].username;
    homeAccountId = currentAccounts[0].homeAccountId;
    updateAuthUI(currentAccounts[0]);
  } else {
    username = currentAccounts[0].username;
    homeAccountId = currentAccounts[0].homeAccountId;
    updateAuthUI(currentAccounts[0]);
  }
}

/**
 * Processes the response from a redirect round-trip (either a login
 * or a token acquisition). Must be called once on every page load,
 * before checking for cached accounts.
 */
async function handleRedirectResponse() {
  if (!msalInstance) return;
  try {
    const response = await msalInstance.handleRedirectPromise();
    if (response !== null) {
      username = response.account.username;
      homeAccountId = response.account.homeAccountId;
      updateAuthUI(response.account);
      // If this redirect was a token request (not just a login), we
      // already have a usable Graph access token - no extra round-trip.
      if (response.accessToken) {
        pendingAccessToken = response.accessToken;
      }
    } else {
      selectAccount();
    }
  } catch (err) {
    showError('Sign-in failed: ' + err.message);
  }
}

function signIn() {
  if (!msalInstance) {
    showError(
      'No clientId set in config.js. Follow the setup steps in README.md to register a free Azure app.'
    );
    return;
  }
  msalInstance.loginRedirect(loginRequest); // navigates away; page reloads on return
}

async function signOut() {
  if (!msalInstance) return;
  const logoutRequest = {
    account: msalInstance.getAccount({ homeAccountId }),
    postLogoutRedirectUri: msalConfig.auth.redirectUri,
  };
  await msalInstance.logoutRedirect(logoutRequest); // navigates away
}

/**
 * Acquire a Graph access token: try the silent (cached) flow first,
 * fall back to a full-page redirect only when silent acquisition
 * genuinely requires user interaction.
 */
async function getTokenRedirect(request) {
  const account = msalInstance.getAccount({ homeAccountId });
  if (!account) return null;

  const fullRequest = { ...request, account };
  try {
    const result = await msalInstance.acquireTokenSilent(fullRequest);
    return result.accessToken;
  } catch (error) {
    console.warn('Silent token acquisition failed, redirecting for consent.', error);
    if (error instanceof msal.InteractionRequiredAuthError) {
      msalInstance.acquireTokenRedirect(fullRequest); // navigates away
      return null;
    }
    throw error;
  }
}


// ---- UI Helpers ---------------------------------------------

function updateAuthUI(account) {
  document.getElementById('auth-status').textContent =
    account ? (account.name || account.username) : '';
  document.getElementById('signin-btn').hidden =
    !!(account || !CONFIG.clientId);
  document.getElementById('signout-btn').hidden = !account;
}

function showLoading(visible) {
  document.getElementById('loading').hidden = !visible;
}

function showError(msg) {
  const el = document.getElementById('error-msg');
  el.innerHTML = msg;
  el.hidden = false;
}

function clearError() {
  const el = document.getElementById('error-msg');
  el.hidden = true;
  el.textContent = '';
}

// ---- Gallery ------------------------------------------------

/** Formats a Date as a group heading, e.g. "Saturday, July 12, 2025". */
function formatDateGroup(date) {
  return date.toLocaleDateString(undefined, {
    weekday: 'long',
    year: 'numeric',
    month: 'long',
    day: 'numeric',
  });
}

/** Groups items by the calendar day they were taken (falls back to
 *  "Unknown date" when no photo.takenDateTime is available), sorted
 *  chronologically (oldest day first). Within each day, photos are
 *  sorted by their exact taken time, oldest first. */
function groupItemsByDate(items, centralizedData) {
  const groups = new Map(); // key: 'YYYY-MM-DD' or 'unknown' -> { label, date, items }

  items.forEach((item) => {
    const taken = getItemTakenDate(item, centralizedData);
    let key = 'unknown';
    let date = null;
    let label = 'Unknown date';

    if (taken && !isNaN(taken)) {
      key = taken.toISOString().slice(0, 10);
      date = taken;
      label = formatDateGroup(taken);
    }

    if (!groups.has(key)) groups.set(key, { key, label, date, items: [] });
    groups.get(key).items.push(item);
  });

  groups.forEach((group) => {
    group.items.sort((a, b) => {
      const ta = getItemTakenDate(a, centralizedData);
      const tb = getItemTakenDate(b, centralizedData);
      if (!ta && !tb) return 0;
      if (!ta) return 1;
      if (!tb) return -1;
      return ta - tb; // oldest first within the day
    });
  });

  return [...groups.values()].sort((a, b) => {
    if (!a.date && !b.date) return 0;
    if (!a.date) return 1; // unknown-date group last
    if (!b.date) return -1;
    return a.date - b.date; // chronological: oldest day first
  });
}

function renderGallery(items, dateDescriptions = new Map(), centralizedData = {}) {
  const grid = document.getElementById('photo-grid');
  const countEl = document.getElementById('photo-count');
  grid.innerHTML = '';
  countEl.textContent = `${items.length} item${items.length !== 1 ? 's' : ''}`;

  const groups = groupItemsByDate(items, centralizedData);
  sortedPhotos = groups.flatMap((g) => g.items);

  groups.forEach((group) => {
    const heading = document.createElement('h2');
    heading.className = 'date-heading';
    heading.textContent = `${group.label} · ${group.items.length} item${
      group.items.length !== 1 ? 's' : ''
    }`;
    grid.appendChild(heading);

    const dayMarkdown = dateDescriptions.get(group.key);
    if (dayMarkdown && typeof marked !== 'undefined') {
      const dayDesc = document.createElement('div');
      dayDesc.className = 'date-description markdown-body';
      dayDesc.innerHTML = marked.parse(dayMarkdown, {
        renderer: markdownLinkRenderer(),
      });
      grid.appendChild(dayDesc);
    }

    const row = document.createElement('div');
    row.className = 'date-group-grid';

    group.items.forEach((item) => {
      const thumb = item.thumbnails?.[0]?.medium?.url ?? '';
      const card = document.createElement('div');
      card.className = 'photo-card';
      card.setAttribute('role', 'button');
      card.setAttribute('tabindex', '0');
      card.innerHTML = `<img src="${thumb}" alt="${escapeHtml(item.name)}" loading="lazy" />`;
      let label = item.name;
      if (typeof item.description === 'string' && item.description.trim()) {
        const tooltip = document.createElement('div');
        tooltip.className = 'photo-tooltip markdown-body';
        tooltip.setAttribute('aria-hidden', 'true');
        renderMediaDescription(tooltip, item.description, { allowLinks: false });
        label = tooltip.textContent || item.name;
        card.appendChild(tooltip);
      }
      card.setAttribute('aria-label', label);
      if (isMp4Item(item)) {
        card.classList.add('video-card');
        const badge = document.createElement('span');
        badge.className = 'video-badge';
        badge.textContent = '▶';
        badge.setAttribute('aria-hidden', 'true');
        card.appendChild(badge);
      }
      card.addEventListener('click', () => openLightbox(item));
      card.addEventListener('keydown', (e) => {
        if (e.key === 'Enter' || e.key === ' ') openLightbox(item);
      });
      row.appendChild(card);
    });

    grid.appendChild(row);
  });
}

function openLightbox(item) {
  currentPhotoIndex = sortedPhotos.indexOf(item);
  showLightboxItem(item);
  document.getElementById('lightbox').hidden = false;
  const multiplePhotos = sortedPhotos.length > 1;
  document.getElementById('lightbox-prev').disabled = !multiplePhotos;
  document.getElementById('lightbox-next').disabled = !multiplePhotos;
}

function showNextPhoto() {
  if (!sortedPhotos.length) return;
  currentPhotoIndex = (currentPhotoIndex + 1) % sortedPhotos.length;
  showLightboxItem(sortedPhotos[currentPhotoIndex]);
}

function showPrevPhoto() {
  if (!sortedPhotos.length) return;
  currentPhotoIndex =
    (currentPhotoIndex - 1 + sortedPhotos.length) % sortedPhotos.length;
  showLightboxItem(sortedPhotos[currentPhotoIndex]);
}

function showLightboxItem(item) {
  const lb = document.getElementById('lightbox');
  const img = document.getElementById('lightbox-img');
  const video = document.getElementById('lightbox-video');
  const videoSource = document.getElementById('lightbox-video-source');
  const videoError = document.getElementById('lightbox-video-error');
  const info = document.getElementById('lightbox-info');
  const descriptionEl = document.getElementById('lightbox-description');
  currentLightboxItem = item;
  videoError.hidden = true;
  videoError.textContent = '';

  const placeholder =
    item.thumbnails?.[0]?.large?.url || item.thumbnails?.[0]?.medium?.url || '';
  if (isMp4Item(item)) {
    video.pause();
    video.removeAttribute('src');
    const downloadUrl = item['@microsoft.graph.downloadUrl'];
    if (downloadUrl) videoSource.src = downloadUrl;
    else videoSource.removeAttribute('src');
    video.hidden = false;
    video.poster = placeholder;
    video.controls = true;
    video.preload = 'metadata';
    img.hidden = true;
    video.load();
  } else {
    video.pause();
    videoSource.removeAttribute('src');
    video.load();
    video.hidden = true;
    img.hidden = false;
    img.src = item['@microsoft.graph.downloadUrl'] || placeholder;
    img.alt = item.name;
  }

  renderMediaDescription(descriptionEl, item.description);

  const loc = item.location;
  const date = item.photo?.takenDateTime
    ? '📅 ' +
      new Date(item.photo.takenDateTime).toLocaleString(undefined, {
        dateStyle: 'medium',
        timeStyle: 'short',
      })
    : '';

  info.textContent = date;
  info.hidden = !date;

  const viewOnMapBtn = document.getElementById('lightbox-view-on-map');
  const hasGps = loc?.latitude != null && loc?.longitude != null;
  viewOnMapBtn.hidden = !hasGps;
  viewOnMapBtn.onclick = hasGps ? () => showPhotoOnMap(item) : null;
  viewOnMapBtn.title = hasGps
    ? `${loc.latitude.toFixed(5)}, ${loc.longitude.toFixed(5)}`
    : '';

  lb.hidden = false;

  if (!item['@microsoft.graph.downloadUrl']) {
    fetchFullResUrl(item).then((url) => {
      if (lb.hidden || currentLightboxItem !== item) return;
      if (!url) {
        if (isMp4Item(item)) {
          videoError.textContent = 'Could not retrieve this video from OneDrive. Please try again.';
          videoError.hidden = false;
        }
      } else if (isMp4Item(item) && !video.hidden) {
        videoSource.src = url;
        video.load();
      } else if (!isMp4Item(item) && img.alt === item.name) {
        img.src = url;
      }
    });
  }
}

document.getElementById('lightbox-video').addEventListener('error', () => {
  const error = document.getElementById('lightbox-video-error');
  const messages = {
    2: 'Could not load this video from OneDrive. Check access to the shared file and try again.',
    3: 'The browser could not decode this MP4. Its video codec may not be supported here (for example, HEVC/H.265).',
    4: 'The browser does not support this video format or MIME type. The MP4 may use an unsupported codec.',
  };
  error.textContent = messages[document.getElementById('lightbox-video').error?.code] ??
    'Could not play this video in the current browser.';
  error.hidden = false;
});

/** Fetch the full-resolution download URL when the children listing
 *  does not include @microsoft.graph.downloadUrl. */
async function fetchFullResUrl(item) {
  const driveId = item.parentReference?.driveId;
  if (!driveId || !lastAccessToken) return null;

  try {
    // Graph omits @microsoft.graph.downloadUrl when $select is used.
    const resp = await fetch(`${GRAPH_API}/drives/${driveId}/items/${item.id}`, {
      headers: { Authorization: `Bearer ${lastAccessToken}` },
    });
    if (!resp.ok) return null;
    const data = await resp.json();
    const fullUrl = data['@microsoft.graph.downloadUrl'];
    if (fullUrl) item['@microsoft.graph.downloadUrl'] = fullUrl; // cache on item
    return fullUrl ?? null;
  } catch {
    return null;
  }
}


function escapeHtml(str) {
  return str.replace(/[&<>"']/g, (c) =>
    ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])
  );
}

// ---- Map (Leaflet) ------------------------------------------

function initMap() {
  if (leafletMap) return;
  leafletMap = L.map('map').setView(
    CONFIG.map.defaultCenter,
    CONFIG.map.defaultZoom
  );

  const topo = L.tileLayer('https://{s}.tile.opentopomap.org/{z}/{x}/{y}.png', {
    maxZoom: 17,
    attribution:
      'Map data: © OpenStreetMap contributors, SRTM | Map style: © OpenTopoMap (CC-BY-SA)',
  });
  const streets = L.tileLayer('https://{s}.tile.openstreetmap.org/{z}/{x}/{y}.png', {
    maxZoom: 19,
    attribution: '© <a href="https://openstreetmap.org">OpenStreetMap</a> contributors',
  });
  const satellite = L.tileLayer(
    'https://server.arcgisonline.com/ArcGIS/rest/services/World_Imagery/MapServer/tile/{z}/{y}/{x}',
    {
      maxZoom: 19,
      attribution: 'Tiles © Esri — Source: Esri, Maxar, Earthstar Geographics',
    }
  );

  topo.addTo(leafletMap);
  L.control
    .layers(
      {
        'Topographic (OpenTopoMap)': topo,
        'Streets (OSM)': streets,
        'Satellite (Esri)': satellite,
      },
      null,
      { collapsed: false }
    )
    .addTo(leafletMap);
}

function plotPhotosOnMap(items) {
  initMap();
  const geoItems = items.filter(
    (i) => i.location?.latitude != null && i.location?.longitude != null
  );
  const noGpsCount = items.length - geoItems.length;

  // Update the map legend showing how many photos lack GPS
  const legend = document.getElementById('map-legend');
  if (noGpsCount > 0) {
    legend.textContent =
      geoItems.length === 0
        ? `None of the ${items.length} photos have GPS data — switch to Gallery to browse them.`
        : `${geoItems.length} of ${items.length} photos have GPS location. ` +
          `${noGpsCount} without GPS are only visible in the Gallery.`;
    legend.hidden = false;
  } else {
    legend.hidden = true;
  }

  photoMarkers.clear();

  if (!geoItems.length) return;

  geoItems.forEach((item) => {
    const { latitude, longitude } = item.location;
    const thumbUrl = item.thumbnails?.[0]?.medium?.url ?? '';
    const icon = L.divIcon({
      className: 'map-thumb-icon',
      html: `<img src="${thumbUrl}" alt="" />`,
      iconSize: [56, 56],
      iconAnchor: [28, 28],
    });

    const marker = L.marker([latitude, longitude], { icon })
      .addTo(leafletMap)
      .on('click', () => openLightbox(item))
      .bindTooltip(item.name, { direction: 'top', offset: [0, -32] });

    photoMarkers.set(item, marker);
  });

  const bounds = L.latLngBounds(
    geoItems.map((i) => [i.location.latitude, i.location.longitude])
  );
  lastMapBounds = bounds;
  // If the map tab is hidden right now, the container has zero size and
  // fitBounds() would pick a wildly wrong zoom. Only fit immediately when
  // visible; otherwise the tab-switch handler re-applies it once shown.
  if (!document.getElementById('map-view').hidden) {
    leafletMap.fitBounds(bounds, { padding: [40, 40] });
  }
}

// ---- Main Load ----------------------------------------------

async function loadPhotos() {
  const shareUrl = requestShareUrl();
  if (!shareUrl) return;

  clearError();

  // Microsoft Graph's /shares endpoint requires an access token even for
  // "Anyone with the link" shares, so sign-in is mandatory. Prompt rather
  // than waste a network round-trip that we know will 401.
  if (!username) {
    showError(
      'This OneDrive share requires sign-in. ' +
        (CONFIG.clientId
          ? 'Click <strong>Sign in to Microsoft</strong> above.'
          : 'Add your Azure App <code>clientId</code> to <strong>config.js</strong> first.')
    );
    document.getElementById('signin-btn').hidden = !CONFIG.clientId;
    return;
  }

  showLoading(true);

  try {
    // Reuse the token from a just-completed redirect round-trip if we
    // have one; otherwise go through the normal silent/redirect flow.
    const token = pendingAccessToken ?? (await getTokenRedirect(tokenRequest));
    pendingAccessToken = null;

    if (!token) {
      // getTokenRedirect() triggered acquireTokenRedirect(), which
      // navigates away. Nothing more to do on this page load.
      return;
    }

    lastAccessToken = token;

    const rootResult = await fetchShareChildren(token, shareUrl);

    if (!rootResult.ok) {
      showError(
        `${rootResult.stage === 'redemption' ? 'Could not redeem the shared folder link' : 'Could not load the shared folder'} ` +
          `(HTTP ${rootResult.status}). ` +
          'Check that your folder share URL is correct and set to "Anyone with the link".'
      );
      return;
    }

    const [galleryConfig, descriptions, centralizedData] = await Promise.all([
      fetchGalleryConfig(rootResult.items, token),
      fetchDescriptions(rootResult.items, token),
      fetchCentralizedMetadata(rootResult.items, token),
    ]);
    document.getElementById('gallery-title').textContent = galleryConfig.title || 'Geo Photo Gallery';
    document.title = galleryConfig.title ? `Geo Photo Gallery: ${galleryConfig.title}` : 'Geo Photo Gallery';
    updateHeaderHeightVar();
    const photoResult = await fetchShareChildren(token, galleryConfig.photoAlbumShareUrl);

    if (!photoResult.ok) {
      showError(
        `${photoResult.stage === 'redemption' ? 'Could not redeem the configured album link' : 'Could not load photos from the configured album'} ` +
          `(HTTP ${photoResult.status}). ` +
          'Check the photoAlbum.shareURL in gallery.yaml.'
      );
      return;
    }

    photos = photoResult.items.filter(
      (i) => i.file && (
        i.file.mimeType?.startsWith('image/') ||
        i.file.mimeType === 'video/mp4' ||
        i.image ||
        isMp4Item(i)
      )
    );

    if (!photos.length) {
      showError('No photos or MP4 videos found in the configured photo album.');
      return;
    }

    const hiddenNames = new Set(
      Object.entries(centralizedData)
        .filter(([, entry]) => entry?.hidden === true)
        .map(([name]) => name.toLowerCase())
    );
    photos = photos.filter((photo) => !hiddenNames.has(photo.name.toLowerCase()));
    applyYamlFallbacks(photos, centralizedData);

    renderGallery(photos, descriptions.byDate, centralizedData);
    plotPhotosOnMap(photos);
    renderGalleryDescription(descriptions.global);
  } catch (err) {
    showError('Unexpected error: ' + err.message);
  } finally {
    showLoading(false);
  }
}

// ---- Event Wiring -------------------------------------------

// Keep --header-height in sync with the sticky header's real height so the
// full-window map view can size itself against it.
function updateHeaderHeightVar() {
  const header = document.getElementById('app-header');
  if (header) {
    document.documentElement.style.setProperty(
      '--header-height',
      header.offsetHeight + 'px'
    );
  }
}
window.addEventListener('resize', updateHeaderHeightVar);
updateHeaderHeightVar();

// Tabs
function switchView(view) {
  document.querySelectorAll('.tab').forEach((t) =>
    t.classList.toggle('active', t.dataset.view === view)
  );
  document.getElementById('gallery-view').hidden = view !== 'gallery';
  document.getElementById('map-view').hidden = view !== 'map';
  document.body.classList.toggle('map-mode', view === 'map');
  updateHeaderHeightVar();
  // Leaflet needs a size invalidation when its container becomes visible,
  // and bounds must be re-applied since the earlier fit may have happened
  // while the container was hidden (zero size = wrong zoom level).
  if (view === 'map' && leafletMap) {
    setTimeout(() => {
      leafletMap.invalidateSize();
      if (lastMapBounds) {
        leafletMap.fitBounds(lastMapBounds, { padding: [40, 40] });
      }
    }, 50);
  }
}

document.querySelectorAll('.tab').forEach((btn) => {
  btn.addEventListener('click', () => switchView(btn.dataset.view));
});

/** Switch to the Map tab, center on the given photo's marker, and open
 *  its tooltip so it's obvious which pin corresponds to the photo that
 *  was just being viewed in the lightbox. */
function showPhotoOnMap(item) {
  const marker = photoMarkers.get(item);
  if (!marker) return;
  document.getElementById('lightbox-video').pause();
  document.getElementById('lightbox').hidden = true;
  switchView('map');
  setTimeout(() => {
    leafletMap.setView(marker.getLatLng(), Math.max(leafletMap.getZoom(), 15));
    marker.openTooltip();
  }, 60);
}

// Lightbox close
document.getElementById('lightbox-close').addEventListener('click', () => {
  document.getElementById('lightbox-video').pause();
  document.getElementById('lightbox').hidden = true;
  currentLightboxItem = null;
});
document.getElementById('lightbox').addEventListener('click', (e) => {
  if (e.currentTarget === e.target) {
    document.getElementById('lightbox-video').pause();
    document.getElementById('lightbox').hidden = true;
    currentLightboxItem = null;
  }
});
document.getElementById('lightbox-prev').addEventListener('click', (e) => {
  e.stopPropagation();
  showPrevPhoto();
});
document.getElementById('lightbox-next').addEventListener('click', (e) => {
  e.stopPropagation();
  showNextPhoto();
});
document.addEventListener('keydown', (e) => {
  if (document.getElementById('lightbox').hidden) return;
  if (e.key === 'Escape') {
    document.getElementById('lightbox-video').pause();
    document.getElementById('lightbox').hidden = true;
    currentLightboxItem = null;
  }
  if (e.key === 'ArrowRight') showNextPhoto();
  if (e.key === 'ArrowLeft') showPrevPhoto();
});

// Auth buttons
setupShareUrlForm();
document.getElementById('signin-btn').addEventListener('click', signIn);
document.getElementById('signout-btn').addEventListener('click', signOut);

// ---- Boot ---------------------------------------------------
(async function init() {
  msalInstance = initMsal();
  updateAuthUI(null);
  if (msalInstance) {
    await msalInstance.initialize();
    await handleRedirectResponse(); // processes any pending redirect response
  }
  await loadPhotos();
})();
