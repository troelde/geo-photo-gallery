# Geo Photo Gallery

A static, client-side-only web app that displays photos and MP4 videos from a shared OneDrive album as a date-grouped gallery and an interactive GPS map (media thumbnails plotted on OpenStreetMap / OpenTopoMap / satellite imagery). A separate shared OneDrive folder holds the gallery configuration and metadata.

**Use the app:** https://troelde.github.io/geo-photo-gallery/

---

## Quick Start

### 1 — Share a OneDrive album and metadata folder

1. In OneDrive, create a **view-only** share link for the photo album containing your photos and videos, accessible to your intended viewers. Copy its album share URL (looks like `https://1drv.ms/a/...`).
2. Create two separate links to the **same** metadata folder:
   - **Public gallery link:** set it to **"Anyone with the link can view"**, not edit. This is the folder link you can share with viewers.
   - **Private admin link:** use a link restricted to your account, or a **people with existing access** link if available. Keep it private and sign in to the Admin App as the folder owner, who already has read/write access. Confirm that this link works with the Admin App.
3. In the root of that folder, create `gallery.yaml` containing the **view-only** album share URL, or let the Admin App prompt you for the link and create or update the file:

   ```yaml
   photoAlbum:
     shareURL: https://1drv.ms/a/...YOUR_ALBUM_LINK
   ```

Use the public folder link in the gallery and the separate private folder link in the Admin App. Both identify the same metadata folder; the album URL in `gallery.yaml` identifies its photos and videos. The signed-in account must be able to access both the folder and album.

> **Important:** Check that the two folder links are distinct; do not change the public link to allow editing. If OneDrive does not offer a separate suitably restricted link, do not use an "Anyone can edit" link as a substitute. Never publish an edit-capable link or place one in `gallery.yaml`. OneDrive permissions are additive: another edit link, direct access, or group access can still grant editing even if the public link is view-only. Review the folder and album's existing permissions and links, and verify with a separate non-owner account that viewers can read but cannot edit. The private link itself does not remove any existing access.

```mermaid
flowchart LR
    App[Gallery app] -->|public view-only link| Folder[Shared metadata folder]
    Admin[Admin app] -->|private link, owner read/write| Folder
    Folder --> Config[gallery.yaml]
    Folder --> Metadata[Photo metadata and descriptions]
    Config -->|view-only album link| Album[Shared OneDrive album]
    Album --> Media[Photos and videos]
```

### 2 — Open the hosted app

Open **https://troelde.github.io/geo-photo-gallery/**, enter the **public view-only** metadata folder link, and click **Sign in to Microsoft**. You can use this hosted app for your gallery without deploying your own copy.

Microsoft Graph requires a signed-in user to read a share, even an "Anyone with the link" share.

### Optional — Run your own copy

To run the app locally or deploy your own copy, register an Azure app and configure it as follows.

#### Register a free Azure App (~5 minutes)

1. Go to <https://portal.azure.com> → **App registrations** → **New registration**
2. Name: `geo-photo-gallery` (or anything)
3. Supported account types: **"Personal Microsoft accounts only"**
4. Redirect URI: **Single-page application (SPA)** → `http://localhost:8080/`
   - Add your production URL too if you deploy (e.g. `https://<you>.github.io/geo-photo-gallery/`)
5. Click **Register** → copy the **Application (client) ID**

#### Fill in `config.js`

```js
const CONFIG = {
  clientId: 'xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx',
  map: {
    defaultCenter: [20, 0],
    defaultZoom: 2,
  },
};
```

#### Run locally

You need a local HTTP server (required for MSAL's redirect-based sign-in — `file://` won't work).

```bash
# Python
python3 -m http.server 8080

# Node.js (npx, no install)
npx serve . -p 8080

# VS Code: install the "Live Server" extension and click "Go Live"
```

Then open **http://localhost:8080**, enter the **public view-only** metadata folder link when prompted, and click **Sign in to Microsoft**.

---

## Authentication

Sign-in uses [MSAL.js](https://github.com/AzureAD/microsoft-authentication-library-for-js) with the **redirect flow** (full-page navigation), not a popup — this avoids a class of bugs where popup windows can hang open indefinitely after a successful sign-in due to browser timer throttling.

1. Click **Sign in to Microsoft** → you're redirected to a Microsoft login page
2. Authenticate with the Microsoft account that owns (or has access to) the OneDrive share
3. You're redirected back and your photos load automatically
4. The session is cached in `sessionStorage`, so you won't need to sign in again until you close the tab

---

## Features

| Feature | Details |
|---------|---------|
| Date-grouped gallery | Photos grouped by day taken, sorted chronologically (oldest first); undated photos last |
| Lightbox | Click any photo for a full-resolution view, fetched on demand from Microsoft Graph, with prev/next navigation |
| Jump to map | Photos with GPS data show a "📍 View on map" button in the lightbox that switches to the Map tab centered on that photo's pin |
| Photo and video descriptions | Descriptions support Markdown in the lightbox and gallery hover tooltips; tooltip links are shown as text, and items without descriptions have no tooltip |
| Gallery & per-day descriptions | Optional Markdown files in the shared folder are rendered above the gallery and/or under each date heading (see below) |
| Map view | GPS-tagged photos plotted as thumbnail pins, with a layer switcher for Topographic (OpenTopoMap), Streets (OSM), and Satellite (Esri) |
| No-GPS handling | A legend shows how many photos lack GPS data; those are still browsable in the Gallery |
| YAML metadata overrides | An entry in the centralized `photos.yaml` file can hide an item or supply GPS coordinates, a description, and/or a taken date, even replacing existing OneDrive/EXIF values (see below) |
| Sticky header/tabs | The title bar and Gallery/Map tabs stay pinned while scrolling |
| Pagination | Automatically fetches all pages from Graph (>200 photos) |
| No build tools | Plain HTML/CSS/JS, zero dependencies to install |

---

## Gallery & Per-Day Descriptions

You can add optional Markdown files directly to your shared OneDrive folder to add narrative text to the gallery:

| File | Where it's rendered |
|------|----------------------|
| `description.md` | Above the whole gallery, as an introduction/overview |
| `YYYYMMDD-description.md` | Under that day's date heading in the gallery (e.g. `20250712-description.md` for July 12, 2025) |

Both support standard Markdown (headings, bold/italic, links, lists, etc.), rendered client-side with [marked.js](https://marked.js.org/). Links always open in a new tab so readers don't navigate away from the gallery. Files are optional — omit either or both if you don't need them.

You can hand-edit `description.md` and `YYYYMMDD-description.md` directly in OneDrive, or edit (and create missing per-day files) from the **Admin App**'s "Gallery Description" and "Day Descriptions" tabs (see below).

### OneDrive photo album

The folder share URL entered in the app (or supplied as `?shareUrl=`) points to the OneDrive folder containing the metadata files. Use the public view-only link for the gallery and the separate private link for Admin. The folder's required `gallery.yaml` file points to the album:

```yaml
photoAlbum:
  shareURL: https://1drv.ms/a/...
```

The app loads photos and MP4 videos from the album and reads `photos.yaml` and the description files from the shared folder. The album must be shared with a link the signed-in account can access. A missing `gallery.yaml` or album URL is reported as an error.

MP4 videos (`.mp4`, or items reported by OneDrive as `video/mp4`) are included alongside photos in the gallery and admin app. The gallery displays a play badge on video thumbnails and opens native browser video playback in the lightbox. Items are grouped chronologically using `photos.yaml` date overrides first, then a video filename timestamp (`YYYYMMDD_HHMMSS` or `YYYYMMDD-HHMMSS`), then the OneDrive taken date, filename timestamp, and creation date. Playback depends on the browser supporting the video's codecs; some MP4s, especially HEVC/H.265 videos, are not supported by every browser.

---

## Media metadata via photos.yaml

You can hide a photo or video or override its GPS location, description, and date via a single centralized YAML file, `photos.yaml`, inside the shared OneDrive folder — one entry per filename for the whole gallery:

```yaml
IMG_1234.jpg:
  position:
    lat: 78.22334
    long: 15.6482
  description: Arrival day in Longyearbyen
  date: 2025-06-15T14:30
IMG_5678.jpg:
  description: Just a caption, no GPS/date override needed
  hidden: true
```

Set `hidden: true` to omit a photo or video from the gallery, map, and PDF export. This does not restrict access to the original OneDrive file or album.

`date` accepts `YYYY-MM-DD` (midnight is assumed) or `YYYY-MM-DDTHH:MM` (date + time of day). All fields are optional and independent — include only what you need per photo. Any field present in a photo's entry **overrides** its real EXIF GPS location, OneDrive description, or EXIF taken date, even if OneDrive/EXIF already has a value — this lets you both fill gaps (e.g. scanned photos, screenshots, or camera gear that doesn't record GPS/dates) and correct wrong or undesired metadata. Fields you omit from an entry are left untouched (the photo's real EXIF/OneDrive value is used as-is). A blank/whitespace-only `description` is treated the same as omitting it — it falls back to the real EXIF/OneDrive description rather than hiding it, since an intentionally blank caption is rarely useful and this avoids surprising missing captions from stray empty entries.

Photo and video descriptions support Markdown in the lightbox and gallery hover tooltips, whether supplied by OneDrive or `photos.yaml`. Raw HTML is displayed as text. In the lightbox, links and images use HTTP(S), and links can also use `mailto:`. Tooltips show link labels and image alt text without clickable links or images. PDF captions include clickable Markdown links and continue on additional pages if necessary.

You can hand-edit `photos.yaml` directly in OneDrive, or use the **Admin App** below for a form-based UI. The file is created automatically on first save from the Admin App if it does not exist.

---

## Admin App

`admin.html` is a standalone page (not linked from the public gallery) for creating, editing, and deleting per-photo metadata overrides (GPS position, description, taken date) without touching OneDrive directly. It reads/writes the centralized `photos.yaml` file described above.

- Open it by navigating to it directly, e.g. `https://troelde.github.io/geo-photo-gallery/admin.html` (or `admin.html` locally). Enter the **private admin link** for the metadata folder when prompted, or supply it using `?shareUrl=`. Do not share this link publicly.
- Sign in with the **OneDrive account that owns** the shared folder — writing files only works if that account actually has edit rights on the drive.
- If `gallery.yaml` or its album URL is missing, enter the view-only album link when prompted. The Admin App saves it to `gallery.yaml` in the metadata folder.
- The app has four tabs: **📷 Photos**, **📝 Gallery Description**, **🗓️ Day Descriptions**, and **📄 Export**.
- **Gallery Description tab**: edit the overall gallery intro (`description.md`) in a Markdown textarea with a live-updating rendered preview alongside it, and save it back to OneDrive with **Save description**.
- **Day Descriptions tab**: lists every calendar day that has at least one photo (grouped the same way as the Photos tab, using `photos.yaml` date overrides where set), with a dot badge marking days that already have a `YYYYMMDD-description.md` file. Selecting a day opens the same split Markdown/preview editor — if that day's file doesn't exist yet, the editor starts empty and **Save description** *creates* `YYYYMMDD-description.md` for that date; if it already exists, Save just updates it.
- **Photos tab**: pick a photo from the filterable list on the left, grouped by date taken (using its `photos.yaml` date override if set, else its real EXIF/OneDrive taken date, same as the public gallery) — a small dot badge marks photos that already have overrides. The right panel shows the photo's real OneDrive/EXIF metadata (description, GPS, taken date) as read-only reference, plus an editable form for the Latitude/Longitude, Description, and Date/Time overrides.
- **Position picker map**: instead of typing decimal coordinates, click anywhere on the small map under the Position fields to drop/move a pin (the Latitude/Longitude fields update automatically), or drag the pin to fine-tune it. Right-click the map or the pin (long-press on touch) to clear the position. The map centers on the photo's existing override position if set, otherwise on its real EXIF GPS location for reference, if it has one.
- **Save** writes the form's fields to that photo's entry in `photos.yaml`. Leave a field blank to omit it.
- **Remove overrides** removes the photo's metadata overrides without changing its visibility or touching the OneDrive file.
- **Hide from gallery** sets `hidden: true` in `photos.yaml` without deleting the original. Hidden items remain marked in Admin; select **Show in gallery** to restore them.
- **Export tab**: click **Generate & download PDF** to build a single PDF of the whole gallery entirely in your browser (no server involved) — a title page (generation date + the gallery description), one section per day (with that day's description, if any), and its photos laid out **4 per page** in a 2×2 grid. Every day page has the date as its header; each photo includes its image (medium/large OneDrive thumbnail), effective caption, and a "View on map" link (if it has a GPS position), but no individual timestamp. Captions wrap below their photo, with longer captions continuing on pages labeled by item number after the photo grid if needed. A status line shows progress ("Rendering photo N of M…") while it builds; if an individual photo's thumbnail can't be fetched, that photo's cell still renders its caption/metadata and an "(image unavailable)" note instead of failing the whole export.
- **Generate & download HTML** creates one self-contained HTML file with embedded photo and video thumbnails, gallery and day descriptions, and captions. Videos are thumbnails only. Markdown images are embedded, while links open in a new tab and may require internet access. Hidden items are excluded. Export stops with an error if an image cannot be embedded; supported embedded image formats are JPEG, PNG, GIF, WebP, AVIF, and BMP.
- Some "smart" punctuation from rich-text editors — most notably a non-breaking hyphen (e.g. in "Wi‑Fi" or a place name like "Ny‑Ålesund") — isn't supported by the PDF's built-in font and would otherwise render as garbled/overlapping text; these are automatically normalized to a plain ASCII hyphen in the PDF export.
- Descriptions/captions containing literal HTML entities (e.g. `&quot;`, `&amp;`, `&#39;`) — which can happen if the text was authored or synced through a tool that HTML-escaped it — are automatically decoded (e.g. `&quot;bare&quot;` becomes `"bare"`) before being rendered in the PDF export.
- The gallery description and each day's description are rendered **richly** in the PDF, not just as plain text: headings, **bold**/*italic*, and bullet lists are preserved, Markdown links (e.g. `[View on map](https://...)`) become real clickable links in the PDF, and any Markdown image (e.g. `![Map](https://...)`) is fetched and embedded directly into the page. An image link can be an external URL or a OneDrive/SharePoint "Anyone with the link" share link (e.g. one you get from OneDrive's own **Share** button, like `![Kart](https://1drv.ms/i/...)`) — those are automatically resolved to their real downloadable image via the Graph API using your signed-in session before being embedded. If an image in a description can't be fetched/decoded (or you're not signed in when a OneDrive share link needs resolving), the export still completes — it just prints an "[image unavailable: ...]" note in its place instead of failing.

> ⚠️ The admin app requests the `Files.ReadWrite` Graph scope (read-only `Files.Read` is not enough to write files), so the **first sign-in triggers a fresh Microsoft consent prompt**, even if you've already signed into the main gallery. If you run your own copy, you'll also need to add `admin.html`'s URL (e.g. `http://localhost:8080/admin.html` and your deployed `.../admin.html`) as an additional **Redirect URI** in your Azure App Registration, the same way you did for `index.html`.

---

## Deploying

Any static hosting works: **GitHub Pages**, **Netlify**, **Vercel**, **Azure Static Web Apps**, etc. This repo is deployed via GitHub Pages, serving directly from the `main` branch root — no build step needed.

After deploying, add your production URL as an additional **Redirect URI** in your Azure App Registration (Authentication blade → SPA platform), exactly matching the deployed URL (including trailing slash), alongside `http://localhost:8080/`.

> ⚠️ A folder share URL entered into the app appears in the browser's address bar and history. Anyone with access to that URL may be able to access the share. The Azure client ID in `config.js` is not a secret for public client SPA apps.

---

## Opening a Gallery with a Link

You can provide the **public view-only** metadata folder link with a `?shareUrl=` query parameter, e.g.:

```
https://troelde.github.io/geo-photo-gallery/?shareUrl=https://1drv.ms/f/...OTHER_LINK
```

The parameter should point to the folder containing that gallery's metadata; its `gallery.yaml` selects the photo album. Encode the value when it contains characters such as `&`. If the parameter is absent, the app asks for the folder URL. Use the separate private link only in the Admin App and keep the resulting URL private.

---

## File Structure

```
geo-photo-gallery/
├── index.html    — Gallery app shell + HTML structure
├── app.js        — MSAL auth, OneDrive Graph API, gallery + map logic
├── share-url.js  — Shared folder URL input and validation
├── admin.html    — Standalone admin app shell (edit photos.yaml overrides)
├── admin.js      — Admin app: MSAL auth (write scope), list/edit/save/delete
├── admin.css     — Admin app layout styles (loaded alongside style.css)
├── style.css     — Dark-theme responsive styles
├── config.js     — Azure client ID and map defaults (edit this)
└── README.md     — This file
```

---

## Known Gotchas

- **Browser caching**: GitHub Pages serves static assets with `Cache-Control: max-age=600`. After pushing an update, do a hard refresh (Ctrl+Shift+R) or use a private/incognito window if you don't see changes immediately.
- **Redirect URI mismatch**: `redirectUri` is computed as `window.location.origin + window.location.pathname` at runtime — it must exactly match an entry in your Azure App Registration's Redirect URIs list, or sign-in will fail.
