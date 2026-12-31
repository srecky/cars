# Car Files – PWA for storing car/service-order files in SharePoint

Installable web app (Android Chrome, iOS Safari → *Add to Home Screen*). Capture photos or pick files, identify the car
(VIN / plate / service order) by barcode, QR code or OCR, queue offline, upload to a SharePoint document library, search by
VIN, plate, service order number or service-order date.

No build step: static files + vendored libraries (MSAL.js, zxing-wasm, Tesseract.js – all in `vendor/`, so scanning/OCR work offline).

## 0. Try it without Entra / SharePoint (demo mode)
`config.jsonc` ships with `"demo": { "enabled": true }`. The app then works fully in the browser: capture, scan/OCR, offline queue,
types, search - the "SharePoint" is simulated and files stay in that browser only (queue tab → *Delete demo storage*).
Run locally: `python3 -m http.server 8099` in this folder → http://localhost:8099 (camera works on localhost).
For a phone you need an HTTPS address (e.g. GitHub Pages). **Set `demo.enabled` to `false` for real use.**

## 1. What you must do once

### a) Entra ID app registration
1. Entra admin center → App registrations → *New registration*, single tenant (Hedin).
2. *Authentication* → add platform **Single-page application**, redirect URI = `https://<your-host>/<app-folder>/redirect.html`
   (exact match; for local test also `http://localhost:8099/redirect.html`).
3. *API permissions* → Microsoft Graph → **Delegated** → `Sites.ReadWrite.All` → grant admin consent.
   (The app acts *as the signed-in user*, so SharePoint site permissions decide who can read/upload.
   For least privilege use delegated `Sites.Selected` + a per-site grant instead, and change `azure.scopes`.)
4. Copy *Application (client) ID* and *Directory (tenant) ID* into `config.jsonc`.

### b) SharePoint
1. Create the site and give Hedin users access (Members = upload, Visitors = read/search).
2. Run `provisioning/Provision-Library.ps1` – creates and indexes the columns named in `config.jsonc`.
3. Put the site host/path/library into `config.jsonc` (`sharepoint.*`).

### c) Hosting
Any **HTTPS** static host (Azure Static Web Apps, IIS, nginx, …; SharePoint libraries do not serve web apps). HTTPS is required for camera and offline.
Serve `config.jsonc` as plain text. Locally: `python3 -m http.server 8099` in this folder.

## 2. Configuration – `config.jsonc`
Everything adjustable is in this one file (comments inside): tenant/app IDs, SharePoint site/library/root folder, column names,
folder and file-name templates, required fields, upload-date source, image resize, allowed files, regexes for VIN/plate/order,
barcode formats, offline retry, search limits, default language/title/colour. Changes are picked up on the next online start.

## 3. How it behaves
* **Automatic scan**: *Scan* next to the VIN / plate field (the combined *Scan car* button is commented out in `index.html`) opens the camera and reads barcodes/QR and, without any button, the text of the chosen field (plate or VIN) from the live picture. A value is filled when read consistently; if several readings are plausible a list is offered. `scan.autoText` in `config.jsonc` switches it off.
* **Fields** VIN, plate, service order no., service-order date – always editable. *Scan* opens the live camera
  (barcode/QR); if there is no code → *Photo → OCR* / *Picture → OCR* (camera or gallery). OCR candidates are offered for
  selection; a date found on the order picture pre-fills the date (check it).
* **File type**: every file has exactly one type (choice column `FileType`, managed in SharePoint: library settings → column *File type* → choices; the app reads them on each online start and caches them for offline; `config.jsonc` → `fileTypes.values` is only the initial/fallback list). Keep the choice **General** (`fileTypes.fallback`) in the column: a file whose type no longer exists in SharePoint is stored as General). Preselected from the file kind, changeable per file or for all files at once; searchable and shown in results.
* **Storage date** = system date (date only), written to the `UploadDate` column (`storage.uploadDateSource`: day of upload or day of capture).
* **Storage layout** (defaults): `CarFiles/<VIN>/<ServiceOrder>/<SODate>_<Plate>_<SO>_<capture time>_<nn>.<ext>` plus metadata columns
  on every file → findable via folders, file names, library views/filters and the app search.
* **Offline**: *Save* stores files in the device (IndexedDB queue). They upload automatically when online and signed in
  (on app start, when connectivity returns, when the app is brought to front, or *Upload now*). Search/browse need a connection.
  iOS/Android do not allow uploads while the app is closed – open the app to finish the upload.
* **Search**: VIN, plate, order number (VIN and plate: anywhere in the value; order number: prefix), date or date range. Results are grouped per
  service order; tapping a chip (SO / VIN / plate / date) shows everything belonging to it. Files open in SharePoint.

## 4. Known limitations
* Sign-in cannot happen offline. Sign in once online; the token is refreshed silently (browser refresh tokens last up to 24 h
  without activity) – if it expires the queue stays on the device and uploads after the next sign-in.
* VIN/plate search is full-text (contains), done in the app by reading library metadata page by page, so it is slower on a very large library unless narrowed by date / order number / full VIN. `search.fulltext` and `search.maxScanItems` control it. Order number matches the beginning.
* OCR quality depends on the picture; always check the value. Bundled OCR language: English (Latin script digits/letters).
* The regexes for plate and service-order number in `config.jsonc` are generic placeholders – tune them to real Hedin formats.
* Not tested against a live Hedin tenant (sandbox had none). Tested locally: OCR, QR decode, offline shell, queue, Graph request shapes (mocked).
