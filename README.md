# ✚ MedCommand EMS Protocol Application

A browser-based EMS protocol reference app for laptops, tablets, and mobile devices.  
Supports offline use, full-text search, clinical calculators, skill-level sections,  
bookmarks, day/night mode, and admin-controlled content management.

---

## Quick Start

### Requirements
- [Node.js](https://nodejs.org) v18 or higher
- Any modern web browser

### Installation

```bash
# 1. Unzip the package into a folder on your server
unzip medcommand.zip
cd medcommand

# 2. Install dependencies (one time only)
npm install

# 3. Start the server
npm start
```

The server starts on **port 3000** by default.  
Open `http://localhost:3000` (or `http://your-server-ip:3000`) in a browser.

---

## Configuration

### Change the port
```bash
PORT=8080 npm start
```

Or set the `PORT` environment variable permanently in your OS or process manager.

### Run on a custom domain with HTTPS
Place MedCommand behind a reverse proxy (Nginx or Apache) with an SSL certificate.  
See the manual for deployment details.

---

## Files

| File | Purpose |
|------|---------|
| `server.js` | Node.js/Express server + REST API |
| `index.html` | The MedCommand web application |
| `admin.html` | Admin protocol editor (`/admin`) |
| `import-docx.js` | Word → protocol converter used by Admin → Import |
| `data.json` | All protocol data (auto-created on first run) |
| `package.json` | Node.js dependencies |
| `MedCommand_Manual.docx` / `.pdf` | Design, deployment & user manual (Version 2.1) |
| `icons/` | Home Screen icons and web-app manifest |

> **Backup `data.json` regularly** — it contains all your protocols, sets, tags, and settings.

---

## Importing Protocols from Word

Admin → **⬆ Import** accepts a whole protocol book (`.docx`, up to 100 MB) or individual `.docx` / `.md` files. Nothing is saved until you review it.

The converter expects this layout:

- **Heading 2** starts each protocol (`M406: Hyperglycemia and Hypoglycemia`). **Heading 1** section titles (`IV. Medical`) suggest the tag.
- Each protocol is a table. Its header rows give the title and **Last Modified** date (used as *Revised*); each body row's left cell (`ALL`, `EMT`, `MEDIC`, `OH`, `KY - ALL`, …) becomes a `::: level` section.
- Word's outline numbering (I, A, 1, a, i) is kept as the labels Word shows.
- Links to other protocols' bookmarks become in-app protocol links. Footnotes go at the end of the protocol that cites them.
- Embedded PNG/JPEG images are compressed to fit. EMF/TIFF images and flowcharts drawn with Word shapes can't be converted; the review screen flags them so you can add them with **+ Image** afterward.

In the review screen, pick the set to import into (or create a new one, e.g. for next year's edition). Each protocol is matched to an existing one by number *and* title, so renumbered protocols (e.g. CHF moving from M404 to C310) replace the right protocol, and a reused number doesn't overwrite a different one. Replacing keeps the existing protocol's ID, so bookmarks and links still work. A backup of `data.json` is written to `backups/` when files are converted, so an import can be undone with Restore.

---

## Admin Password

There is no default password. Set `ADMIN_PASSWORD` before the first run, or copy the random password printed in the server log on first start.

---

## Running as a System Service (Linux)

Create `/etc/systemd/system/medcommand.service`:

```ini
[Unit]
Description=MedCommand EMS Protocol Server
After=network.target

[Service]
Type=simple
User=www-data
WorkingDirectory=/opt/medcommand
ExecStart=/usr/bin/node server.js
Restart=on-failure
Environment=PORT=3000

[Install]
WantedBy=multi-user.target
```

Then:
```bash
sudo systemctl daemon-reload
sudo systemctl enable medcommand
sudo systemctl start medcommand
```

---

## API Reference

All write endpoints require `Authorization: Bearer <token>` from `POST /api/auth`.

| Method | Route | Auth | Description |
|--------|-------|------|-------------|
| GET | `/api/state` | No | Full app state |
| POST | `/api/auth` | No | Login → returns token |
| GET | `/api/protocols` | No | List protocols |
| POST | `/api/protocols` | Yes | Create protocol |
| PUT | `/api/protocols/:id` | Yes | Update protocol |
| DELETE | `/api/protocols/:id` | Yes | Delete protocol |
| GET | `/api/sets` | No | Protocol sets |
| POST | `/api/sets` | Yes | Create set |
| DELETE | `/api/sets/:id` | Yes | Delete set |
| GET | `/api/tags` | No | Category tags |
| POST | `/api/tags` | Yes | Create tag |
| DELETE | `/api/tags/:id` | Yes | Delete tag |
| GET | `/api/levels` | No | Skill levels |
| POST | `/api/levels` | Yes | Create level |
| DELETE | `/api/levels/:id` | Yes | Delete level |
| PUT | `/api/settings` | Yes | Change password |
| POST | `/api/refresh` | No | Return the current time (writes nothing) |

---

## Standalone Mode

If the server is not running, the app can still be opened directly as a local HTML file  
(`index.html`). In standalone mode, all data is stored in the browser's `localStorage`  
and changes are **not** shared across devices.

The status badge in the top-right corner shows:
- 🟢 **Server** — connected, changes sync to all devices
- 🟡 **Local** — standalone mode, changes are local only

---

## License

GNU AGPL-3.0. See `LICENSE`.

## Disclaimer

This software ships without protocols and is not medical advice. Verify calculators and any content against your medical director's approved protocols before clinical use.
