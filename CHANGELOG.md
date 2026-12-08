# Changelog

All notable changes to Live Website Viewer for PowerPoint.

## [1.4.1] - 2026-12-08

### Added
- **Controls hide by themselves during the Slide Show.** The toolbar, the environment badge and the "Site not showing?" hint disappear when the presentation starts (also in Reading View) and come back when you return to editing. The ⚙ button stays, faint, so the presenter can still open the controls. Controls you hid yourself stay hidden. The viewer asks PowerPoint once a second with `getActiveViewAsync`, which the `Restricted` permission allows; listening for the view-change event would need `ReadWriteDocument`. When the add-in starts, the controls and the welcome text stay out of sight until PowerPoint answers (3 seconds at most), so they never flash in front of the audience; while editing, the toolbar appears as soon as Office is ready.
- **`http://` sites get a clear message right away.** The add-in is served over `https://`, and browsers block `http://` pages inside it ("mixed content"). Before, the frame stayed empty and a generic error appeared after 12–15 seconds. Now the viewer explains it at once and offers **Open in browser** and **Try https://**. `localhost` and `127.0.0.1` still load normally.
- **Back** button on messages such as "Invalid URL" when a site is already loaded, so you return to it instead of being stuck behind the message.

### Fixed
- **Window** button with `http://` sites: Office's dialog window only opens `https://` pages. These sites now open in the browser through `Office.context.ui.openBrowserWindow` (PowerPoint for Windows, Mac and iPad), or a popup or link in PowerPoint on the web.
- When the Office dialog fails on Windows or Mac, the site opens in the browser instead of showing a link to click. If a window is already open (for example after a double click), nothing extra opens.
- Clicking links inside an embedded site no longer brings back the "Site not showing?" hint.

### Documentation
- New README with diagrams (light and dark themes), screenshots, a security section and troubleshooting.
- Full Spanish README (`README.es.md`) with Spanish diagrams.
- `CONTRIBUTING.md` and `SECURITY.md`.
- `tools/readme-assets/`: scripts that regenerate the README diagrams and screenshots.

### Upgrade notes
- Upload in this order: `url-tools.js`, `dialog.html`, `icon-32.png`, `icon-64.png`, `icon-80.png`, `icon-128.png`, then `viewer.html`, then `manifest.xml` and `powerpointwebviewer.html`. `viewer.html` cannot start without `url-tools.js`, and every user gets the new `viewer.html` at once.
- The hosted server goes from 1.3.0 to 1.4.1, so it also gets every 1.4.0 change below.

## [1.4.0] - 2026-11-05

### Security
- Links saved inside a presentation are now checked before loading. Before, a modified `.pptx` file could make the add-in run code (for example a `javascript:` link). Only `http://` and `https://` websites are opened now, whether typed, saved or opened in a window.
- The add-in now asks for the minimum Office permission (`Restricted` instead of `ReadWriteDocument`). It only needs to save its own URL setting.
- Embedded sites can no longer navigate away from the add-in (`allow-top-navigation` removed from the iframe sandbox).
- Messages are built without `innerHTML` when they contain a URL.

### Fixed
- **Window** button: Office's Dialog API only opens pages on the add-in's own domain, so external sites failed and the backup popup was usually blocked. It now opens the new `dialog.html` bridge page, which redirects to the site. If a window still can't open, a clickable link is shown instead.
- Sites that refuse to be embedded showed the browser's "refused to connect" page with no help. Browsers don't report this, so the viewer now briefly shows a **"Site not showing? Open in window"** shortcut after a page loads.
- YouTube start times like `t=1m30s` or `t=1h2m` now start at the right second (they used to start at 1 or 2 seconds).
- Unlisted Vimeo videos (`vimeo.com/123456/abcdef1234`) now play.
- `music.youtube.com` links are converted to the embeddable player.
- YouTube playlist parameters are validated, so extra player parameters can't be slipped in.
- The manifest now points to PNG icons (`icon-32.png`, `icon-64.png`); Office does not accept SVG icons.
- `SupportUrl` now points to the GitHub issues page.

### Added
- The add-in is inserted at a 16:9 size (800×450) instead of the small default.
- The version number is shown on the welcome screen.
- `url-tools.js`: URL check and YouTube/Vimeo conversion in one file, with unit tests (`node --test tests/url-tools.test.js`).
- GitHub Actions workflow: runs the tests, checks the XML files and checks that the version matches in `manifest.xml` and `viewer.html`.
- `LICENSE` file (MIT).
- Accessibility: `lang` attribute, labels for icon-only buttons, status announcements, reduced-motion support.

### Upgrade notes
- Upload **all** of these to the server: `viewer.html`, `url-tools.js`, `dialog.html`, `icon-32.png`, `icon-64.png`, `icon-80.png`, `icon-128.png`, `manifest.xml`.
- The add-in `Id` is unchanged, so existing presentations keep working.
- Users who installed the add-in from `manifest.xml` should load the new `manifest.xml` to get the new icons and permission level. `viewer.html` updates for everyone automatically.

## [1.3.0] - 2026-05-21
- Video pages fixed (iframe `allow` attribute and sandbox permissions).
- YouTube/Vimeo links auto-converted to their embeddable player.
- Reload and Fullscreen buttons.
- Window button shown on Desktop too.

## [1.2.0] - 2026-03-10
- Fixed blank display in PowerPoint Online.
- Office Dialog API fallback.
- Brand icon.
