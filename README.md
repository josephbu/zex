# ZEX — Zip Export EXpress

Convert a ZIP of Canva slide exports (numbered high-quality PNGs) into downloadable **PDF** and/or **PowerPoint (PPTX)** — in the browser, from a single PHP file on shared hosting.

No Node.js. Composer is optional for higher-quality PDFs; the app runs with PHP’s built-in **zip** and **gd** extensions alone, and PPTX output is always built with the built-in Open XML packager.

## What it does

Canva can export a deck as individual PNGs in a ZIP, numbered in order (`1.PNG`, `2.PNG`, …). ZEX extracts those images, sorts them naturally, and builds the outputs you choose. Files are named after your uploaded ZIP; a progress bar shows upload status. Session data under `tmp/` is removed automatically after a short TTL.

## Features

- **Single PHP entrypoint** — deploy `index.php` and a writable `tmp/` directory
- **Selectable outputs** — check **PDF** and/or **PowerPoint (.pptx)**; at least one required per run
- **Web PDF** — optional “smaller file” PDF: slides re-encoded as JPEG using configurable quality (`PDF_WEB_JPEG_QUALITY`, default 90). Full-quality PDFs keep PNG (TCPDF path) or higher JPEG quality on the native GD path
- **ZIP upload** — drag-and-drop or file picker; client-side validation and server-side `MAX_MB` cap (default **300 MB**). Only PNG entries are extracted; entry-count, decompressed-size and image-dimension limits guard against ZIP/image bombs, and real `.pptx` uploads are rejected with an explanation
- **Natural sort** — `10.PNG` sorts after `9.PNG`, not after `1.PNG`
- **macOS noise skipped** — `._*` and `__MACOSX` entries ignored
- **Recursive PNG discovery** — PNGs anywhere inside the ZIP are collected
- **Three UI themes** — `light-breezy`, `business-clean`, `dark-moody` via one config constant
- **Footer branding** — `COPYRIGHT_HOLDER` for the rights line; “Powered by ZEX” links to this repo
- **Automatic cleanup** — session folders under `tmp/` whose newest file is older than **1 hour** are deleted on each HTTP request; downloading refreshes a session
- **No database, no accounts**

## PDF generation (automatic backend choice)

Order of preference:

1. **TCPDF** (if `vendor/autoload.php` exists and TCPDF is installed) — lossless PNG pages by default; web mode embeds JPEG from PNGs at `PDF_WEB_JPEG_QUALITY`
2. **Imagick** (if there is no Composer autoload but the `imagick` extension is loaded) — multipage PDF; web mode uses JPEG compression settings
3. **Native GD** — builds a minimal PDF with JPEG image streams (quality `PDF_JPEG_QUALITY_HIGH` or `PDF_WEB_JPEG_QUALITY`); also used when an autoloader exists but TCPDF is not installed

All paths produce the same physical page size (254 mm wide).

## PPTX generation

Always the built-in **manual Open XML** packager. PhpPresentation output failed in ProPresenter 21 (“SDK error”), so that library is intentionally not used even if it is installed.

## Requirements

- PHP 8.0+
- Extensions: **zip**, **gd** — typical on shared hosts
- Writable **`tmp/`** (`UPLOAD_DIR` in `index.php`; created automatically if missing)

Optional:

- **imagick** — alternative PDF engine when Composer is not used
- **Composer package** — `tecnickcom/tcpdf` for the preferred PDF path

Check extensions:

```bash
php -m | grep -E "zip|gd"
```

## Installation

```bash
git clone https://github.com/josephbu/zex.git
cd zex
mkdir tmp && chmod 700 tmp   # owned by the user PHP runs as; ZEX can also create it (0700)
```

Upload `index.php` and the `tmp/` folder (or let the host create it with correct permissions). Visit the site URL in a browser.

> **Protecting `tmp/`:** ZEX writes a deny-all `.htaccess` into `tmp/` on Apache, and downloads are served only through `?action=download`. On nginx, deny direct access yourself, e.g. `location ^~ /tmp/ { deny all; }` — never let uploaded files be executed or served directly.

**Optional — Composer** (recommended if you want TCPDF):

```bash
composer require tecnickcom/tcpdf
```

No config change is required for ZEX to detect `vendor/autoload.php`.

## Configuration

All tunables are at the top of `index.php`:

```php
define('UPLOAD_DIR',           __DIR__ . '/tmp/');
define('OUTPUT_DIR',           __DIR__ . '/tmp/');
define('MAX_MB',               300);
define('MAX_ZIP_UNCOMPRESSED_MB', 600);  // total decompressed size of all entries
define('MAX_ZIP_ENTRIES',       1000);   // files + directories in the ZIP
define('MAX_PNG_COUNT',         500);    // PNG slides accepted from one ZIP
define('MAX_IMAGE_DIMENSION_PX', 12000); // per-side pixel limit for a single PNG
define('MAX_IMAGE_PIXELS',      50000000); // width x height limit for a single PNG
define('PDF_WEB_JPEG_QUALITY', 90);   // 1–100, web-optimized PDF only
define('PDF_JPEG_QUALITY_HIGH',  95);   // native GD path, non–web PDF
define('SLIDE_W_PX',  1920);
define('SLIDE_H_PX',  1080);
define('PPTX_W_EMU',  9144000);  // 16:9 widescreen (10″ × 5.625″)
define('PPTX_H_EMU',  5143500);
define('UI_THEME',    'light-breezy'); // or business-clean | dark-moody
define('COPYRIGHT_HOLDER', 'JB');       // footer “All rights reserved” name
```

**Session TTL:** `cleanup_old_sessions()` defaults to **3600** seconds (1 hour, by newest file in the session). To change it, edit the default argument in that function in `index.php`.

### Themes

| Value | Description |
| --- | --- |
| `light-breezy` | Soft blue-white gradient, sky blue accent, Playfair Display heading |
| `business-clean` | Off-white, near-black accent, Fraunces heading |
| `dark-moody` | Dark surface, purple/violet accent, Instrument Serif heading |

### Slide size (PPTX)

Defaults match a 1920×1080-style 16:9 canvas. Adjust `PPTX_W_EMU` / `PPTX_H_EMU` if your exports use another aspect ratio (1 EMU = 1/914400 inch).

Example for a square slide:

```php
define('PPTX_W_EMU', 6858000);
define('PPTX_H_EMU', 6858000);
```

## Upload size limits

`MAX_MB` caps the compressed upload; decompressed size, entry count and image dimensions are capped separately (see Configuration). But **`upload_max_filesize`** and **`post_max_size`** must be at least as large on the server. Example for a 300 MB upload:

```apache
php_value upload_max_filesize 310M
php_value post_max_size       310M
php_value memory_limit        512M
```

Large decks load each PNG into memory when building outputs; leave headroom in `memory_limit`.

## Directory layout

```
zex/
├── index.php
├── LICENSE
├── README.md
├── tmp/              # session extraction + outputs (gitignored / not in repo by default)
└── vendor/           # optional, from Composer
```

## How it works (short)

1. Browser POSTs the ZIP with selected `out_pdf` / `out_pptx` and optional `pdf_web`.
2. PHP checks ZIP metadata limits, rejects real `.pptx` uploads, then extracts **only PNG entries** (sanitised names) to `tmp/<sessionId>/`, validates image headers, natural-sorts, and skips junk files.
3. PDF and/or PPTX are written into that folder; JSON returns download paths and display names.
4. `?action=download` streams a generated file with safe path validation.
5. Each request runs cleanup: remove session directories older than the configured age.

## Screenshots

**light-breezy**

![ZEX theme: light-breezy](screenshot-light.png)

**business-clean**

![ZEX theme: business-clean](screenshot-business.png)

**dark-moody**

![ZEX theme: dark-moody](screenshot-dark.png)

## License

ZEX is licensed under the **[GNU Affero General Public License v3.0](https://www.gnu.org/licenses/agpl-3.0.html)**. See the [`LICENSE`](LICENSE) file in this repository for the full text.

The AGPL is a strong copyleft license. In particular, if you run a **modified** version of ZEX as a **network service** that users interact with, you are generally required to offer those users access to the **corresponding source code** of the version they are using. Read the license and, if needed, consult your own counsel; this README is not legal advice.
