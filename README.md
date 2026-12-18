# LipatPDF

PDF tools that run entirely in the browser. There is no upload server: files are read, converted and saved on the visitor's own device.

## Use it on this computer

Double-click `start.bat` (needs [Node.js](https://nodejs.org)), then open http://localhost:5180. Opening `index.html` directly does not work, because browsers block app scripts on `file://` pages.

## Put it online

It is a plain static site with no build step. Upload this whole folder to any static host (Cloudflare Pages, Netlify, GitHub Pages, or normal web hosting). Use HTTPS, which offline use needs. `server.mjs` and `start.bat` are only for local use and can be left out.

## How privacy is enforced

The `Content-Security-Policy` in `index.html` tells the browser to block this page from connecting to any other site (`connect-src 'self'`) and from submitting forms. If you add analytics or ads you will have to loosen it, and the promise on the home page will need rewording.

## Change things

- Name and colours: search for `LipatPDF` in `index.html`, `manifest.webmanifest`, `server.mjs` and `js/`, and edit the variables at the top of `style.css`.
- Tools: each one is an entry in `js/tools.js`.
- After any change, raise the number in `const V` in `sw.js` so visitors get the new version.

| File | Does |
| --- | --- |
| `js/app.js` | Pages, file picking, options, results |
| `js/tools.js` | Tool list, merge, compress, protect, repair |
| `js/office.js` | Word and Excel to PDF |
| `js/extract.js` | PDF to Word, Excel, PowerPoint, text; OCR |
| `js/editor.js` | Edit, sign, redact |
| `vendor/` | Open source libraries, fonts and OCR data (licences in `vendor/LICENSES.txt`) |
