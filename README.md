# File Converter

A phone app for iPhone and Android that converts files on the phone itself. Nothing is uploaded.

| From | To |
|---|---|
| Word (.docx), Excel and Google Sheets (.xlsx), PowerPoint (.pptx), Outlook and other email (.msg, .eml) | PDF |
| Photos, taken in the app or chosen from the photo gallery | PDF, one page each |
| PDF | Word, Excel, PowerPoint |

## Use it on a phone

The app is the `app` folder: plain web files with no build step. Put that folder on any https web host and open its address on the phone.

- **iPhone:** open the address in Safari, tap Share, then Add to Home Screen.
- **Android:** open the address in Chrome, tap the menu, then Install app or Add to Home screen.

After the first visit has finished loading, it also works with no internet.

## Back up by email

After converting, **Back up by email** opens the phone's share sheet with the file attached. The backup address is typed once, kept only on that phone, and copied so it can be pasted into the To box. Nothing is sent until the person sends it.

## Known limits

- PDF to Word, Excel or PowerPoint is rebuilt from positions on the page, so complex layouts need tidying. Formulas are not recovered. Curved shapes may come back as rectangles.
- Scanned pages are kept as pictures. There is no text recognition.
- Charts, diagrams and rotated shapes are left out or simplified in PowerPoint, Word and Excel to PDF, and the app says so for charts.
- Letters outside Latin, Greek and Cyrillic (such as Chinese) are drawn as pictures in new PDFs, so they cannot be searched.
- Older .doc, .xls and .ppt files, and files locked with a password, are not supported.

## Work on it

```
npm install
python3 -m venv .venv && .venv/bin/pip install python-docx openpyxl python-pptx pillow pymupdf fonttools
.venv/bin/python test/fixtures.py
soffice --headless --convert-to pdf --outdir test/in/lo test/in/report.docx test/in/sales.xlsx test/in/deck.pptx
.venv/bin/python test/edge.py
npm test
```

Tests drive Google Chrome at iPhone size. They do not cover Safari.

`app/js/app.js` is the screen, `to-pdf.js` and `dom2pdf.js` make PDFs, and `from-pdf.js` rebuilds Office files. When any file in `app` changes, raise the version at the top of `app/sw.js` so that phones fetch the update. See [docs/design.md](docs/design.md).
