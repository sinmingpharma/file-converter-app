# Design

**Goal:** one app for iPhone and Android that converts Office, Google Sheets and Outlook files to PDF and back.

**Decided by the owner:** convert on the phone only. No server, so files never leave the phone. The accepted cost is looser layouts and fewer file types.

**Approaches considered**

1. Web app with a conversion server: best layouts, but files leave the phone and a server costs money.
2. App Store and Google Play app: easy to find, but needs paid accounts and store review.
3. On the phone only: chosen.

**How it works**

- To PDF: each format is turned into HTML, the phone's browser lays it out, and `dom2pdf.js` reads back the position of every word, line and picture and draws them as real PDF text. Bundled open fonts have the same widths as Calibri, Cambria, Arial, Times New Roman and Courier New.
- From PDF: `from-pdf.js` groups words into lines, paragraphs and tables. Ruled lines are used first, then column alignment.
- Emails are cleaned before layout, and online pictures are never fetched.
- Losses are shown to the person after each conversion.

**Left out of the first version:** text recognition for scans, PDF to email, charts, older Office formats, store listings.
