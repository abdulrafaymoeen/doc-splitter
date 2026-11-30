# <sub>Console</sub> Document Splitter

**Project date** · September 2025

**Working prototype** by AbdulRafay Moeen.

Split a DOCX or TXT document into separate text files using its table of contents or section headings. Your document is processed in your browser and stays on your device.

![Document Splitter upload and sections workspace](docs/screenshot.png)

## Run locally

With Node.js 22 or newer installed, run:

```sh
npm ci
npm start
```

Open [Document Splitter](http://127.0.0.1:3000/).

## Split a document

1. Choose or drop a DOCX or TXT file, such as a report with named sections.
2. Review the detected table-of-contents entries or headings. Choose the sections to start new files, or enter a heading exactly as it appears in the document.
3. Split the document. Each file starts at a selected heading in the document body and continues to the next selected heading.
4. Download the individual TXT files or a ZIP with all sections and a summary.

Exports contain plain text, so Word formatting and page layout are lost. Text before the first selected heading is outside the exported sections. The estimated-page option groups words into roughly equal chunks. Convert a PDF or legacy DOC file to DOCX or TXT before opening it here.

## License

The [Console Personal Use License](LICENSE) allows free personal use and testing. Commercial use requires prior written permission from AbdulRafay Moeen. Dependencies retain their own license terms.
