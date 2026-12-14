<div align="center">

<img src="img/logo.png" alt="G-PDFtools logo" width="120">

# G-PDFtools

**Free PDF tools that run entirely in your browser.**

![HTML5](https://img.shields.io/badge/HTML5-E34F26?logo=html5&logoColor=white)
![CSS3](https://img.shields.io/badge/CSS3-1572B6?logo=css&logoColor=white)
![JavaScript](https://img.shields.io/badge/JavaScript-F7DF1E?logo=javascript&logoColor=black)

[Live demo](https://SyntaxAnonyme.github.io/G-pdftools/)

</div>

---

## About

G-PDFtools is a collection of everyday document tools. Files are processed on the visitor's device, so nothing is uploaded to a server. There is no account, no installation and no back end.

## Features

| Category | Tools |
| --- | --- |
| Organize | Merge, Split, Organize pages |
| Optimize | Compress, OCR |
| Convert from PDF | Word, PowerPoint, Excel, JPG |
| Convert to PDF | Word, PowerPoint, Excel, JPG |
| Edit | Annotate, Watermark, Rotate, Page numbers, Remove image background |

## Built with

- HTML, CSS and vanilla JavaScript
- [pdf-lib](https://github.com/Hopding/pdf-lib) to create and modify PDF files
- [PDF.js](https://github.com/mozilla/pdf.js) to render pages and extract text
- [JSZip](https://github.com/Stuk/jszip) to read Office files and build archives
- [docx](https://github.com/dolanmiu/docx) and [PptxGenJS](https://github.com/gitbrent/PptxGenJS) for Word and PowerPoint export
- [Tesseract.js](https://github.com/naptha/tesseract.js) for OCR
- [background-removal](https://github.com/imgly/background-removal-js) (AGPL licensed) for automatic background removal

Libraries are loaded from a CDN, so an internet connection is required.

## Getting started

```bash
git clone https://github.com/SyntaxAnonyme/G-pdftools.git
cd G-pdftools
python -m http.server 8000
```

Then open `http://localhost:8000` in a modern browser.

## Project structure

```text
G-pdftools/
├── img/            Logo and icons
├── index.html      Page structure and content
├── style.css       Layout and design
├── script.js       Tools and navigation
└── README.md
```

## Known limitations

- Office to PDF conversion keeps the main content, but complex layouts may differ. The text in the resulting PDF is not selectable.
- Only the modern Office formats are supported: `.docx`, `.xlsx` and `.pptx`.
- PDF to PowerPoint places each page on a slide as an image.
- Strong compression turns pages into images.
- Password protected PDF files are not supported.
- Very large files depend on the memory available on the device.

## Author

**SyntaxAnonyme** (Aymane Lamjammal)

Contact: [aymane.lamjammal2018@gmail.com](mailto:aymane.lamjammal2018@gmail.com)
