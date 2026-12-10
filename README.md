<p align="center">
  <a href="https://carbone.io/" target="_blank">
    <img alt="CarboneJS" width="100" src="https://carbone.io/img/carbone_icon_v3_github.png">
  </a>
</p>

<p align="center">
<a href="https://www.npmjs.com/package/carbone">
    <img src="https://badgen.net/npm/dt/carbone" alt="npm badge">
  </a>
  <a href="https://www.npmjs.com/package/carbone">
    <img src="https://badgen.net/npm/dm/carbone" alt="npm badge">
  </a>
  <a href="https://www.npmjs.com/package/carbone">
    <img src="https://badgen.net/npm/v/carbone" alt="carbone version badge">
  </a><br/>
  <a href="https://carbone.io/documentation/design/overview/getting-started.html">
    <img src="https://badgen.net/badge/docs/carbone.io/blue?icon=wiki" alt="documentation badge">
  </a>
  <a href="https://packagephobia.com/result?p=carbone">
    <img src="https://badgen.net/packagephobia/install/carbone?icon=packagephobia" alt="install size badge">
  </a>
  <a href="https://hub.docker.com/r/carbone/carbone-ee">
    <img src="https://badgen.net/docker/pulls/carbone/carbone-ee?icon=docker" alt="docker badge">
  </a>
  <a href="https://github.com/carboneio/carbone">
    <img src="https://badgen.net/github/forks/carboneio/carbone?icon=github" alt="github fork badge">
  </a>
</p>


<p><b>⚡️ Fast, Simple and Powerful report generator</b> in any format PDF, DOCX, XLSX, ODT, PPTX, ODS, XML, CSV using templates and your JSON data as input !</p>

## This fork

This is Carbone 3.9.2 (`carboneio/carbone` master) with a few additions. A template that uses none of
them renders exactly as with Carbone 3.9.2, and the data passed to `render` is never modified.

Install it from git: `npm install git+https://github.com/erennyuksell/carbone.git#<commit>`.

| Addition | Template | Works in |
|---|---|---|
| Remove an element when a condition is true | `{d.note:ifEM():drop(p)}`, `drop(tr)`, `drop(tc)`, `drop(tbl)`; `drop(row)` in a sheet | DOCX, XLSX |
| Picture from a data URI | `{d.photo:imageSize(120)}` (width in points), `imageSize(120,80)`, `imageSize()` | DOCX |
| Picture from the alternative text of a template picture | title or description of the picture set to `{d.photo}` | DOCX, ODT |
| Text style | `fontColor(#FF0000)`, `fontSize(14)`, `fontBold()`, `fontFamily(Arial)`, also with `.path` arguments | DOCX |
| Async formatters | a formatter added with `addFormatters` may return a promise | all |

Pictures are data URIs (`data:image/png;base64,...`) or a name given in the option `pictures` (`picture:<name>`).
A picture repeated in a loop shows the picture of each row.

PDF export options reach LibreOffice: `convertTo: { formatName: 'pdf', formatOptions: { UseTaggedPDF: false, Watermark: 'DRAFT' } }`.
Upstream Carbone 3 accepted them but never passed them on. Any option of LibreOffice's `writer_pdf_Export` filter can be
given as a boolean, a number or a string (LibreOffice 7.4 or later).

`factoryRecycleAfter: 200` restarts a LibreOffice process after it converted 200 documents (LibreOffice's memory grows
with use). Off by default; it works next to the memory rule (`factoryMemoryFileSize`, `factoryMemoryThreshold`).

LibreOffice profiles left in `tempPath` by a Node process that stopped without cleaning (crash, `SIGKILL`) are removed
when the next factory starts. A profile is named after the process which created it; profiles of running processes are
kept.

`reuseOfficeProfile: true` (off by default) keeps the profile of the first LibreOffice which starts in `tempPath`, and
the next factories, also after a restart of Node, start from a copy of it. A new profile makes LibreOffice set it up and
restart itself on its first start: two factories were ready in 1.2 s instead of 3.2 s (LibreOffice 24.8, macOS). A new
LibreOffice version gets a new template.

Render options of the fork, all off by default:

- `imageUrls: true`: `imageSize` also accepts http and https URLs and downloads them (10 s, 20 MB). Leave it off when the data can come from users, otherwise the server requests any address found in the data.
- `pictures: { <name>: Buffer }`: the bytes of the pictures the data names with `picture:<name>` (letters, digits, `_` and `-`, up to 128). A Uint8Array is accepted too. The data stays small: a monthly report of 500 photos of 94 KB was filled in 105 ms and 233 MB instead of 690 ms and 1,047 MB with data URIs (median of 3, Node 22, macOS). A name the option does not give, or bytes that are not a PNG, JPEG, GIF, BMP, WebP, SVG or TIFF picture, make the render fail.
- `outputFile: '<path>'`: the document is streamed to this path while it is zipped and the callback gets the path instead of a Buffer, so the whole file is never held in memory once more. The caller chooses the path (like `templatePath`, never user input). Only without a conversion (`convertTo` the template's own format) and without `renderPrefix`. The zip has the same entries as the Buffer: a monthly report of 2,827 photos (319 MB) no longer builds a second 319 MB copy with `Buffer.concat`.
- `fontOptions: { fontFamily, fontSize, fontBold }`: change the font written in every run of a Word document.
- `keepLeadingSpace: true`: a value starting with a space starts with two non-breaking spaces, so Word shows the space.
- `wrapPrimitiveArrays: true`: `['a', 'b']` becomes `[{ value : 'a' }, { value : 'b' }]`, to loop over it with `{d.list[i].value}`.
- `trimTrailingParagraphs: true`: remove the empty paragraphs at the end of a Word document (blank lines after the last table, paragraphs left empty by markers). When the content fills the page they push a blank page into the PDF. Paragraphs with a picture, a field, a bookmark or a section break are kept; after a final table one paragraph of 1 point stays.

Pictures already compressed (JPEG, PNG, GIF, WebP) are stored in the document without being deflated again: it takes
time and saves almost nothing (the report above: 196 ms to deflate, the same 45.8 MB). Upstream Carbone deflates every file.

The formatters write a marker that is handled after rendering. Each render uses its own random marker,
so text in the data that looks like a formatter (`:drop(p)`, `:imageSize(...)`) is printed as text.

LibreOffice and its Python bridge get only the environment variables they need to run (`PATH`, `HOME`, `LANG`,
`LC_*`, `SAL_*`, temporary directories, fontconfig and the Windows system variables). The other variables of the
Node process, often secrets such as database passwords, are not passed: a document converted by LibreOffice can
read environment variables (CVE-2024-12426 before LibreOffice 24.8.4). Add variables with the option
`converterEnv: { NAME : 'value' }`; `converterEnv: process.env` passes everything, as before.

When LibreOffice is not installed, starting the factories (`startFactory: true`) no longer crashes Node, and a process
that cannot be started is tried again after 5 seconds instead of in a loop.

`converterBlockExternalLinks: true` (off by default): LibreOffice does not load what a document links to, a picture
given by a web address or by a path on the server. Turn it on when the documents come from users. Pictures stored in
the document are not affected.

### News 2026/11

[Join us on our Discord](https://discord.gg/kKB3aPYqnh)

Use the latest version (v5+) for free with our [Docker Edition](https://hub.docker.com/r/carbone/carbone-ee):

```sh
  docker pull carbone/carbone-ee:latest
```

No license is required to start the [On-Premise Docker Edition](https://hub.docker.com/r/carbone/carbone-ee) with the REST API (same API as the [Cloud Edition](https://carbone.io/pricing.html)).
A license is only required for advanced features. By default, only community features are enabled.

Check out our [changelog](https://carbone.io/changelog.html)

This open-source edition, which can be embedded in Node.js, is always one major version behind. We will update it to v4 as soon as possible. Thank you for your patience.

Feel free to contact us [via chat](https://carbone.io) if you need further information or  **professional support**. 

## Table of content

README language: 🇨🇳 [简体中文](./doc/README.zh-cn.md), 🇺🇸 [English](README.md)

<!-- MarkdownTOC -->

- [Features](#features)
- [How it works?](#how-it-works)
- [Minimum Requirements](#minimum-requirements)
- [Getting started](#getting-started)
  - [Basic sample](#basic-sample)
  - [PDF generation, document conversion](#pdf-generation-document-conversion)
- [More examples](#more-examples)
- [API Reference](#api-reference)
- [Command line tools](#command-line-tools)
- [Issues](#issues)
- [Roadmap](#roadmap)
- [Performance](#performance)
- [Licenses and editions](#licenses-and-editions)
- [Philosophy](#philosophy)
- [Contributors](#contributors)

<!-- /MarkdownTOC -->

## Features

  - 🍏  **Extremely simple** : Create templates with LibreOffice™, Google Docs, Microsoft Office™, TinyMCE, CKEditor, ...
  - 🎨 **Unlimited design** : The limit is your document editor: pagination, headers, footers, tables...
  - 📝 **Convert documents** : thanks to the integrated document converter
  - 📐 **Unique template engine** : Insert JSON-like markers `{d.companyName}` directly in your document
  - ⭐️ **Flexible** : Use any XML documents as a template: docx, odt, ods, xlsx, html, pptx, odp, custom xml files...
  - 🚀 **Future-proof** : A powerful XML-agnostic algorithm understands what to do without knowing XML document specifications
  - 🌈 **Multilingual** : One template, multiple languages. Update translation files automatically
  - 💎 **Format data** : Use built-in date and number formatters or create your own in Javascript
  - 🏎 **Fast** : Manage multiple LibreOffice threads for document conversion, optimized code generation for each report

## How it works?

Carbone is a mustache-like template engine `{d.companyName}`.

Template language documentation : https://carbone.io/documentation.html

- The template can be any XML-document coming from LibreOffice™ or Microsoft Office™  (ods, docx, odt, xslx...)
- The injected data must be a JSON object or array, coming directly from your existing APIs for example

Carbone analyzes your template and inject data in the document. The generated document can be exported as is, or converted to another format (PDF, ...) using LibreOffice if it is installed on the system.
Carbone is working only on the server-side.


## Minimum Requirements

- NodeJS 14.x+
- Runs on OSX, Linux (servers and desktop), and Windows

#### Optional

- LibreOffice server if you want to use the document converter and generate PDF. Without LibreOffice, you can still generate docx, xlsx, pptx, odt, ods, odp, html as long as your template is in the same format.
- Carbone v5 also supports Chrome and OnlyOffice converters


## Getting started

### Basic sample

1 - Install it

```bash
  npm install carbone
```

2 - Copy-paste this code in a new JS file, and execute it with node

```javascript
  const fs = require('fs');
  const carbone = require('carbone');

  // Data to inject
  var data = {
    firstname : 'John',
    lastname : 'Doe'
  };

  // Generate a report using the sample template provided by carbone module
  // This LibreOffice template contains "Hello {d.firstname} {d.lastname} !"
  // Of course, you can create your own templates!
  carbone.render('./node_modules/carbone/examples/simple.odt', data, function(err, result){
    if (err) {
      return console.log(err);
    }
    // write the result
    fs.writeFileSync('result.odt', result);
  });
```

### PDF generation, document conversion

Carbone uses efficiently LibreOffice to convert documents. Among all tested solutions, it is the most reliable and stable one in production for now.

Carbone does a lot of thing for you behind the scene:

- starts LibreOffice in "server-mode": headless, no User Interface loaded
- manages multiple LibreOffice workers to maximize performance (configurable number of workers)
- automatically restarts LibreOffice worker if it crashes or does not respond
- job queue, re-try conversion three times if something bad happen


##### 1 - install LibreOffice

###### on OSX

- Install LibreOffice normally using the stable version from https://www.libreoffice.org/

###### on Ubuntu Server & Ubuntu desktop

> Be careful, LibreOffice which is provided by the PPA libreoffice/ppa does not bundled python (mandatory for Carbone). The best solution is to download the LibreOffice Package from the official website and install it manually:

```bash
  # remove all old version of LibreOffice
  sudo apt remove --purge libreoffice*
  sudo apt autoremove --purge

  # Download LibreOffice debian package. Select the right one (64-bit or 32-bit) for your OS.
  # Get the latest from http://download.documentfoundation.org/libreoffice/stable
  # or download the version currently "carbone-tested":
  wget https://downloadarchive.documentfoundation.org/libreoffice/old/7.5.1.1/deb/x86_64/LibreOffice_7.5.1.1_Linux_x86-64_deb.tar.gz

  # Install required dependencies on ubuntu server for LibreOffice 7.0+
  sudo apt install libxinerama1 libfontconfig1 libdbus-glib-1-2 libcairo2 libcups2 libglu1-mesa libsm6

  # Uncompress package
  tar -zxvf LibreOffice_7.5.1.1_Linux_x86-64_deb.tar.gz
  cd LibreOffice_7.5.1.1_Linux_x86-64_deb/DEBS

  # Install LibreOffice
  sudo dpkg -i *.deb

  # If you want to use Microsoft fonts in reports, you must install the fonts
  # Andale Mono, Arial Black, Arial, Comic Sans MS, Courier New, Georgia, Impact,
  # Times New Roman, Trebuchet, Verdana,Webdings)
  sudo apt install ttf-mscorefonts-installer

  # If you want to use special characters, such as chinese ideograms, you must install a font that support them
  # For example:
  sudo apt install fonts-wqy-zenhei
```

##### 2 - generate PDF

And now, you can use the converter, by passing options to render method.

> Don't panic, only the first conversion is slow because LibreOffice must starts
> Once started, LibreOffice stays on to make new conversions faster

```javascript
  var data = {
    firstname : 'John',
    lastname : 'Doe'
  };

  var options = {
    convertTo : 'pdf' //can be docx, txt, ...
  };

  carbone.render('./node_modules/carbone/examples/simple.odt', data, options, function(err, result){
    if (err) return console.log(err);
    fs.writeFileSync('result.pdf', result);
    process.exit(); // to kill automatically LibreOffice workers
  });
```


## More examples

##### Nested repetition in a docx document and spreadsheet

```javascript

  var data = [
    {
      movieName : 'Matrix',
      actors    : [{
        firstname : 'Keanu',
        lastname  : 'Reeves'
      },{
        firstname : 'Laurence',
        lastname  : 'Fishburne'
      },{
        firstname : 'Carrie-Anne',
        lastname  : 'Moss'
      }]
    },
    {
      movieName : 'Back To The Future',
      actors    : [{
        firstname : 'Michael',
        lastname  : 'J. Fox'
      },{
        firstname : 'Christopher',
        lastname  : 'Lloyd'
      }]
    }
  ];

  carbone.render('./node_modules/carbone/examples/movies.docx', data, function(err, result){
    if (err) return console.log(err);
    fs.writeFileSync('movies_result.docx', result);
  });

  carbone.render('./node_modules/carbone/examples/flat_table.ods', data, function(err, result){
    if (err) return console.log(err);
    fs.writeFileSync('flat_table_result.ods', result);
  });
```


## API Reference

To check out the **[api reference](https://carbone.io/documentation/developer/embedding/embedding-in-node.html)** and the **[documentation](https://carbone.io/documentation)**, visit [carbone.io](http://carbone.io).


## Command line tools

To checkout out the Carbone CLI documentation, visit [carbone.io](https://carbone.io/documentation/developer/embedding/embedding-in-node.html#cli)

## Issues

If you're facing any issues with this Community Edition, search a similar issue to ensure it doesn't already exist on [Github](https://github.com/carboneio/carbone/issues). Otherwhise, [create an issue to help us](https://github.com/carboneio/carbone/issues/new/choose).

## Roadmap

The roadmap is pinned on the github issues list.

## Performance

⚡️ Our own PDF converter, **Carbone ICE (Instant Converter Engine)**, is now available. It is much faster than LibreOffice. Select it with the `converter` option set to `"I"`.

A public benchmark, including the API and the Docker image, is available here: [document-generator-benchmark](https://carboneio.github.io/document-generator-benchmark/).

Results for a one-page DOCX invoice (`carbone/carbone-ee:full-5.15.0`, Apple M4 Max, September 2026):

| Invoice DOCX                | Documents / min (1 CPU, 1 VU) | Documents / min (4 CPU, 5 VU) | Pages / s (large documents) |
| --------------------------- | ----------------------------: | ----------------------------: | --------------------------: |
| **DOCX → DOCX** (merge only) | 10,302 (7.5 ms)              | 17,871 (24 ms)                | 1,059                       |
| **DOCX → PDF** Carbone ICE   | 2,842 (24 ms)                | 13,856 (29 ms)                | 141                         |
| **DOCX → PDF** LibreOffice   | 1,144 (60 ms)                | 5,796 (63 ms)                 | 5                           |
| **DOCX → PDF** OnlyOffice    | 245 (249 ms)                 | 934 (434 ms)                  | 26                          |

Another public benchmark compares pure document conversion (DOCX → PDF, HTML → PDF) with other free converters (Gotenberg, Collabora, Jod-converter, Pandoc): [document-converter-benchmark](https://github.com/carboneio/document-converter-benchmark). It uses the free Community Edition of the Carbone Docker image, no license required. With 4 threads, Carbone converts a DOCX to PDF in ~17 ms with Carbone ICE (~400 ms with Gotenberg, which runs LibreOffice on a single thread), and an HTML to PDF in ~8 ms (~375 ms with Gotenberg).

Older measurements of this npm package (`carbone` v3), kept for reference: they were made on older hardware and are a bit outdated. See the benchmarks above for up-to-date figures.

Report generation speed (without network latency), using a basic one-page DOCX template:

  - ~ `10 ms / report` without document conversion (analyzing, injection, rendering)
  - ~ `50 ms / report` with a PDF conversion (100 loops, 3 LibreOffice workers, without cold-start)

On a MacBook Pro Mid-2015, 2,2 Ghz i7, 16Go.

## Licenses and editions

There are two editions of Carbone:

- Carbone Community Edition (this source code and the npm package `carbone`) is source-available and freely available under the [Carbone Code License (CCL)](LICENSE.md). Roughly speaking, as long as you are not offering the Carbone source code as a hosted
  Document-Generator-as-a-Service like [Carbone Cloud](https://carbone.io/pricing.html), and you are not building a competing document generator with it, you can use all Community features for free, inside your own products. See [which license applies to each edition](https://carbone.io/company/licenses.html).
- Carbone Enterprise Edition (hosted and on-premise) includes additional features. Here is a [high-level comparison table](https://carbone.io/documentation/design/overview/template-feature.html#template-types) of community and enterprise features.

The Community Edition is one major version behind the Enterprise Edition. This rule may change in the future.

## Philosophy

> Our ultimate goal

[2% percent](https://help.carbone.io/en-us/article/2-for-charitable-purposes-59iyg3) of our hosted solution revenues goes to charity


## Contributors

Thanks to all Carbone contributors (random order)

  - Florian Bezagu
  - Matthieu Robin
  - Arnaud Lelièvre
  - Maxime Vincent
  - Enzo Ghemard
  - Jordan Nourry
  - Etienne Rouillard
  - Guillaume Chevaux
  - Fabien Bigant
  - Maxime Magne
  - Vincent Bertin
  - Léo Labruyère
  - Aurélien Kermabon
  - [Steeve Payraudeau](https://github.com/steevepay)

