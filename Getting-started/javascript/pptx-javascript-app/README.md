# Getting started with the JavaScript PowerPoint Library in JavaScript

This sample is a static HTML page. It loads the `ej2.min.js` bundle (which exposes `ej.pptx`) from the Syncfusion CDN. It needs no build step.

## Prerequisites

- A modern web browser
- Node.js 18 or later, to run a static file server. The page must be served over `http://`, not opened from disk.

## Run

```bash
npm start
```

Open the address that `serve` prints and click **Generate PowerPoint document**.

## Output

The browser downloads `Output.pptx`. It has one slide with the centered text "Hello World!!!".

## Notes

- The CDN URL uses version 35.2.17. The user guide page shows 31.2.15, whose bundle has no `ej.pptx` namespace.
- Without a license key, the generated presentation carries a trial watermark. See the commented line in `script.js` and the [licensing documentation](https://help.syncfusion.com/document-processing/licensing/overview). Do not commit a key.
