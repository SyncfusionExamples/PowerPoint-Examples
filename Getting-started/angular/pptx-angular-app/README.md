# Getting started with the JavaScript PowerPoint Library in Angular

This sample is an Angular 18 app with one standalone component. A button creates a presentation with `@syncfusion/ej2-pptx` and downloads it.

## Prerequisites

- Node.js 18.19 or later
- npm 9 or later

## Install and run

```bash
npm install
npm start
```

Open `http://localhost:4200` and click **Create PowerPoint document**. To build, run `npm run build`.

## Output

The browser downloads `Output.pptx`. It has one slide with the centered text "Hello World!!!".

## Notes

- `HorizontalAlignmentType['Center']` uses bracket access because the Angular template enables `noPropertyAccessFromIndexSignature`.
- The initial bundle budgets in `angular.json` are raised because the library is larger than the Angular defaults.
- Without a license key, the generated presentation carries a trial watermark. See the commented lines in `src/app/app.component.ts` and the [licensing documentation](https://help.syncfusion.com/document-processing/licensing/overview). Do not commit a key.
