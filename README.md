# Resume Platform

A local-first resume generator that lets anyone run the app, enter their own details, and build a resume in either `Classic` or `Professional Template` format.

## What It Does

- Stores resume content in [`data/candidate-resume.json`](./data/candidate-resume.json)
- Generates DOCX files from that structured data
- Provides a local Angular app for editing resume details and previewing output
- Supports two templates from the same app:
  - `classic`
  - `professional-template`

## Project Structure

- [`data/`](./data/)
  Resume source data in JSON format

- [`src/app/`](./src/app/)
  Angular application code

- [`src/app/app.component.ts`](./src/app/app.component.ts)
  Main local resume application UI

- [`src/app/services/review-api.service.ts`](./src/app/services/review-api.service.ts)
  Front-end API client for saving, building, previewing, and downloading resumes

- [`src/templates/`](./src/templates/)
  Resume template generation logic and shared template utilities

- [`src/templates/classic/build.js`](./src/templates/classic/build.js)
  Classic one-column DOCX builder

- [`src/templates/professional-template/build.js`](./src/templates/professional-template/build.js)
  Professional Template two-column DOCX builder

- [`src/server.js`](./src/server.js)
  Local HTTP server for the app, APIs, preview delivery, and downloads

- [`src/build.mjs`](./src/build.mjs)
  App bundling script for the local Angular UI

- [`src/index.html`](./src/index.html), [`src/main.ts`](./src/main.ts), [`src/styles.css`](./src/styles.css)
  App entry files

- [`output/classic/`](./output/classic/)
  Generated Classic DOCX files

- [`output/professional-template/`](./output/professional-template/)
  Generated Professional Template DOCX files

## Requirements

- Node.js
- npm

## Install

```bash
npm install
```

## Build Individual Templates

Classic:

```bash
npm run build:classic
```

Professional Template:

```bash
npm run build:professional-template
```

Each build reads the shared JSON resume data and writes a DOCX file into its own output folder.

## Build The App

```bash
npm run build:app
```

This compiles the Angular app from [`src/`](./src/) into:

```text
src/dist/
```

## Run The Local Resume App

```bash
npm run app
```

Then open:

```text
http://localhost:4173
```

From the local app you can:

- enter and edit resume details
- save those details back to JSON
- switch between `Classic` and `Professional Template`
- build the selected template
- preview and download the selected DOCX

## Update Resume Content

You can either:

1. Edit [`data/candidate-resume.json`](./data/candidate-resume.json) directly.
2. Run the local app and update the form in the browser.

## Angular App Notes

- The app now lives directly under [`src/`](./src/).
- UI logic lives in [`src/app/app.component.ts`](./src/app/app.component.ts).
- API access is isolated in [`src/app/services/review-api.service.ts`](./src/app/services/review-api.service.ts).
- Shared front-end types live in [`src/app/models/resume.model.ts`](./src/app/models/resume.model.ts).
- Template generation logic lives in [`src/templates/`](./src/templates/).

## Notes

- Browser preview is approximate; the downloaded DOCX is the final reference.
- Some layout and pagination behavior depends on how Microsoft Word renders DOCX files.
