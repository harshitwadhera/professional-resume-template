# Professional Tech Resume Template 1

A reusable DOCX resume template generator for tech profiles.

This project builds a polished resume from structured JSON data and provides a local review page for previewing the generated DOCX output.

## What It Does

- Generates a resume from [`data/harshit-wadhera-resume.json`](./data/harshit-wadhera-resume.json)
- Produces a DOCX file using the `docx` library
- Includes a local review UI for previewing the latest generated resume
- Supports a styled two-column professional tech resume layout

## Project Structure

- [`data/`](./data/)  
  Resume source data in JSON format

- [`src/builders/novoresume/build.js`](./src/builders/novoresume/build.js)  
  Main builder for Professional Tech Resume Template 1

- [`src/builders/classic/build.js`](./src/builders/classic/build.js)  
  Alternate resume builder

- [`tools/review/`](./tools/review/)  
  Local review server and browser preview UI

- [`output/test file/`](./output/test%20file/)  
  Generated DOCX output

## Requirements

- Node.js
- npm

## Install

```bash
npm install
```

## Build The Resume

```bash
npm run build:novoresume
```

This generates the DOCX file in:

```text
output/test file/
```

The output file name is based on the candidate name in the JSON data.

## Review In Browser

```bash
npm run review:novoresume
```

Then open:

```text
http://localhost:4173
```

The review page shows:

- the template source
- the latest generated DOCX preview
- a download button for the generated resume

## Update Resume Content

Edit:

[`data/harshit-wadhera-resume.json`](./data/harshit-wadhera-resume.json)

Then rebuild:

```bash
npm run build:novoresume
```

Refresh the review page to see updated output.

## Current Template Name

Professional Tech Resume Template 1

## Notes

- Browser preview is approximate; the downloaded DOCX is the final reference.
- Some layout and pagination behavior depends on how Microsoft Word renders DOCX files.
