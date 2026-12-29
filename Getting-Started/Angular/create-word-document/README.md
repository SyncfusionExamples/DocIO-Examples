# Create a Word Document in an Angular App Using the JavaScript Word Library 

This sample demonstrates how to create a word document using the `Syncfusion JavaScript Word Library` in an `Angular` application.

The generated Word document includes custom page settings, formatted headings, styled paragraphs, tables, embedded images, and structured product information.

## Features Demonstrated

This sample shows how to:

- Create a Word document programmatically.
- Configure page size and margins.
- Apply built-in styles and custom formatting.
- Add headings, paragraphs, and formatted text.
- Insert images into a document.
- Create and format tables.
- Position images using text wrapping settings.
- Save and download the generated Word document.

## Project Structure

### app.ts

The `createWord()` method performs the following operations:

1. Creates a Word document.
2. Configures page settings and margins.
3. Applies document and heading styles.
4. Adds formatted title and description content.
5. Creates a product overview section.
6. Inserts images into a table layout.
7. Adds product information with formatted text.
8. Saves the document as Output.docx.

### app.html

The user interface includes:

- A sample description.
- A **Generate Word** button.
- Instructions for viewing the generated PDF.

When the button is clicked, the word document is generated and downloaded.

## Prerequisites

Ensure the following software is installed:

- Node.js
- Angular CLI

## Installation

Install the Syncfusion JavaScript Word Library package:

```bash
npm install @syncfusion/ej2-docx
```

## Running the Application

Install the project dependencies:

```bash
npm install
```

Start the Angular development server:

```bash
ng serve
```

Then open:

```text
http://localhost:4200/
```

Click **Generate Word** to create and download the PDF document.

## Additional Resources

### Documentation

[JavaScript Word Library Documentation](https://help.syncfusion.com/document-processing/word/word-library/javascript/create-word-document-angular)

### Online Demos

[JavaScript Word Library Demos](https://document.syncfusion.com/demos/document-library/angular/#/tailwind3/word/hello-world)

### Product Page

[JavaScript Word Library Product Page](https://www.syncfusion.com/document-sdk/javascript-word-library)