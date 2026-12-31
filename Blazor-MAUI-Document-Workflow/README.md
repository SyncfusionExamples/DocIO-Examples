# Blazor MAUI document workflow

This sample uses Syncfusion DocIO in a .NET MAUI Blazor Hybrid app. It creates a Word report, replaces text in a DOCX selected from the device, and converts a selected DOCX to PDF. The system share sheet offers destinations for the generated files; available destinations depend on the device.

The report follows a create, review, and publish workflow. It includes formatted headings, a table of contents, header, footer, shape, picture, table, chart, and SmartArt. The `Input` folder contains a sample report for the edit and conversion workflows. Transfer it to the device before selecting it in the file picker. Try replacing `review` with `approval`.

The app targets Android, iOS, Mac Catalyst, and Windows. Building and running each target requires its platform SDK and a supported development host. Syncfusion requires a license for its NuGet packages. Register a valid Syncfusion license using the licensing mechanism appropriate for your application; do not commit license keys to the repository.

## Conversion limitations

DocIO may render newly created or modified SmartArt differently in PDF because it does not generate the SmartArt graphic bounds. If fidelity is important, open and resave the DOCX in Microsoft Word before converting it. PDF pagination and rendering can also vary with fonts and platform. DocIO find-and-replace does not modify text inside SmartArt.
