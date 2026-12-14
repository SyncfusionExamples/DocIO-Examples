# Concurrent Word to PDF conversion test

This Blazor Server app converts Word documents to PDF at the same time and shows the total time. It has two tabs. Both use a `SemaphoreSlim` that allows at most one conversion per CPU core at once, and both run the renderer with `AutoDetectComplexScript` turned on so Hindi (Devanagari) text is shaped correctly. The PDFs are saved in `wwwroot/Output`.

## Tab 1: Word to PDF

Converts your own documents directly, with no mail merge. The app does not generate any documents for this tab. Choose one of two options:

- **Single document:** upload one document and say how many times to convert it at the same time.
- **Multiple documents:** upload a whole folder. Each file in the folder is converted once.

## Tab 2: Mail merge and convert to PDF

The app builds a loan sanction template from scratch in code (`LoanTemplate.cs`), modelled on a supplied sample. It uses both kinds of mail merge:

- **Simple mail merge:** fields such as `lanNumber` and `totalAmount`, filled with `MailMerge.Execute`.
- **Group mail merge:** the `Applicant` group repeats once per applicant (three applicants), filled with `MailMerge.ExecuteGroup`. The template has two such groups: the applicant details and the signature block.

You enter how many times the same template should be mail merged and converted. The merges and conversions run at the same time, and the page shows the total time. The template has Hindi labels, and the Hindi values are kept in their own fields with a Devanagari font. The generated template is saved as `LoanTemplate.docx` so you can open it.

## Benchmarks

The sibling project `Convert-Word-Document-to-PDF-LoadTest-Benchmarks` measures several concurrency strategies with BenchmarkDotNet. It reuses the strategy code from this app and uses `ComplexDocumentFactory.cs` to generate 10 complex sample documents (large tables, images, Hindi text) as its test input.

BenchmarkDotNet is built for repeatable measurements, so use it for comparing strategies. The pages in this app show a single run with a stopwatch, which is enough for a quick check.

## Linux notes

On Linux the project references the native SkiaSharp and HarfBuzzSharp packages. A font with Devanagari glyphs must be installed (for example Noto Sans Devanagari). On Windows the `Mangal` font is used.
