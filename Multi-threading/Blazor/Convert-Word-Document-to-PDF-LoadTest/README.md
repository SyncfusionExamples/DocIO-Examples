# Concurrent Word to PDF conversion test

This Blazor Server app converts Word documents to PDF at the same time and shows the total time. It has two tabs. Both use a `SemaphoreSlim` that allows at most one conversion per CPU core at once, and both run the renderer with `AutoDetectComplexScript` turned on so Hindi (Devanagari) text is shaped correctly. The PDFs are saved in `wwwroot/Output`.

## Tab 1: Word to PDF

Converts documents directly, with no mail merge. Choose where the documents come from:

- **Use default templates:** only when you pick this option, the app creates 10 complex sample documents in `App_Data/Documents`. They contain large and nested tables, images, footnotes, text boxes, shapes and Hindi text. You can convert one document many times, or convert all 10 documents once at the same time.
- **Import from local:** choose a single document and how many times to convert it, or upload a whole folder. Each file in the folder is converted once.

## Tab 2: Mail merge and convert to PDF

The app builds a loan sanction template from scratch in code (`LoanTemplate.cs`), modelled on a supplied sample. It uses both kinds of mail merge:

- **Simple mail merge:** fields such as `lanNumber` and `totalAmount`, filled with `MailMerge.Execute`.
- **Group mail merge:** the `Applicant` group repeats once per applicant (three applicants), filled with `MailMerge.ExecuteGroup`. The template has two such groups: the applicant details and the signature block.

You enter how many times the same template should be mail merged and converted. The merges and conversions run at the same time, and the page shows the total time. The template has Hindi labels, and the Hindi values are kept in their own fields with a Devanagari font. The generated template is saved as `LoanTemplate.docx` so you can open it.

## Benchmarks

The sibling project `Convert-Word-Document-to-PDF-LoadTest-Benchmarks` measures several concurrency strategies with BenchmarkDotNet. It reuses the strategy and document generator code from this app.

BenchmarkDotNet is built for repeatable measurements, so use it for comparing strategies. The pages in this app show a single run with a stopwatch, which is enough for a quick check.

## Linux notes

On Linux the project references the native SkiaSharp and HarfBuzzSharp packages. A font with Devanagari glyphs must be installed (for example Noto Sans Devanagari). On Windows the `Mangal` font is used.
