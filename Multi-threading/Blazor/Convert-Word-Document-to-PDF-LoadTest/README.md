# Concurrent Word to PDF conversion test

This Blazor Server app converts Word documents to PDF at the same time and shows the total time. It has two tabs. The mail merge tab uses a `SemaphoreSlim` that allows at most one conversion per CPU core at once. Both tabs run the renderer with `AutoDetectComplexScript` turned on so Hindi (Devanagari) text is shaped correctly. The PDFs are saved in `wwwroot/Output`.

## Tab 1: Word to PDF

Converts your own documents directly, with no mail merge. The app does not generate any documents for this tab. Choose one of two options:

- **Single document:** upload one document and say how many times to convert it at the same time.
- **Multiple documents:** upload a whole folder. Each file in the folder is converted once.

For both options, you choose the approach that runs the conversions:

- **Task.Run + WhenAll:** starts every conversion at once, with no limit.
- **Parallel.ForEachAsync (limited):** runs a set number of conversions at a time.
- **SemaphoreSlim (limited):** starts every task, but only a set number convert at a time. This is the default.
- **Channel workers (limited):** a fixed number of worker tasks read jobs from a queue.
- **Thread objects:** starts one dedicated thread per conversion, with no limit.

For the limited approaches, the maximum number of conversions at the same time is the number of CPU cores. For a single document you can change this number on the page.

## Tab 2: Mail merge and convert to PDF

The app builds a loan sanction template from scratch in code (`LoanTemplate.cs`), modelled on a supplied sample. It uses both kinds of mail merge:

- **Simple mail merge:** fields such as `lanNumber` and `totalAmount`, filled with `MailMerge.Execute`.
- **Group mail merge:** the `Applicant` group repeats once per applicant (three applicants), filled with `MailMerge.ExecuteGroup`. The template has two such groups: the applicant details and the signature block.

You enter how many times the same template should be mail merged and converted. The merges and conversions run at the same time, and the page shows the total time. The template has Hindi labels, and the Hindi values are kept in their own fields with a Devanagari font. The generated template is saved as `LoanTemplate.docx` so you can open it.

## Linux notes

On Linux the project references the native SkiaSharp and HarfBuzzSharp packages. A font with Devanagari glyphs must be installed (for example Noto Sans Devanagari). On Windows the `Mangal` font is used.
