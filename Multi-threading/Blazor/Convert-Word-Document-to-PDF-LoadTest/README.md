# Concurrent Word to PDF conversion test

This Blazor Server app converts complex Word documents to PDF in different concurrency modes and shows the total time.

## What it does

- On first start it creates 10 complex sample documents in `App_Data/Documents`. They contain large and nested tables, images, footnotes, text boxes, shapes and Hindi (Devanagari) text.
- You pick a concurrency mode with a radio button: sequential, `Task.Run` with `Task.WhenAll`, `Parallel.ForEachAsync`, `SemaphoreSlim`, a `Channel` with worker tasks, or plain `Thread` objects.
- You choose to convert the same document many times or different documents.
- The first page of each document is a mail merge template. `MailMergeData.cs` fills it before the PDF is created: simple fields (customer name, company, date, and a Hindi name) with `Execute`, and a repeating `Orders` table region with `ExecuteGroup`.
- The renderer runs with `AutoDetectComplexScript` turned on, so Hindi text is shaped correctly.
- The PDFs are saved in `wwwroot/Output`.

## Benchmarks

The sibling project `Convert-Word-Document-to-PDF-LoadTest-Benchmarks` measures the same strategies with BenchmarkDotNet. It reuses the strategy and document generator code from this app.

BenchmarkDotNet is built for repeatable measurements, so use it for comparing strategies. The page in this app shows a single run with a stopwatch, which is enough for a quick check.

## Linux notes

On Linux the project references the native SkiaSharp and HarfBuzzSharp packages. A font with Devanagari glyphs must be installed (for example Noto Sans Devanagari). On Windows the `Mangal` font is used.
