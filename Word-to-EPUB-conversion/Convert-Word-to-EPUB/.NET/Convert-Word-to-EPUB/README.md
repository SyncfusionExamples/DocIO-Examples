# Convert Word document to EPUB using C#

The [.NET Word Library](https://www.syncfusion.com/document-sdk/net-word-library) (DocIO) enables you to create, read, edit, and convert Word documents programmatically without Microsoft Word or interop dependencies. Using this library, you can **convert Word document to EPUB** using C#.

## Steps to convert Word document to EPUB programmatically

Step 1: Create a new .NET Core console application project.

Step 2: Install the [Syncfusion.DocIO.Net.Core](https://www.nuget.org/packages/Syncfusion.DocIO.Net.Core) NuGet package (a version that supports this format) as a reference to your project from [NuGet.org](https://www.nuget.org/).

Step 3: Include the following namespaces in the Program.cs file.

```csharp
using Syncfusion.DocIO;
using Syncfusion.DocIO.DLS;
using System.IO;
```

Step 4: Add the following code snippet in Program.cs file to convert Word document to EPUB.

```csharp
//Loads an existing Word document into DocIO instance.
using (FileStream fileStreamPath = new FileStream(Path.GetFullPath(@"Data/Template.docx"), FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
{
    using (WordDocument document = new WordDocument(fileStreamPath, FormatType.Docx))
    {
        //Exports the fonts used in the document.
        document.SaveOptions.EPubExportFont = true;
        //Exports header and footer.
        document.SaveOptions.HtmlExportHeadersFooters = true;
        //Creates file stream.
        using (FileStream outputFileStream = new FileStream(Path.GetFullPath(@"Output/Result.epub"), FileMode.Create, FileAccess.ReadWrite))
        {
            //Saves the Word document as EPUB to file stream.
            document.Save(outputFileStream, FormatType.EPub);
        }
    }
}
```

More information about Word to EPUB conversion and vice versa can be found in this [documentation](https://help.syncfusion.com/document-processing/word/conversions/epub-conversion) section.
