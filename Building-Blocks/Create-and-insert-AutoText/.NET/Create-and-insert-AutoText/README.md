# Create and insert AutoText in Word document using C#

The [.NET Word Library](https://www.syncfusion.com/document-sdk/net-word-library) (DocIO) enables you to create, read, edit, and convert Word documents programmatically without Microsoft Word or interop dependencies. Using this library, you can **create and insert autotext in Word document** using C#.

## Steps to create and insert autotext in Word document programmatically

Step 1: Create a new .NET Core console application project.

Step 2: Install the [Syncfusion.DocIO.Net.Core](https://www.nuget.org/packages/Syncfusion.DocIO.Net.Core) NuGet package (a version that supports building blocks) as a reference to your project from [NuGet.org](https://www.nuget.org/).

Step 3: Include the following namespaces in the Program.cs file.

```csharp
using Syncfusion.DocIO;
using Syncfusion.DocIO.DLS;
using System.IO;
```

Step 4: Add the following code snippet in Program.cs file to create and insert autotext in Word document.

```csharp
//Creates a new Word document.
using (WordDocument document = new WordDocument())
{
    IWSection section = document.AddSection();
    section.AddParagraph().AppendText("Quarterly Summary");
    //Creates the glossary document.
    document.GlossaryDocument = new GlossaryDocument(document);
    GlossaryDocument glossary = document.GlossaryDocument;
    //Creates a building block in the AutoText gallery.
    BuildingBlock autoText = new BuildingBlock(glossary);
    autoText.Name = "Confidential";
    autoText.Gallery = BuildingBlockGallery.AutoText;
    autoText.Category = "General";
    //Adds the content of the AutoText entry.
    WSection blockSection = new WSection(document);
    IWTextRange text = blockSection.AddParagraph().AppendText("This document is confidential.");
    text.CharacterFormat.Italic = true;
    autoText.Sections.Add(blockSection);
    glossary.BuildingBlocks.Add(autoText);
    //Inserts the AutoText entry through an AUTOTEXT field.
    IWParagraph paragraph = section.AddParagraph();
    WAutoTextField field = paragraph.AppendField("AutoText", FieldType.FieldAutoText) as WAutoTextField;
    //Sets the name of the AutoText entry that the field inserts.
    field.EntryName = "Confidential";
    //Updates the fields to fill the field result with the AutoText content.
    document.UpdateDocumentFields();
    //Creates file stream.
    using (FileStream outputFileStream = new FileStream(Path.GetFullPath(@"Output/Result.docx"), FileMode.Create, FileAccess.ReadWrite))
    {
        //Saves the Word document to file stream.
        document.Save(outputFileStream, FormatType.Docx);
    }
}
```

More information about building blocks can be found in this [documentation](https://help.syncfusion.com/document-processing/word/word-library/net/working-with-building-blocks) section.
