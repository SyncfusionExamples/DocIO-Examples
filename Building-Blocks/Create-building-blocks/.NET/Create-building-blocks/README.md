# Create building blocks in Word document using C#

The [.NET Word Library](https://www.syncfusion.com/document-sdk/net-word-library) (DocIO) enables you to create, read, edit, and convert Word documents programmatically without Microsoft Word or interop dependencies. Using this library, you can **create building blocks in Word document** using C#.

## Steps to create building blocks in Word document programmatically

Step 1: Create a new .NET Core console application project.

Step 2: Install the [Syncfusion.DocIO.Net.Core](https://www.nuget.org/packages/Syncfusion.DocIO.Net.Core) NuGet package (a version that supports building blocks) as a reference to your project from [NuGet.org](https://www.nuget.org/).

Step 3: Include the following namespaces in the Program.cs file.

```csharp
using Syncfusion.DocIO;
using Syncfusion.DocIO.DLS;
using System.IO;
```

Step 4: Add the following code snippet in Program.cs file to create building blocks in Word document.

```csharp
//Creates a new Word document.
using (WordDocument document = new WordDocument())
{
    document.EnsureMinimal();
    //Creates the glossary document that stores the building blocks.
    document.GlossaryDocument = new GlossaryDocument(document);
    GlossaryDocument glossary = document.GlossaryDocument;
    //Creates a new building block.
    BuildingBlock buildingBlock = new BuildingBlock(glossary);
    //Sets the name, gallery, and category of the building block.
    buildingBlock.Name = "CompanyAddress";
    buildingBlock.Gallery = BuildingBlockGallery.AutoText;
    buildingBlock.Category = "General";
    //Sets the description and the insert behavior.
    buildingBlock.Description = "Address of the company.";
    buildingBlock.Behavior = BuildingBlockBehavior.Paragraph;
    //Creates a section that holds the content of the building block.
    WSection section = new WSection(document);
    //Adds a formatted paragraph.
    IWTextRange textRange = section.AddParagraph().AppendText("Adventure Works Cycles");
    textRange.CharacterFormat.Bold = true;
    textRange.CharacterFormat.FontSize = 14;
    //Adds more paragraphs.
    section.AddParagraph().AppendText("123 Main Street");
    section.AddParagraph().AppendText("Seattle, WA 98101");
    //Adds the section to the building block.
    buildingBlock.Sections.Add(section);
    //Adds the building block to the glossary document.
    glossary.BuildingBlocks.Add(buildingBlock);
    //Creates file stream.
    using (FileStream outputFileStream = new FileStream(Path.GetFullPath(@"Output/Result.docx"), FileMode.Create, FileAccess.ReadWrite))
    {
        //Saves the Word document to file stream.
        document.Save(outputFileStream, FormatType.Docx);
    }
}
```

More information about building blocks can be found in this [documentation](https://help.syncfusion.com/document-processing/word/word-library/net/working-with-building-blocks) section.
