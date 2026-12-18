# Remove building blocks from Word document using C#

The [.NET Word Library](https://www.syncfusion.com/document-sdk/net-word-library) (DocIO) enables you to create, read, edit, and convert Word documents programmatically without Microsoft Word or interop dependencies. Using this library, you can **remove building blocks from Word document** using C#.

## Steps to remove building blocks from Word document programmatically

Step 1: Create a new .NET Core console application project.

Step 2: Install the [Syncfusion.DocIO.Net.Core](https://www.nuget.org/packages/Syncfusion.DocIO.Net.Core) NuGet package (a version that supports building blocks) as a reference to your project from [NuGet.org](https://www.nuget.org/).

Step 3: Include the following namespaces in the Program.cs file.

```csharp
using Syncfusion.DocIO;
using Syncfusion.DocIO.DLS;
using System.IO;
```

Step 4: Add the following code snippet in Program.cs file to remove building blocks from Word document.

```csharp
//Opens an existing Word document.
using (FileStream fileStream = new FileStream(Path.GetFullPath(@"Data/Template.docx"), FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
{
    using (WordDocument document = new WordDocument(fileStream, FormatType.Docx))
    {
        GlossaryDocument glossary = document.GlossaryDocument;
        if (glossary != null)
        {
            //Gets the building block to remove.
            BuildingBlock buildingBlock = glossary.GetBuildingBlock(BuildingBlockGallery.AutoText, "General", "CompanyAddress");
            //Removes the building block from the glossary document.
            if (buildingBlock != null)
                glossary.BuildingBlocks.Remove(buildingBlock);
        }
        //Creates file stream.
        using (FileStream outputFileStream = new FileStream(Path.GetFullPath(@"Output/Result.docx"), FileMode.Create, FileAccess.ReadWrite))
        {
            //Saves the Word document to file stream.
            document.Save(outputFileStream, FormatType.Docx);
        }
    }
}
```

More information about building blocks can be found in this [documentation](https://help.syncfusion.com/document-processing/word/word-library/net/working-with-building-blocks) section.
