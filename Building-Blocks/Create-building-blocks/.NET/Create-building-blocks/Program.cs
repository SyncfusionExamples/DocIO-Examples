using Syncfusion.DocIO;
using Syncfusion.DocIO.DLS;
using System.IO;

namespace Create_building_blocks
{
    class Program
    {
        static void Main(string[] args)
        {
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
        }
    }
}
