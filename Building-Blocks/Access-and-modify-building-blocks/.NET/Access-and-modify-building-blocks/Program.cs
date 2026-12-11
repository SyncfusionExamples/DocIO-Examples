using Syncfusion.DocIO;
using Syncfusion.DocIO.DLS;
using System.IO;

namespace Access_and_modify_building_blocks
{
    class Program
    {
        static void Main(string[] args)
        {
            //Opens an existing Word document.
            using (FileStream fileStream = new FileStream(Path.GetFullPath(@"Data/Template.docx"), FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                using (WordDocument document = new WordDocument(fileStream, FormatType.Docx))
                {
                    GlossaryDocument glossary = document.GlossaryDocument;
                    if (glossary != null)
                    {
                        //Gets the building block that matches the gallery, category, and name.
                        BuildingBlock buildingBlock = glossary.GetBuildingBlock(
                            BuildingBlockGallery.AutoText, "General", "CompanyAddress");
                        if (buildingBlock != null)
                        {
                            //Changes the description of the building block.
                            buildingBlock.Description = "Head office address.";
                            //Adds a paragraph to the content of the building block.
                            buildingBlock.FirstSection.AddParagraph()
                                .AppendText("Phone: (206) 555-0100");
                        }
                    }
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
}
