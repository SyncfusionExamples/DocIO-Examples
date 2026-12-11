using Syncfusion.DocIO;
using Syncfusion.DocIO.DLS;
using System.IO;

namespace Remove_building_blocks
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
        }
    }
}
