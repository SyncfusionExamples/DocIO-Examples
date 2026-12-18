using Syncfusion.DocIO;
using Syncfusion.DocIO.DLS;
using System.IO;

namespace Create_and_insert_AutoText
{
    class Program
    {
        static void Main(string[] args)
        {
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
        }
    }
}
