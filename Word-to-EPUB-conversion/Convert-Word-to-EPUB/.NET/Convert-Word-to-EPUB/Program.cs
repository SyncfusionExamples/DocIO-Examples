using Syncfusion.DocIO;
using Syncfusion.DocIO.DLS;
using System.IO;

namespace Convert_Word_to_EPUB
{
    class Program
    {
        static void Main(string[] args)
        {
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
        }
    }
}
