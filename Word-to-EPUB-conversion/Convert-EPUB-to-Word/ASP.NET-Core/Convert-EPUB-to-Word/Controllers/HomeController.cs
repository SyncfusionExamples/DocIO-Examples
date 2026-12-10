using Convert_EPUB_to_Word.Models;
using Microsoft.AspNetCore.Mvc;
using Syncfusion.DocIO;
using Syncfusion.DocIO.DLS;
using System.Diagnostics;

namespace Convert_EPUB_to_Word.Controllers
{
    public class HomeController : Controller
    {
        public IActionResult Index()
        {
            return View();
        }

        public IActionResult ConvertEPUBToWord()
        {
            //Opens the input file as stream.
            using (FileStream inputStream = new FileStream(Path.GetFullPath(@"Data/Input.epub"), FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                //Loads the file stream into the DocIO instance.
                using (WordDocument document = new WordDocument(inputStream, FormatType.EPub))
                {
                    //Saves the document to memory stream in the target format.
                    MemoryStream outputStream = new MemoryStream();
                    document.Save(outputStream, FormatType.Docx);
                    outputStream.Position = 0;
                    //Downloads the converted file.
                    return File(outputStream, "application/vnd.openxmlformats-officedocument.wordprocessingml.document", "Result.docx");
                }
            }
        }

        [ResponseCache(Duration = 0, Location = ResponseCacheLocation.None, NoStore = true)]
        public IActionResult Error()
        {
            return View(new ErrorViewModel { RequestId = Activity.Current?.Id ?? HttpContext.TraceIdentifier });
        }
    }
}
