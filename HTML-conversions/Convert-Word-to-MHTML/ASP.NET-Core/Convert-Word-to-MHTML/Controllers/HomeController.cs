using Convert_Word_to_MHTML.Models;
using Microsoft.AspNetCore.Mvc;
using Syncfusion.DocIO;
using Syncfusion.DocIO.DLS;
using System.Diagnostics;

namespace Convert_Word_to_MHTML.Controllers
{
    public class HomeController : Controller
    {
        public IActionResult Index()
        {
            return View();
        }

        public IActionResult ConvertWordToMHTML()
        {
            //Opens the input file as stream.
            using (FileStream inputStream = new FileStream(Path.GetFullPath(@"Data/Input.docx"), FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            {
                //Loads the file stream into the DocIO instance.
                using (WordDocument document = new WordDocument(inputStream, FormatType.Docx))
                {
                    //Saves the document to memory stream in the target format.
                    MemoryStream outputStream = new MemoryStream();
                    document.Save(outputStream, FormatType.Mhtml);
                    outputStream.Position = 0;
                    //Downloads the converted file.
                    return File(outputStream, "multipart/related", "Result.mhtml");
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
