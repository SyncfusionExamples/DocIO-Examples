using Syncfusion.DocIO;
using Syncfusion.DocIO.DLS;

using System.Drawing;
using System.Drawing.Imaging;


// Open the file as a Stream.
using (FileStream docStream = new FileStream(@"../../../Data/Input.docx", FileMode.Open, FileAccess.Read))
{
    // Load a file stream into a Word document.
    using (WordDocument wordDocument = new WordDocument(docStream, FormatType.Automatic))
    {
        ConvertEMFToPNG(wordDocument);
        wordDocument.Save(@"../../../Output/Output.docx");
    }
}

static void ConvertEMFToPNG(WordDocument wordDocument)
{
    WTextBody textBody = wordDocument.Sections[0].Body;
    // Iterate through the paragraphs of the text body
    foreach (WParagraph paragraph in textBody.Paragraphs)
    {
        // Iterates through the child elements of a paragraph.
        foreach (ParagraphItem item in paragraph.ChildEntities)
        {
            if (item is WPicture)
            {
                WPicture picture = item as WPicture;

                Image image = Image.FromStream(new MemoryStream(picture.ImageBytes));
                if (image.RawFormat.Equals(ImageFormat.Wmf))
                {
                    float height = picture.Height;
                    float width = picture.Width;
                    FileStream imgFile = new FileStream(@"../../../Output/Output.png", FileMode.OpenOrCreate, FileAccess.ReadWrite);
                    image.Save(imgFile, ImageFormat.Png);
                    imgFile.Dispose();
                    image.Dispose();

                    FileStream imageStream = new FileStream(@"../../../Output/Output.png", FileMode.Open, FileAccess.ReadWrite);
                    picture.LoadImage(imageStream);
                    picture.LockAspectRatio = false;
                    picture.Height = height;
                    picture.Width = width;
                }
            }
        }
    }
}

