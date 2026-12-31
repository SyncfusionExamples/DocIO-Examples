using System;
using System.IO;
using Syncfusion.DocIO;
using Syncfusion.DocIO.DLS;
using Syncfusion.DocIORenderer;
using Syncfusion.Office;
using Syncfusion.OfficeChart;
using Syncfusion.Pdf;

namespace DocumentWorkflow.Services
{
    public class DocumentService
    {
        public byte[] Create()
        {
            using (WordDocument document = new WordDocument())
            {
                IWSection section = document.AddSection();
                section.HeadersFooters.Header.AddParagraph().AppendText("Document workflow | Sample report");
                section.HeadersFooters.Footer.AddParagraph().AppendText("Document workflow sample");

                IWParagraph paragraph = section.AddParagraph();
                paragraph.AppendText("Project workflow report");
                paragraph.ApplyStyle(BuiltinStyle.Title);
                section.AddParagraph().AppendText("Contents");
                section.AddParagraph().AppendTOC(1, 3);

                paragraph = section.AddParagraph();
                paragraph.AppendText("Overview");
                paragraph.ApplyStyle(BuiltinStyle.Heading1);
                section.AddParagraph().AppendText("This sample tracks 25 documents through a publication workflow. The team drafts content, checks it for accuracy, and releases approved work to its audience.");
                section.AddParagraph().AppendText("The illustration shows each document moving from creation through review to publication. The stages below describe the handoff and the current workload.");
                using (MemoryStream imageStream = new MemoryStream(Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAANwAAABcCAIAAACKiEwOAAAB3klEQVR42u3cwW3CQBBGYdqgAfrinGLSAqIN2qCP3HKKBNcoyMaYze7M+EOvgcf/DmbXye7r+wcIxc5XAFECooQoAVFClIAoIUpAlIAoIUqgS5SH4zkCrb4FOqF0RElHlFakI0o6W4nyFuPTakU6oXRESUeUVqQjSjqitCIdUVpRlFakI0oritKKdMpEebpcGzJ8RToDdURJR5RWpOOZko4fOlakI0oritKKdERpRVFakY7D83fOILKcodARJR1RWpGOZ0oPYZ4prUhHlE21l/wZMh1RjllxZkg6ohy24tSQdETZW/vpkHQcnq95OW+J9up/c0Ong44oRSlKK9LxTOmZ0jOln6t0ROlgzzmlGx06ohysTUeUDT77z4/fZF+RTvoo/zhnX5FO+igfnVOvSEeUdETZxTnvinTSRznvnG5FOjminPJZ4hxwRToVjoSmrKacc61Ip0iU8wQ/baazuSjjX4HQ2VaUKe7l6BS5ZlztHPPnKp0id9/rnMOeodApck5ZaUU6dQ7PX3UOftpMp8iNzkvO8a9A6HjJ10u+XvK1Ih1RWlGUVqQjSivSESUdUVqRjijpiNKKdEZGCfwfooQoAVFClIAoIUpAlBAlIEpAlBAlIEqIEhAlRAl05g5H8s6X1OZOZgAAAABJRU5ErkJggg==")))
                {
                    IWPicture picture = section.AddParagraph().AppendPicture(imageStream);
                    picture.Width = 220;
                    picture.Height = 92;
                }

                Shape shape = ((WParagraph)section.AddParagraph()).AppendShape(AutoShapeType.RoundedRectangle, 180, 35);
                shape.TextBody.AddParagraph().AppendText("Goal: publish accurate content");

                paragraph = section.AddParagraph();
                paragraph.AppendText("Workflow");
                paragraph.ApplyStyle(BuiltinStyle.Heading1);
                section.AddParagraph().AppendText("Authors prepare drafts, reviewers resolve feedback, and publishers release the approved documents.");
                WSmartArt smartArt = section.AddParagraph().AppendSmartArt(OfficeSmartArtType.SegmentedProcess, 360, 100);
                smartArt.Nodes[0].TextBody.Text = "Create";
                smartArt.Nodes[1].TextBody.Text = "Review";
                smartArt.Nodes[2].TextBody.Text = "Publish";

                section.AddParagraph().AppendBreak(BreakType.PageBreak);
                paragraph = section.AddParagraph();
                paragraph.AppendText("Progress");
                paragraph.ApplyStyle(BuiltinStyle.Heading1);
                section.AddParagraph().AppendText("The snapshot below counts documents currently in each stage. The chart uses the same figures as the table; the counts total 25 documents.");
                IWTable table = section.AddTable();
                table.ResetCells(4, 2);
                string[,] rows = { { "Stage", "Documents" }, { "Create", "12" }, { "Review", "8" }, { "Publish", "5" } };
                for (int row = 0; row < 4; row++)
                    for (int column = 0; column < 2; column++)
                        table[row, column].AddParagraph().AppendText(rows[row, column]);

                WChart chart = section.AddParagraph().AppendChart(380, 200);
                chart.ChartType = OfficeChartType.Column_Clustered;
                chart.ChartTitle = "Documents by workflow stage";
                chart.ChartData.SetValue(1, 1, "Stage");
                chart.ChartData.SetValue(1, 2, "Documents");
                for (int row = 1; row < 4; row++)
                {
                    chart.ChartData.SetValue(row + 1, 1, rows[row, 0]);
                    chart.ChartData.SetValue(row + 1, 2, int.Parse(rows[row, 1]));
                }
                chart.Series.Add("Documents").Values = chart.ChartData[2, 2, 4, 2];
                chart.PrimaryCategoryAxis.CategoryLabels = chart.ChartData[2, 1, 4, 1];
                section.AddParagraph().AppendText("Next action: prioritize review of the eight documents awaiting feedback so completed drafts can move toward publication.");
                document.UpdateTableOfContents();
                using (MemoryStream output = new MemoryStream())
                {
                    document.Save(output, FormatType.Docx);
                    return output.ToArray();
                }
            }
        }

        public byte[] Edit(Stream input, string searchText, string replacementText)
        {
            using (WordDocument document = new WordDocument(input, FormatType.Automatic))
            using (MemoryStream output = new MemoryStream())
            {
                document.Replace(searchText, replacementText, false, false);
                document.Save(output, FormatType.Docx);
                return output.ToArray();
            }
        }

        public byte[] ConvertToPdf(Stream input)
        {
            using (WordDocument document = new WordDocument(input, FormatType.Automatic))
            using (DocIORenderer renderer = new DocIORenderer())
            using (PdfDocument pdf = renderer.ConvertToPDF(document))
            using (MemoryStream output = new MemoryStream())
            {
                pdf.Save(output);
                return output.ToArray();
            }
        }
    }
}
