using Syncfusion.DocIO.DLS;
using Syncfusion.OfficeChart;

//Load the document.
WordDocument document = new WordDocument(@"../../../Data/Input.docx");
WChart chart = document.LastParagraph.ChildEntities[0] as WChart;
//Sets X-axis label position.
chart.PrimaryCategoryAxis.TickLabelPosition = OfficeTickLabelPosition.TickLabelPosition_Low;
//Saves the document.
document.Save(@"../../../Output/Output.docx");
