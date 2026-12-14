using Syncfusion.DocIO;
using Syncfusion.DocIO.DLS;
using Syncfusion.Drawing;

// Builds the "loan sanction" mail merge template from scratch (modelled on the supplied Template.docx)
// and fills it. The template uses both kinds of mail merge:
//   - simple merge fields (lanNumber, totalAmount ...), filled with MailMerge.Execute
//   - a group (BeginGroup:Applicant ... EndGroup:Applicant) that repeats once per applicant,
//     filled with MailMerge.ExecuteGroup
// Labels and values contain Hindi text. A Hindi run never starts a paragraph or cell, because the
// renderer dropped the first word of such runs in testing.
public static class LoanTemplate
{
    static IWTextRange AppendHindi(IWParagraph para, string text, float? size = null)
    {
        IWTextRange r = para.AppendText(text);
        r.CharacterFormat.FontName = "Mangal";
        r.CharacterFormat.FontNameBidi = "Mangal";
        if (size.HasValue) { r.CharacterFormat.FontSize = size.Value; r.CharacterFormat.FontSizeBidi = size.Value; }
        return r;
    }

    public class Applicant
    {
        public string ApplicantNumber { get; set; } = "";
        public string applicantsTitle { get; set; } = "";
        public string applicantsName { get; set; } = "";
        public string applicantsCustomerAddresses { get; set; } = "";
        public string guarantorAddress { get; set; } = "";
        public string appCollaterlCollateral_Address { get; set; } = "";
        public string appCollaterlnatureOfProperty { get; set; } = "";
    }

    public static byte[] Create()
    {
        using var doc = new WordDocument();
        doc.EnsureMinimal();
        var normal = (WParagraphStyle)doc.Styles.FindByName("Normal");
        normal.CharacterFormat.FontName = "Calibri";
        normal.CharacterFormat.FontSize = 11;

        IWSection s = doc.LastSection;
        s.PageSetup.Margins.All = 72;

        IWParagraph title = s.AddParagraph();
        title.ApplyStyle(BuiltinStyle.Heading2);
        title.ParagraphFormat.HorizontalAlignment = HorizontalAlignment.Center;
        title.AppendText("LOAN SANCTION AND APPLICANT INFORMATION SHEET / ");
        AppendHindi(title, "ऋण स्वीकृति एवं आवेदक सूचना पत्रक");
        Text(s, "This document serves as the official loan sanction and applicant information record. The details were provided by the applicant(s) and verified against the submitted documents.",
            "यह दस्तावेज़ ऋण स्वीकृति और आवेदक की जानकारी का आधिकारिक अभिलेख है।");

        Heading(s, "Loan Summary", "ऋण सारांश");
        Text(s, "The loan has been sanctioned subject to the terms and conditions of the lending institution. Please review all sections carefully.",
            "ऋण ऋणदाता संस्था की नियम और शर्तों के अधीन स्वीकृत किया गया है।");
        Table(s, "Particulars", "Details",
            ("LAN Number", "ऋण संख्या", "lanNumber"),
            ("Execution Date", "निष्पादन तिथि", "executionDate"),
            ("Business Date", "व्यावसायिक तिथि", "businessDate"),
            ("Sourcing Branch", "स्रोत शाखा", "sourcingBranch"));

        // Group 1: one block per applicant, including the guarantor and the property offered as security.
        Heading(s, "Applicant Information", "आवेदक की जानकारी");
        Group(s, "BeginGroup:Applicant");
        IWParagraph num = s.AddParagraph();
        num.AppendText("Applicant ").CharacterFormat.Bold = true;
        Field(num, "ApplicantNumber").CharacterFormat.Bold = true;
        num.AppendText(" :").CharacterFormat.Bold = true;
        Text(s, "The following details belong to the applicant associated with this loan account.",
            "निम्नलिखित विवरण इस ऋण खाते से जुड़े आवेदक के हैं।");
        IWParagraph name = s.AddParagraph();
        name.AppendText("Name: ");
        Field(name, "applicantsTitle"); name.AppendText(" ");
        Field(name, "applicantsName");
        IWParagraph addr = s.AddParagraph();
        addr.AppendText("Residential Address: ");
        Field(addr, "applicantsCustomerAddresses");

        Heading(s, "Guarantor Information", "गारंटर की जानकारी");
        Text(s, "The guarantor mentioned below agrees to support the obligations arising from the sanctioned loan.",
            "नीचे उल्लिखित गारंटर स्वीकृत ऋण से उत्पन्न दायित्वों का समर्थन करने के लिए सहमत है।");
        IWParagraph gaddr = s.AddParagraph();
        gaddr.AppendText("Guarantor Address: ");
        Field(gaddr, "guarantorAddress");

        Heading(s, "Property Offered as Security", "सुरक्षा के रूप में प्रस्तुत संपत्ति");
        Table(s, "Property Information", "Details",
            ("Property Address", "संपत्ति का पता", "appCollaterlCollateral_Address"),
            ("Nature of Property", "संपत्ति का प्रकार", "appCollaterlnatureOfProperty"));
        Group(s, "EndGroup:Applicant");

        Heading(s, "Loan Information", "ऋण की जानकारी");
        Text(s, "The loan facility has been approved based on the applicant's eligibility, credit evaluation and supporting documentation.",
            "ऋण सुविधा आवेदक की पात्रता और क्रेडिट मूल्यांकन के आधार पर स्वीकृत की गई है।");
        Table(s, "Particulars", "Details",
            ("Purpose of Loan", "ऋण का उद्देश्य", "PurposeofLoan"),
            ("Total Amount", "कुल राशि", "totalAmount"),
            ("Scheme Type", "योजना का प्रकार", "schemeType"));

        Heading(s, "Interest and EMI Details", "ब्याज और ईएमआई विवरण");
        Table(s, "Particulars", "Details",
            ("Rate of Interest", "ब्याज दर", "roiLabel"),
            ("EMI Amount", "ईएमआई राशि", "appFinancialEmi"),
            ("EMI Start Date", "ईएमआई प्रारंभ तिथि", "emiStartDate"));

        Heading(s, "Additional Information", "अतिरिक्त जानकारी");
        IWParagraph web = s.AddParagraph();
        web.AppendText("For repayment schedules and account support, please visit. Website: ");
        Field(web, "websiteLink");

        // Group 2: signature block, repeated once per applicant.
        Heading(s, "Applicant Signatures", "आवेदक के हस्ताक्षर");
        Text(s, "I/We acknowledge receipt of this loan sanction information sheet and agree to comply with the applicable terms.",
            "मैं/हम इस ऋण स्वीकृति सूचना पत्रक की प्राप्ति स्वीकार करता हूँ/करते हैं।");
        Group(s, "BeginGroup:Applicant");
        IWParagraph sign = s.AddParagraph();
        sign.AppendText("Applicant ");
        Field(sign, "ApplicantNumber"); sign.AppendText(" : ");
        Field(sign, "applicantsTitle"); sign.AppendText(" ");
        Field(sign, "applicantsName");
        s.AddParagraph().AppendText("Signature: __________________________");
        s.AddParagraph().AppendText("Date: ______________________________");
        Group(s, "EndGroup:Applicant");

        using var ms = new MemoryStream();
        doc.Save(ms, FormatType.Docx);
        return ms.ToArray();
    }

    // Runs the mail merge on one document. The group is merged first without clearing fields,
    // otherwise the simple merge would remove the group fields before the group runs.
    public static void Merge(WordDocument document, int index)
    {
        document.MailMerge.ClearFields = false;
        var applicants = new List<Applicant>
        {
            new() { ApplicantNumber = "1", applicantsTitle = "Mr.", applicantsName = "राजेश कुमार",
                    applicantsCustomerAddresses = "१२ एम जी रोड, पुणे", guarantorAddress = "४५ पार्क स्ट्रीट, नागपुर",
                    appCollaterlCollateral_Address = "फ्लैट ४०२, ग्रीन हाइट्स, पुणे", appCollaterlnatureOfProperty = "आवासीय" },
            new() { ApplicantNumber = "2", applicantsTitle = "Mrs.", applicantsName = "सुनीता शर्मा",
                    applicantsCustomerAddresses = "७ लेक व्यू, भोपाल", guarantorAddress = "९ सिविल लाइंस, जयपुर",
                    appCollaterlCollateral_Address = "प्लॉट १८, सेक्टर ५, भोपाल", appCollaterlnatureOfProperty = "भूमि" },
            new() { ApplicantNumber = "3", applicantsTitle = "Dr.", applicantsName = "अनिल मेहता",
                    applicantsCustomerAddresses = "२१ रिंग रोड, सूरत", guarantorAddress = "३ स्टेशन रोड, वडोदरा",
                    appCollaterlCollateral_Address = "दुकान ६, सिटी मॉल, सूरत", appCollaterlnatureOfProperty = "वाणिज्यिक" },
        };
        document.MailMerge.ExecuteGroup(new MailMergeDataTable("Applicant", applicants));

        document.MailMerge.ClearFields = true;
        document.MailMerge.Execute(
            new[] { "lanNumber", "executionDate", "businessDate", "sourcingBranch", "PurposeofLoan", "totalAmount", "schemeType", "roiLabel", "appFinancialEmi", "emiStartDate", "websiteLink" },
            new[]
            {
                $"LAN-2025-{index + 1:000000}", "01 Apr 2025", "03 Apr 2025", "पुणे मुख्य शाखा",
                "गृह खरीद", "₹ 25,00,000", "होम लोन प्लस", "8.75% per annum",
                "₹ 22,060", "05 May 2025", "https://www.example-bank.in/loans"
            });
    }

    // Fields whose merged values are Hindi only.
    static readonly HashSet<string> HindiFields = new()
    {
        "sourcingBranch", "PurposeofLoan", "schemeType", "applicantsName", "applicantsCustomerAddresses",
        "guarantorAddress", "appCollaterlCollateral_Address", "appCollaterlnatureOfProperty"
    };

    // Merged text takes the formatting of its field, so a field that receives Hindi text uses a
    // Devanagari font. Values never mix Hindi and English in one field, because the Devanagari
    // font may not contain Latin letters.
    static IWTextRange Field(IWParagraph p, string name)
    {
        IWTextRange field = p.AppendField(name, FieldType.FieldMergeField);
        if (HindiFields.Contains(name))
        {
            field.CharacterFormat.FontName = "Mangal";
            field.CharacterFormat.FontNameBidi = "Mangal";
        }
        return field;
    }

    static void Group(IWSection s, string marker) => Field(s.AddParagraph(), marker);

    static void Heading(IWSection s, string english, string hindi)
    {
        IWParagraph p = s.AddParagraph();
        p.ApplyStyle(BuiltinStyle.Heading2);
        p.AppendText(english + " / ");
        AppendHindi(p, hindi);
    }

    static void Text(IWSection s, string english, string hindi)
    {
        IWParagraph p = s.AddParagraph();
        p.ParagraphFormat.AfterSpacing = 6;
        p.AppendText(english + " ");
        AppendHindi(p, hindi);
    }

    static void Table(IWSection s, string leftHeader, string rightHeader, params (string English, string Hindi, string Field)[] rows)
    {
        IWTable t = s.AddTable();
        t.ResetCells(rows.Length + 1, 2);
        t.TableFormat.Borders.BorderType = BorderStyle.Single;
        t[0, 0].AddParagraph().AppendText(leftHeader).CharacterFormat.Bold = true;
        t[0, 1].AddParagraph().AppendText(rightHeader).CharacterFormat.Bold = true;
        for (int c = 0; c < 2; c++) t[0, c].CellFormat.BackColor = Color.FromArgb(217, 226, 243);
        for (int r = 0; r < rows.Length; r++)
        {
            IWParagraph label = t[r + 1, 0].AddParagraph();
            label.AppendText(rows[r].English + " / ");
            AppendHindi(label, rows[r].Hindi);
            t[r + 1, 0].CellFormat.BackColor = Color.FromArgb(245, 245, 245);
            Field(t[r + 1, 1].AddParagraph(), rows[r].Field);
        }
        s.AddParagraph();
    }
}
