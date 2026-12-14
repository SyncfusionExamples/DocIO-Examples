using Syncfusion.DocIO;
using Syncfusion.DocIO.DLS;
using Syncfusion.Drawing;
using System.IO.Compression;

/// <summary>
/// Builds 10 different, content-heavy "real world" Word documents (reports, contracts,
/// manuals, catalogs ...). Every document mixes many layout features that make PDF
/// conversion expensive: large and nested tables, merged cells, many images, multi-column
/// sections, text boxes, shapes, footnotes, fields, headers/footers, TOC and mixed fonts.
/// </summary>
public static class ComplexDocumentFactory
{
    record Profile(string Name, string Title, int Chapters, int ParagraphsPerChapter, int TableRows, int TableCols,
                   int ImagesPerChapter, bool NestedTables, bool Columns, bool TextBoxes, bool Shapes, bool Footnotes, string Font);

    static readonly Profile[] Profiles =
    {
        new("01_AnnualFinancialReport", "Annual Financial Report", 12, 14, 45, 9, 2, true,  false, true,  true,  true,  "Times New Roman"),
        new("02_LegalServiceAgreement",  "Master Service Agreement", 14, 20, 12, 5, 0, false, false, false, false, true,  "Calibri"),
        new("03_ProductCatalog",         "Industrial Product Catalog", 10, 8, 30, 7, 6, true,  true,  true,  true,  false, "Arial"),
        new("04_TechnicalManual",        "Technical Operations Manual", 12, 16, 20, 6, 4, true,  false, true,  true,  true,  "Cambria"),
        new("05_ResearchPaper",          "Clinical Research Compendium", 10, 18, 25, 8, 3, false, true,  false, true,  true,  "Georgia"),
        new("06_InsurancePolicy",        "Comprehensive Insurance Policy", 12, 15, 40, 6, 1, true,  false, false, false, true,  "Verdana"),
        new("07_SalesProposal",          "Enterprise Sales Proposal", 8, 10, 22, 6, 7, true,  true,  true,  true,  true,  "Segoe UI"),
        new("08_AuditChecklist",         "Compliance Audit Workbook", 10, 6, 60, 10, 1, true,  false, true,  false, true,  "Tahoma"),
        new("09_Newsletter",             "Quarterly Community Newsletter", 8, 12, 10, 4, 8, false, true,  true,  true,  true,  "Trebuchet MS"),
        new("10_ProjectPlan",            "Program Delivery Plan", 10, 12, 50, 12, 3, true,  false, true,  true,  true,  "Calibri"),
    };

    static readonly string[] Lorem =
    {
        "The organisation continues to invest in resilient operations, balancing short-term profitability with long-term stakeholder value across all regions and business units.",
        "In accordance with the provisions set out in this section, each party shall exercise reasonable care and diligence, and shall notify the other party promptly of any material change in circumstances.",
        "Performance indicators were measured against the baseline established in the previous period; variances above the agreed tolerance are explained in the supporting schedules and appendices.",
        "Operators must verify that all safety interlocks are engaged before commissioning, and record the inspection results in the maintenance log together with the date, time and responsible engineer.",
        "Preliminary results indicate a statistically significant improvement in the treatment cohort (p < 0.05), although further longitudinal analysis is required to confirm the durability of the effect.",
    };

    // Hindi (Devanagari) text: conjuncts and matras need complex-script shaping when rendered to PDF.
    static readonly string[] Hindi =
    {
        "संगठन सभी क्षेत्रों और व्यावसायिक इकाइयों में अल्पकालिक लाभप्रदता और दीर्घकालिक हितधारक मूल्य के बीच संतुलन बनाते हुए लचीले संचालन में निवेश करना जारी रखता है।",
        "इस खंड में निर्धारित प्रावधानों के अनुसार, प्रत्येक पक्ष उचित सावधानी और परिश्रम से कार्य करेगा और परिस्थितियों में किसी भी महत्वपूर्ण परिवर्तन की सूचना दूसरे पक्ष को तुरंत देगा।",
        "प्रदर्शन संकेतकों को पिछली अवधि में स्थापित आधार रेखा के विरुद्ध मापा गया; सहमत सीमा से अधिक भिन्नताओं की व्याख्या सहायक अनुसूचियों और परिशिष्टों में दी गई है।",
        "संचालकों को कमीशनिंग से पहले यह सत्यापित करना होगा कि सभी सुरक्षा इंटरलॉक सक्रिय हैं, और निरीक्षण के परिणाम दिनांक, समय तथा उत्तरदायी अभियंता के साथ रखरखाव पंजिका में दर्ज करने होंगे।",
        "प्रारंभिक परिणाम उपचार समूह में सांख्यिकीय रूप से महत्वपूर्ण सुधार दर्शाते हैं, हालांकि प्रभाव की स्थायित्व की पुष्टि के लिए आगे दीर्घकालिक विश्लेषण आवश्यक है।",
    };

    static readonly string[] HindiTopics = { "परिचालन अवलोकन", "जोखिम और अनुपालन", "वित्तीय स्थिति", "सेवा स्तर", "सुरक्षा प्रक्रियाएँ" };

    static IWTextRange AppendHindi(IWParagraph para, string text, float? size = null)
    {
        IWTextRange r = para.AppendText(text);
        r.CharacterFormat.FontName = "Mangal";
        r.CharacterFormat.FontNameBidi = "Mangal";
        if (size.HasValue) { r.CharacterFormat.FontSize = size.Value; r.CharacterFormat.FontSizeBidi = size.Value; }
        return r;
    }

    public static void GenerateAll(string folder)
    {
        Directory.CreateDirectory(folder);
        int seed = 1;
        foreach (var p in Profiles)
        {
            using WordDocument doc = Build(p, seed++);
            string path = Path.Combine(folder, p.Name + ".docx");
            using FileStream fs = new(path, FileMode.Create);
            doc.Save(fs, FormatType.Docx);
            Console.WriteLine($"{p.Name}.docx  {new FileInfo(path).Length / 1024} KB");
        }
    }

    static WordDocument Build(Profile p, int seed)
    {
        var rnd = new Random(seed);
        var doc = new WordDocument();
        doc.EnsureMinimal();
        doc.BuiltinDocumentProperties.Title = p.Title;
        var normal = doc.Styles.FindByName("Normal") as WParagraphStyle;
        if (normal != null) { normal.CharacterFormat.FontName = p.Font; normal.CharacterFormat.FontSize = 10.5f; }

        // Cover page
        IWSection cover = doc.LastSection;
        cover.PageSetup.Margins.All = 54;
        AddHeaderFooter(cover, p);
        IWParagraph t = cover.AddParagraph();
        t.ParagraphFormat.HorizontalAlignment = HorizontalAlignment.Center;
        t.ParagraphFormat.BeforeSpacing = 160;
        IWTextRange tr = t.AppendText(p.Title);
        tr.CharacterFormat.FontSize = 34; tr.CharacterFormat.Bold = true; tr.CharacterFormat.TextColor = Color.FromArgb(31, 78, 121);
        IWParagraph hi = cover.AddParagraph();
        hi.ParagraphFormat.HorizontalAlignment = HorizontalAlignment.Center;
        AppendHindi(hi, "वार्षिक रिपोर्ट एवं परिचालन दस्तावेज़", 20).CharacterFormat.Bold = true;
        cover.AddParagraph().AppendPicture(MakePng(700, 300, seed * 100));
        AddMailMergeBlock(cover);
        IWParagraph toc = cover.AddParagraph();
        toc.AppendText("Table of Contents").CharacterFormat.Bold = true;
        cover.AddParagraph().AppendTOC(1, 2);

        for (int c = 1; c <= p.Chapters; c++)
        {
            IWSection s = doc.AddSection();
            s.BreakCode = SectionBreakCode.NewPage;
            s.PageSetup.Margins.All = 54;
            if (c % 4 == 0) { s.PageSetup.Orientation = PageOrientation.Landscape; }
            AddHeaderFooter(s, p);

            IWParagraph h = s.AddParagraph();
            h.ApplyStyle(BuiltinStyle.Heading1);
            h.AppendText($"Chapter {c}: {Topic(rnd)} / ");
            AppendHindi(h, $"अध्याय {c}: {HindiTopics[rnd.Next(HindiTopics.Length)]}");

            if (p.Columns && c % 2 == 0)
                s.AddColumn(s.PageSetup.ClientWidth / 2 - 10, 20);

            for (int i = 0; i < p.ParagraphsPerChapter; i++)
            {
                IWParagraph para = s.AddParagraph();
                para.ParagraphFormat.AfterSpacing = 6;
                para.ParagraphFormat.HorizontalAlignment = HorizontalAlignment.Justify;
                if (i % 5 == 0) { var sub = s.AddParagraph(); sub.ApplyStyle(BuiltinStyle.Heading2); sub.AppendText($"{c}.{i / 5 + 1} {Topic(rnd)}"); }
                for (int k = 0; k < 4; k++)
                {
                    IWTextRange r = rnd.Next(3) == 0
                        ? AppendHindi(para, Hindi[rnd.Next(Hindi.Length)] + " ")
                        : para.AppendText(Lorem[rnd.Next(Lorem.Length)] + " ");
                    if (rnd.Next(7) == 0) r.CharacterFormat.Bold = true;
                    if (rnd.Next(9) == 0) r.CharacterFormat.Italic = true;
                    if (rnd.Next(13) == 0) r.CharacterFormat.TextBackgroundColor = Color.FromArgb(255, 242, 204);
                    if (rnd.Next(11) == 0) r.CharacterFormat.FontName = "Courier New";
                }
                if (p.Footnotes && i % 3 == 0)
                {
                    WFootnote fn = para.AppendFootnote(FootnoteType.Footnote);
                    fn.TextBody.AddParagraph().AppendText("See supporting schedule and referenced regulatory guidance for details. " + Lorem[rnd.Next(Lorem.Length)]);
                }
                if (i % 4 == 0)
                {
                    IWParagraph li = s.AddParagraph();
                    li.ListFormat.ApplyDefBulletStyle();
                    li.AppendText("Key action: " + Lorem[rnd.Next(Lorem.Length)]);
                    AppendHindi(li, " मुख्य कार्य: " + Hindi[rnd.Next(Hindi.Length)]);
                }
                if (p.Shapes && i == 2)
                {
                    Shape sh = s.AddParagraph().AppendShape(AutoShapeType.RoundedRectangle, 300, 60);
                    sh.FillFormat.Color = Color.FromArgb(221, 235, 247);
                    sh.TextBody.AddParagraph().AppendText("Highlight: " + Lorem[rnd.Next(Lorem.Length)]);
                }
                if (p.TextBoxes && i == 4)
                {
                    WTextBox tb = (WTextBox)s.AddParagraph().AppendTextBox(260, 90);
                    tb.TextBoxFormat.FillColor = Color.FromArgb(255, 249, 230);
                    tb.TextBoxBody.AddParagraph().AppendText("Side note: " + Lorem[rnd.Next(Lorem.Length)]);
                }
                if (i == 6) AddTable(s, p, rnd, c);
                if (p.ImagesPerChapter > 0 && i % Math.Max(2, p.ParagraphsPerChapter / p.ImagesPerChapter) == 1)
                {
                    IWPicture pic = s.AddParagraph().AppendPicture(MakePng(480, 270, seed * 1000 + c * 10 + i));
                    pic.Width = 320; pic.Height = 180;
                }
            }
        }
        return doc;
    }

    // Mail merge template: simple merge fields plus a repeating table region ("Orders").
    // The values are filled in by MailMergeData.Apply just before the PDF conversion.
    static void AddMailMergeBlock(IWSection s)
    {
        IWParagraph p = s.AddParagraph();
        p.AppendText("Prepared for: ");
        p.AppendField("CustomerName", FieldType.FieldMergeField);
        p.AppendText("   Company: ");
        p.AppendField("CompanyName", FieldType.FieldMergeField);
        p.AppendText("   Date: ");
        p.AppendField("ReportDate", FieldType.FieldMergeField);

        IWParagraph hp = s.AddParagraph();
        AppendHindi(hp, "ग्राहक का नाम: ");
        IWField hindiField = hp.AppendField("CustomerNameHindi", FieldType.FieldMergeField);
        hindiField.CharacterFormat.FontName = "Mangal";
        hindiField.CharacterFormat.FontNameBidi = "Mangal";

        IWTable t = s.AddTable();
        t.ResetCells(2, 3);
        t.TableFormat.Borders.BorderType = BorderStyle.Single;
        t[0, 0].AddParagraph().AppendText("Order Id").CharacterFormat.Bold = true;
        t[0, 1].AddParagraph().AppendText("Item").CharacterFormat.Bold = true;
        t[0, 2].AddParagraph().AppendText("Amount").CharacterFormat.Bold = true;
        // The row between TableStart and TableEnd is repeated once per record.
        IWParagraph c0 = t[1, 0].AddParagraph();
        c0.AppendField("TableStart:Orders", FieldType.FieldMergeField);
        c0.AppendField("OrderId", FieldType.FieldMergeField);
        t[1, 1].AddParagraph().AppendField("Item", FieldType.FieldMergeField);
        IWParagraph c2 = t[1, 2].AddParagraph();
        c2.AppendField("Amount", FieldType.FieldMergeField);
        c2.AppendField("TableEnd:Orders", FieldType.FieldMergeField);
    }

    static void AddTable(IWSection s, Profile p, Random rnd, int chapter)
    {
        IWTable table = s.AddTable();
        table.ResetCells(p.TableRows, p.TableCols);
        table.TableFormat.Borders.BorderType = BorderStyle.Single;
        table.TableFormat.IsAutoResized = true;
        for (int r = 0; r < p.TableRows; r++)
        {
            for (int c = 0; c < p.TableCols; c++)
            {
                WTableCell cell = table[r, c];
                cell.CellFormat.Paddings.All = 3;
                if (r == 0) cell.CellFormat.BackColor = Color.FromArgb(31, 78, 121);
                else if (r % 2 == 0) cell.CellFormat.BackColor = Color.FromArgb(242, 242, 242);
                IWParagraph cp = cell.AddParagraph();
                IWTextRange tr = r > 0 && c == 1
                    ? AppendHindi(cp, "मद का विवरण: " + HindiTopics[rnd.Next(HindiTopics.Length)])
                    : r == 0 && c == 0 ? AppendHindi(cp, "कॉलम 1")
                    : cp.AppendText(r == 0 ? $"Column {c + 1}" : $"{(rnd.Next(100000) / 100.0):N2} " + (c == 0 ? "Item description text" : ""));
                tr.CharacterFormat.FontSize = 8.5f;
                if (r == 0) { tr.CharacterFormat.Bold = true; tr.CharacterFormat.TextColor = Color.White; }
                if (p.NestedTables && r > 0 && r % 10 == 5 && c == p.TableCols - 1)
                {
                    IWTable inner = cell.AddTable();
                    inner.ResetCells(3, 3);
                    for (int ir = 0; ir < 3; ir++) for (int ic = 0; ic < 3; ic++)
                        inner[ir, ic].AddParagraph().AppendText($"n{ir}{ic}").CharacterFormat.FontSize = 7;
                }
            }
            if (r > 0 && r % 12 == 0) table.ApplyHorizontalMerge(r, 1, p.TableCols - 1);
        }
        if (p.TableRows > 6) table.ApplyVerticalMerge(0, 2, 5);
        table.Rows[0].IsHeader = true;
    }

    static void AddHeaderFooter(IWSection s, Profile p)
    {
        IWParagraph hp = s.HeadersFooters.Header.AddParagraph();
        hp.AppendText(p.Title + " - Confidential").CharacterFormat.FontSize = 8;
        hp.ParagraphFormat.Borders.Bottom.BorderType = BorderStyle.Single;
        IWParagraph fp = s.HeadersFooters.Footer.AddParagraph();
        fp.ParagraphFormat.HorizontalAlignment = HorizontalAlignment.Right;
        fp.AppendText("Page ");
        fp.AppendField("PageNum", FieldType.FieldPage);
        fp.AppendText(" of ");
        fp.AppendField("Pages", FieldType.FieldNumPages);
    }

    static string Topic(Random r) => new[] { "Operational Overview", "Risk and Compliance", "Financial Position", "Service Levels",
        "Safety Procedures", "Quality Assurance", "Market Analysis", "Governance", "Implementation Roadmap", "Appendix Data" }[r.Next(10)];

    // Minimal PNG encoder: noisy gradient so images do not compress away (like real photos/charts).
    static byte[] MakePng(int w, int h, int seed)
    {
        var rnd = new Random(seed);
        byte[] raw = new byte[(w * 3 + 1) * h];
        int pos = 0;
        for (int y = 0; y < h; y++)
        {
            raw[pos++] = 0;
            for (int x = 0; x < w; x++)
            {
                raw[pos++] = (byte)(x * 255 / w + rnd.Next(40));
                raw[pos++] = (byte)(y * 255 / h + rnd.Next(40));
                raw[pos++] = (byte)(((x + y) * 255 / (w + h)) + rnd.Next(40));
            }
        }
        using var ms = new MemoryStream();
        ms.Write(new byte[] { 137, 80, 78, 71, 13, 10, 26, 10 });
        var ihdr = new byte[13];
        WriteBE(ihdr, 0, w); WriteBE(ihdr, 4, h); ihdr[8] = 8; ihdr[9] = 2;
        Chunk(ms, "IHDR", ihdr);
        using var z = new MemoryStream();
        using (var zs = new ZLibStream(z, CompressionLevel.Fastest, true)) zs.Write(raw);
        Chunk(ms, "IDAT", z.ToArray());
        Chunk(ms, "IEND", Array.Empty<byte>());
        return ms.ToArray();
    }

    static void WriteBE(byte[] b, int o, int v) { b[o] = (byte)(v >> 24); b[o + 1] = (byte)(v >> 16); b[o + 2] = (byte)(v >> 8); b[o + 3] = (byte)v; }

    static void Chunk(Stream s, string type, byte[] data)
    {
        var len = new byte[4]; WriteBE(len, 0, data.Length); s.Write(len);
        var td = new byte[4 + data.Length];
        for (int i = 0; i < 4; i++) td[i] = (byte)type[i];
        data.CopyTo(td, 4);
        s.Write(td);
        uint crc = 0xFFFFFFFF;
        foreach (byte b in td) { crc ^= b; for (int k = 0; k < 8; k++) crc = (crc & 1) != 0 ? (crc >> 1) ^ 0xEDB88320 : crc >> 1; }
        var c = new byte[4]; WriteBE(c, 0, (int)~crc); s.Write(c);
    }
}
