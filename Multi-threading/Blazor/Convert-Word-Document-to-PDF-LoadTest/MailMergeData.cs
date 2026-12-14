using Syncfusion.DocIO.DLS;

// Fills the merge fields of the sample documents: simple fields with Execute,
// and the repeating "Orders" region with ExecuteGroup.
public static class MailMergeData
{
    public class Order
    {
        public string OrderId { get; set; } = "";
        public string Item { get; set; } = "";
        public string Amount { get; set; } = "";
    }

    public const int OrderCount = 25;

    public static void Apply(WordDocument document)
    {
        // The region is merged first without clearing fields, otherwise the simple Execute
        // would remove the TableStart/TableEnd fields before the region runs.
        document.MailMerge.ClearFields = false;
        var orders = Enumerable.Range(1, OrderCount)
            .Select(i => new Order { OrderId = $"ORD-{1000 + i}", Item = i % 2 == 0 ? $"उत्पाद {i}" : $"Product {i}", Amount = (i * 149.5m).ToString("N2") })
            .ToList();
        document.MailMerge.ExecuteGroup(new MailMergeDataTable("Orders", orders));

        document.MailMerge.ClearFields = true;
        document.MailMerge.Execute(
            new[] { "CustomerName", "CompanyName", "ReportDate", "CustomerNameHindi" },
            new[] { "Asha Verma", "Contoso Industries", DateTime.Today.ToString("dd MMM yyyy"), "आशा वर्मा" });
    }
}
