using System.IO.Compression;
using OfficeOpenXml;

// EPPlus bug repro: NullReferenceException in GetStyleId after multiple InsertColumn calls.
//
// BACKGROUND
// ----------
// When a worksheet has <col> elements that span a *range* of columns
// (e.g. <col min="16" max="19" .../> — as Excel itself produces), multiple
// staggered InsertColumn calls cause EPPlus to split those ranges repeatedly.
// After splitting, certain column positions end up with null internal style
// metadata, so any subsequent write to a cell in that column throws
// NullReferenceException inside ExcelWorksheet.GetStyleId.
//
// The affected position in this repro is column 20. It was originally
// column 18 inside the <col min="16" max="19"> range. After three inserts
// (at cols 14, 18, and 21) that range is split twice, leaving col 20's
// internal entry null.
//
// WORKAROUND
// ----------
// Call InsertColumn(col, 1) + DeleteColumn(col) on the affected column
// before writing to it. This forces EPPlus to recreate the column's
// internal entry so GetStyleId can resolve it.
//
// CONFIRMED ON: EPPlus 8.5.4 / .NET 10

ExcelPackage.License.SetNonCommercialPersonal("BugRepro");

const int STATUS_COUNT = 1; // number of dynamic columns inserted per group

// Three InsertColumn calls at staggered positions (mirrors a production report
// that inserts columns dynamically based on a runtime collection size).
int quantityInsertCol   = 14;
int weightInsertCol     = quantityInsertCol + STATUS_COUNT + 3;  // 18
int thirdInsertCol   = weightInsertCol   + STATUS_COUNT + 2;  // 21

// Column 20 is the affected position: it lands immediately before the third
// InsertColumn (at 21) and was part of the <col min="16" max="19"> range.
int affectedCol = weightInsertCol   + STATUS_COUNT + 1;  // 20

Console.WriteLine("=== EPPlus InsertColumn / GetStyleId NullReferenceException ===");
Console.WriteLine($"EPPlus 8.5.4  |  STATUS_COUNT={STATUS_COUNT}");
Console.WriteLine($"InsertColumn at cols : {quantityInsertCol}, {weightInsertCol}, {thirdInsertCol}");
Console.WriteLine($"Affected col         : {affectedCol}");
Console.WriteLine();

// A — Control: blank worksheet, no merged <col> ranges → no exception.
Run("A — Blank worksheet (control — no exception expected)",
    MakeBlankWorksheet, applyWorkaround: false,
    quantityInsertCol, weightInsertCol, thirdInsertCol, affectedCol);

Console.WriteLine();

// B — Self-contained repro: merged <col> ranges injected via XML, no real template needed.
Run("B — Merged <col> ranges (self-contained repro), no workaround",
    MakeWorksheetWithMergedColRanges, applyWorkaround: false,
    quantityInsertCol, weightInsertCol, thirdInsertCol, affectedCol);
Console.WriteLine();
Run("B — Merged <col> ranges (self-contained repro), with workaround",
    MakeWorksheetWithMergedColRanges, applyWorkaround: true,
    quantityInsertCol, weightInsertCol, thirdInsertCol, affectedCol);

// ---- worksheet factories ----

static ExcelWorksheet MakeBlankWorksheet()
{
    var pkg = new ExcelPackage();
    pkg.Workbook.Worksheets.Add("Sheet1");
    return pkg.Workbook.Worksheets[0];
}

// Creates a worksheet whose <col> XML contains merged column ranges — exactly
// what Excel produces and EPPlus does not write on its own. The merge is what
// triggers the bug: EPPlus must split a single <col min="16" max="19"> entry
// twice (once at InsertColumn(18) and again at InsertColumn(21)), and after
// those splits col 20 ends up with a null internal style entry.
static ExcelWorksheet MakeWorksheetWithMergedColRanges()
{
    // 1. Save a blank worksheet to get a valid xlsx structure.
    byte[] baseBytes;
    using (var pkg = new ExcelPackage())
    {
        pkg.Workbook.Worksheets.Add("Sheet1");
        baseBytes = pkg.GetAsByteArray();
    }

    // 2. Patch sheet1.xml to inject merged <col> ranges before <sheetData>.
    //    The range <col min="16" max="19"> is the trigger for this bug.
    const string mergedCols =
        "<cols>" +
        "<col min=\"14\" max=\"14\" width=\"10\" customWidth=\"1\"/>" +
        "<col min=\"15\" max=\"15\" width=\"15\" customWidth=\"1\"/>" +
        "<col min=\"16\" max=\"19\" width=\"18\" customWidth=\"1\"/>" +   // ← triggers the bug
        "<col min=\"20\" max=\"21\" width=\"14\" customWidth=\"1\"/>" +
        "<col min=\"22\" max=\"22\" width=\"14\" customWidth=\"1\"/>" +
        "<col min=\"23\" max=\"23\" width=\"36\" customWidth=\"1\"/>" +
        "<col min=\"24\" max=\"26\" width=\"26\" customWidth=\"1\"/>" +
        "</cols>";

    byte[] patchedBytes;
    using (var inMs  = new MemoryStream(baseBytes))
    using (var outMs = new MemoryStream())
    {
        using (var inZip  = new ZipArchive(inMs,  ZipArchiveMode.Read))
        using (var outZip = new ZipArchive(outMs, ZipArchiveMode.Create))
        {
            foreach (var entry in inZip.Entries)
            {
                using var reader  = new StreamReader(entry.Open());
                var content = reader.ReadToEnd();

                if (entry.FullName.EndsWith("sheet1.xml"))
                    content = content.Replace("<sheetData", mergedCols + "<sheetData");

                var outEntry = outZip.CreateEntry(entry.FullName);
                using var writer = new StreamWriter(outEntry.Open());
                writer.Write(content);
            }
        }
        patchedBytes = outMs.ToArray();
    }

    // 3. Reload the patched bytes — same code path EPPlus uses for a real template.
    var reloaded = new ExcelPackage(new MemoryStream(patchedBytes));
    return reloaded.Workbook.Worksheets[0];
}

// ---- test runner ----

static void Run(string label, Func<ExcelWorksheet> makeWs, bool applyWorkaround,
    int quantityInsertCol, int weightInsertCol, int thirdInsertCol, int affectedCol)
{
    Console.WriteLine($"[{label}]");
    var ws = makeWs();

    ws.InsertColumn(quantityInsertCol, STATUS_COUNT);
    ws.InsertColumn(weightInsertCol,   STATUS_COUNT);
    ws.InsertColumn(thirdInsertCol, STATUS_COUNT);

    if (applyWorkaround)
    {
        ws.InsertColumn(affectedCol, 1);
        ws.DeleteColumn(affectedCol);
    }

    TryWrite(ws, 4, affectedCol, "test value");
}

static void TryWrite(ExcelWorksheet ws, int row, int col, object value)
{
    try
    {
        ws.Cells[row, col].Value = value;
        Console.WriteLine($"  col {col}: OK");
    }
    catch (NullReferenceException ex)
    {
        string site = ex.StackTrace?.Split('\n').FirstOrDefault()?.Trim() ?? "";
        Console.WriteLine($"  col {col}: NullReferenceException @ {site}");
    }
}
