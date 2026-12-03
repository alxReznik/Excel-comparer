using ClosedXML.Excel;

// File 1 = the required (target) state.
// File 2 = the current state.
// The result file lists what must be changed in file 2 so it becomes identical to file 1.
//
// Usage: <file1.xlsx> <file2.xlsx> [result.xlsx]
if (args.Length < 2 || args.Length > 3)
{
    Console.WriteLine("Usage: <file1.xlsx> <file2.xlsx> [result.xlsx]");
    return 1;
}

var outputPath = args.Length == 3
    ? args[2]
    : Path.Combine(Path.GetDirectoryName(Path.GetFullPath(args[0]))!, "comparison_result.xlsx");

foreach (var path in args.Take(2))
{
    if (!File.Exists(path))
    {
        Console.WriteLine($"File not found: {path}");
        return 1;
    }
}

// Reads the first 2 columns of the first sheet. Completely empty rows are skipped.
// Num is the original Excel row number.
List<(int Num, string A, string B)> ReadRows(string path)
{
    using var workbook = new XLWorkbook(path);
    var sheet = workbook.Worksheet(1);
    var lastRow = sheet.LastRowUsed()?.RowNumber() ?? 0;
    var rows = new List<(int, string, string)>();
    for (int r = 1; r <= lastRow; r++)
    {
        var a = sheet.Cell(r, 1).GetFormattedString().Trim();
        var b = sheet.Cell(r, 2).GetFormattedString().Trim();
        if (a.Length == 0 && b.Length == 0)
            continue;
        rows.Add((r, a, b));
    }
    return rows;
}

// Returns the next unused index from the queue registered under key, or -1.
int TakeUnused(Dictionary<string, Queue<int>> index, string key, bool[] used)
{
    if (key.Length == 0 || !index.TryGetValue(key, out var q))
        return -1;
    while (q.Count > 0)
    {
        int j = q.Dequeue();
        if (!used[j])
            return j;
    }
    return -1;
}

var rows1 = ReadRows(args[0]); // required
var rows2 = ReadRows(args[1]); // current

var used2 = new bool[rows2.Count];
var match1 = new int[rows1.Count]; // index in rows2 of the matching row, or -1
var exact1 = new bool[rows1.Count];
Array.Fill(match1, -1);

// Step 1: exact matches (both columns equal, any position).
// A queue per row content makes duplicates match one-to-one.
var exactIndex = new Dictionary<(string, string), Queue<int>>();
for (int j = 0; j < rows2.Count; j++)
{
    var key = (rows2[j].A, rows2[j].B);
    if (!exactIndex.TryGetValue(key, out var q))
        exactIndex[key] = q = new Queue<int>();
    q.Enqueue(j);
}

for (int i = 0; i < rows1.Count; i++)
{
    if (exactIndex.TryGetValue((rows1[i].A, rows1[i].B), out var q) && q.Count > 0)
    {
        int j = q.Dequeue();
        match1[i] = j;
        exact1[i] = true;
        used2[j] = true;
    }
}

// Step 2: for the remaining rows, look for a "similar" row in file 2 (same column 1,
// or else same column 2). Such a pair is reported as a CHANGE instead of ADD + REMOVE.
var byA = new Dictionary<string, Queue<int>>();
var byB = new Dictionary<string, Queue<int>>();
for (int j = 0; j < rows2.Count; j++)
{
    if (used2[j]) continue;
    if (!byA.TryGetValue(rows2[j].A, out var qa)) byA[rows2[j].A] = qa = new Queue<int>();
    qa.Enqueue(j);
    if (!byB.TryGetValue(rows2[j].B, out var qb)) byB[rows2[j].B] = qb = new Queue<int>();
    qb.Enqueue(j);
}

for (int i = 0; i < rows1.Count; i++)
{
    if (match1[i] != -1) continue;
    int j = TakeUnused(byA, rows1[i].A, used2);
    if (j == -1) j = TakeUnused(byB, rows1[i].B, used2);
    if (j != -1)
    {
        match1[i] = j;
        used2[j] = true;
    }
}

// Step 3: build the list of lines for the result.
var lines = new List<(string Action, string Instruction,
    int? R1, string A1, string B1, int? R2, string A2, string B2)>();

for (int i = 0; i < rows1.Count; i++)
{
    var r1 = rows1[i];
    if (exact1[i])
    {
        var r2 = rows2[match1[i]];
        lines.Add(("OK", "", r1.Num, r1.A, r1.B, r2.Num, r2.A, r2.B));
    }
    else if (match1[i] != -1)
    {
        var r2 = rows2[match1[i]];
        var parts = new List<string>();
        if (r1.A != r2.A) parts.Add($"Column 1: change '{r2.A}' to '{r1.A}'");
        if (r1.B != r2.B) parts.Add($"Column 2: change '{r2.B}' to '{r1.B}'");
        lines.Add(("CHANGE", $"In file 2 row {r2.Num} - " + string.Join("; ", parts),
            r1.Num, r1.A, r1.B, r2.Num, r2.A, r2.B));
    }
    else
    {
        lines.Add(("ADD", $"Add a row to file 2: '{r1.A}' | '{r1.B}'",
            r1.Num, r1.A, r1.B, null, "", ""));
    }
}

for (int j = 0; j < rows2.Count; j++)
{
    if (used2[j]) continue;
    var r2 = rows2[j];
    lines.Add(("REMOVE", $"Delete row {r2.Num} from file 2",
        null, "", "", r2.Num, r2.A, r2.B));
}

// Step 4: write the result workbook.
using var result = new XLWorkbook();
var ws = result.Worksheets.Add("Changes for file 2");

string[] headers =
{
    "Action", "What to do in file 2",
    "File 1 row", "File 1 - Column 1", "File 1 - Column 2",
    "File 2 row", "File 2 - Column 1", "File 2 - Column 2"
};
for (int c = 0; c < headers.Length; c++)
    ws.Cell(1, c + 1).Value = headers[c];
var header = ws.Range(1, 1, 1, headers.Length);
header.Style.Font.Bold = true;
header.Style.Fill.BackgroundColor = XLColor.LightGray;

var addColor = XLColor.LightGreen;
var removeColor = XLColor.LightSalmon;
var changeRowColor = XLColor.LightYellow;
var changeCellColor = XLColor.Orange;

int xr = 2;
int ok = 0, change = 0, add = 0, remove = 0;
foreach (var l in lines)
{
    ws.Cell(xr, 1).Value = l.Action;
    ws.Cell(xr, 2).Value = l.Instruction;
    if (l.R1 is int n1)
    {
        ws.Cell(xr, 3).Value = n1;
        ws.Cell(xr, 4).Value = l.A1;
        ws.Cell(xr, 5).Value = l.B1;
    }
    if (l.R2 is int n2)
    {
        ws.Cell(xr, 6).Value = n2;
        ws.Cell(xr, 7).Value = l.A2;
        ws.Cell(xr, 8).Value = l.B2;
    }

    var row = ws.Range(xr, 1, xr, headers.Length);
    switch (l.Action)
    {
        case "ADD":
            add++;
            row.Style.Fill.BackgroundColor = addColor;
            break;
        case "REMOVE":
            remove++;
            row.Style.Fill.BackgroundColor = removeColor;
            break;
        case "CHANGE":
            change++;
            row.Style.Fill.BackgroundColor = changeRowColor;
            if (l.A1 != l.A2)
            {
                ws.Cell(xr, 4).Style.Fill.BackgroundColor = changeCellColor;
                ws.Cell(xr, 7).Style.Fill.BackgroundColor = changeCellColor;
            }
            if (l.B1 != l.B2)
            {
                ws.Cell(xr, 5).Style.Fill.BackgroundColor = changeCellColor;
                ws.Cell(xr, 8).Style.Fill.BackgroundColor = changeCellColor;
            }
            break;
        default:
            ok++;
            break;
    }
    xr++;
}

// Legend
xr += 2;
ws.Cell(xr, 1).Value = "Legend";
ws.Cell(xr, 1).Style.Font.Bold = true;
ws.Cell(xr + 1, 1).Value = "ADD";
ws.Cell(xr + 1, 1).Style.Fill.BackgroundColor = addColor;
ws.Cell(xr + 1, 2).Value = "Row exists in file 1 but not in file 2 - add it to file 2";
ws.Cell(xr + 2, 1).Value = "CHANGE";
ws.Cell(xr + 2, 1).Style.Fill.BackgroundColor = changeCellColor;
ws.Cell(xr + 2, 2).Value = "Similar row exists in file 2 - edit the orange cells in file 2";
ws.Cell(xr + 3, 1).Value = "REMOVE";
ws.Cell(xr + 3, 1).Style.Fill.BackgroundColor = removeColor;
ws.Cell(xr + 3, 2).Value = "Row exists in file 2 but not in file 1 - delete it from file 2";
ws.Cell(xr + 4, 1).Value = "OK";
ws.Cell(xr + 4, 2).Value = "Row already exists in file 2 - nothing to do";

ws.Columns().AdjustToContents();
ws.SheetView.FreezeRows(1);
ws.Range(1, 1, lines.Count + 1, headers.Length).SetAutoFilter();

try
{
    result.SaveAs(outputPath);
}
catch (IOException ex)
{
    Console.WriteLine($"Could not save result file (is it open in Excel?): {ex.Message}");
    return 1;
}

// Console report
Console.WriteLine($"File 1 (required): {args[0]} ({rows1.Count} rows)");
Console.WriteLine($"File 2 (current) : {args[1]} ({rows2.Count} rows)");
Console.WriteLine(new string('-', 60));
foreach (var l in lines.Where(l => l.Action != "OK"))
    Console.WriteLine($"{l.Action,-7} {l.Instruction}");
if (add + change + remove == 0)
    Console.WriteLine("File 2 already matches file 1.");
Console.WriteLine(new string('-', 60));
Console.WriteLine($"OK (no action): {ok}");
Console.WriteLine($"To CHANGE     : {change}");
Console.WriteLine($"To ADD        : {add}");
Console.WriteLine($"To REMOVE     : {remove}");
Console.WriteLine($"Result saved to: {Path.GetFullPath(outputPath)}");

return add + change + remove == 0 ? 0 : 2;
