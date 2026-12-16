using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

// Run on the files produced by the browser regression in a fresh directory.
// A missing fixture, a repaired-away part or a schema failure must fail CI.
if (args.Length == 0)
{
    Console.Error.WriteLine("Expected a fixture directory, optionally followed by Excel-saved copies.");
    return 2;
}

var names = new[] { "linked-2024", "rebound", "unchanged", "linked-2025", "cleared" };
names = [.. names, "formula-copy", "connections", "totals", "styled", "table", "table-cleared"];
names = [.. names, "shifted", "renamed", "empty", "table-shifted", "single-control", "hidden"];
names = [.. names, "timeline", "dynamic", "floating","percent"];
var paths = names.Select(name => Path.Combine(args[0], name + ".xlsx")).Concat(args.Skip(1));
var validator = new OpenXmlValidator(FileFormatVersions.Microsoft365);
var failed = false;
foreach (var path in paths)
{
    using var doc = SpreadsheetDocument.Open(path, false);
    var book = doc.WorkbookPart ?? throw new InvalidDataException("Missing workbook");
    var sheets = book.WorksheetParts.ToList();
    var pivots = sheets.SelectMany(sheet => sheet.PivotTableParts).ToList();
    var errors = validator.Validate(doc).ToList();
    var fixture = Path.GetFileNameWithoutExtension(path);
    bool SharesCache(int count) => pivots.Count == count && book.PivotTableCacheDefinitionParts.Count() == 1 &&
        pivots.All(part => part.PivotTableCacheDefinitionPart?.Uri == book.PivotTableCacheDefinitionParts.Single().Uri);
    var controls = sheets.SelectMany(sheet => sheet.SlicersParts).ToList();
    var linked = fixture switch {
      "dynamic" => SharesCache(1) && sheets.SelectMany(s => s.TableDefinitionParts).Count() == 1,
      "floating" => SharesCache(1) && controls.Count == 1 && sheets.Any(s => s.DrawingsPart?.ChartParts.Any() == true),
      "timeline" => pivots.Count == 0 && sheets.SelectMany(s=>s.TableDefinitionParts).Count()==2 && sheets.Any(s=>s.DrawingsPart?.ChartParts.Any()==true),
      "formula-copy" => SharesCache(2) && book.SlicerCacheParts.Count() == 0,
      "connections" or "empty" => SharesCache(2) && book.SlicerCacheParts.Count() == 2 && controls.Count == 2,
      "totals" or "percent" => SharesCache(1) && book.SlicerCacheParts.Count() == 0,
      "styled" => SharesCache(1) && book.SlicerCacheParts.Count() == 1 && controls.Count == 1,
      "table" or "table-cleared" or "table-shifted" or "hidden" or "single-control" => pivots.Count == 0 &&
        book.SlicerCacheParts.Count() == (fixture == "single-control" ? 1 : 2) && controls.Count == 1 &&
        sheets.SelectMany(s => s.TableDefinitionParts).Count() == 1,
      _ => SharesCache(2) &&
        book.SlicerCacheParts.Count() == 1 && sheets.Count(sheet => sheet.SlicersParts.Any()) == 2
    };
    Console.WriteLine($"{Path.GetFileName(path)} — schema errors {errors.Count}, native links {linked}");
    foreach (var error in errors.Take(10))
        Console.Error.WriteLine($"{error.Part?.Uri} {error.Path?.XPath} {error.Description}");
    failed |= !linked || errors.Count != 0;
}
return failed ? 1 : 0;
