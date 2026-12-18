using System.Xml.Linq;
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
names = [.. names, "timeline-again", "members", "members-again", "grouped", "calendar", "subtotal-field"];
names = [.. names, .. new[] { "hidden","filter","inline","empty","populated","btn","check","spark","prop","table","visibility","getpivot","threed" }.Select(n => "office-" + n)];
names = [.. names, "office-mixed", "office-combined", "office-array-picture"];
names = [.. names, .. new[] {"references","nested","groups","iterations","dates","external","span"}.Select(n => "engine-" + n)];
names = [.. names,"compact","dependent","rank","running","runningPct","parentRowPct","parentColumnPct","index","changePct","yoy","hierarchy","numeric-slicer","mixed-calendar","open-calendar","chart-actions","model-snapshot","model-composite","office-model"];
names = [.. names, "design-connector", "design-paragraphs", "design-hierarchy", "design-advanced", "design-diagram", "design-diagram-edited", "design-plots", "design-edited", "design-layout", "design-format", "design-picture"];
names = [.. names, "data-sparse", "data-threads", "data-grants", "data-validation", "data-query","data-steps"];
names = [.. names, "guard-properties", "guard-shrink", "guard-validation2", "guard-wblock", "xml-extensions", "xml-reopened"];
names = [.. names, "calculation-untouched", "calculation-edited"];
string[] boundaries = ["01-numeric", "02-types", "03-refs", "04-parse", "05-indirect", "06-1904"];
foreach (var group in boundaries) names = [.. names, $"boundary-{group}-initial", $"boundary-{group}-changed"];
var dynamicCases = new Dictionary<string,int> {
    ["01-chain"] = 18,
    ["02-blank"] = 22,
    ["03-dates"] = 19,
    ["04-mac"] = 17,
    ["05-agg"] = 4,
    ["05-chain"] = 4,
    ["05-control"] = 5,
    ["05-offset"] = 4,
    ["05-pointer"] = 4,
    ["05-sums"] = 4,
    ["06-lookup"] = 20,
    ["07-errors"] = 25,
    ["08-filter"] = 19,
    ["09-calendar"] = 24,
    ["10-back"] = 3,
    ["10-order"] = 3,
    ["10-refonly"] = 3,
    ["10-stale"] = 3,
    ["11-empty"] = 15,
    ["12-criteria"] = 13,
    ["13-nested"] = 17,
    ["14-spill"] = 8,
    ["15-text"] = 12,
    ["16-reference"] = 12,
    ["17-masked"] = 3,
    ["18-prefixed"] = 8,
};
foreach (var group in dynamicCases.Keys) names = [.. names, $"dynamic-{group}-initial", $"dynamic-{group}-changed"];
var spillCases = new Dictionary<string,int> {
    ["01-text"] = 13,
    ["02-date"] = 9,
    ["03-typed"] = 14,
    ["04-stack"] = 12,
    ["05-arrays"] = 15,
    ["06-arraycalc"] = 15,
    ["07-padding"] = 16,
    ["08-textsplit"] = 9,
    ["09-dimensions"] = 13,
    ["10-blank"] = 11,
    ["11-nested"] = 10,
    ["12-delimiters"] = 11,
    ["13-falsy"] = 8,
    ["14-mac"] = 2,
    ["15-extended-errors"] = 15,
    ["16-scalars"] = 12,
};
foreach (var group in spillCases.Keys) names = [.. names, $"spill-{group}-initial", $"spill-{group}-changed"];
var arrayCases = new Dictionary<string, int> {
    ["01-compute"]=23, ["02-nested"]=14, ["03-prices"]=11, ["04-feeds"]=8,
};
foreach (var group in arrayCases.Keys) names = [.. names, $"arrays-{group}-initial", $"arrays-{group}-changed"];
names = [.. names, "design-native-plots", "design-fractional", "design-cycle"];
var integrity = new[] {
    "mtypes", "mnull", "dax", "space", "hidden", "missingOwner", "csvText", "csvBlank",
    "precision", "manual", "crossSpill", "metadata", "shift-insert", "shift-delete", "shift-insertRow",
    "format", "literal", "chain", "caseCheck", "percent", "typedText"
};
names = [.. names, .. integrity.Select(n => "integrity-" + n)];
var semanticFormulas = new Dictionary<string,int> {
    ["semantic-verified-0"]=38, ["semantic-verified-1"]=38,
    ["semantic-wildcard-0"]=12, ["semantic-wildcard-1"]=12,
    ["semantic-operators-0"]=17, ["semantic-operators-1"]=17,
    ["semantic-magnitude-0"]=22,
    ["native-criteria-0"]=29, ["native-logical-0"]=28, ["native-references-0"]=23,
    ["native-calendar-0"]=31, ["native-precision-0"]=34, ["native-verify-0"]=14, ["native-verify-1"]=14,
    ["native-dates-0"]=21, ["native-dates-1"]=21, ["native-datesMac-0"]=11, ["native-datesMac-1"]=11,
    ["native-types-0"]=27, ["native-agg-0"]=28, ["native-fin-0"]=32,
    ["native-money-0"]=18, ["native-money-1"]=18, ["native-decision-0"]=14, ["native-decision-1"]=14,
    ["native-unsupported-0"]=9,

};
names = [.. names, .. semanticFormulas.Keys, "semantic-checked-1","semantic-checked-2","semantic-rights-1","semantic-rights-2",
    "native-props1","native-props2","native-guard1","native-guard2"];
// 20 calculation files and 21 independent, repeated and protected saves.
foreach (var (key, count, phases) in new (string, int, int)[] {
    ("labels",25,2), ("returns",23,2), // returns also has the B9 empty-string precedent.
    ("criteriaText",24,1), ("switcharray",13,1),
    ("codes",14,2), ("stock",9,2), ("cleantext",18,1), ("branches",23,1),
    ("dates",26,1), ("macDates",26,1), ("calendar1900",24,2), ("calendar1904",24,2), ("batch",10,2),
}) {
    for (int i = 0; i < phases; i++) {
        var keyName = $"serials-{key}-{i}";
        semanticFormulas.Add(keyName, count);
        names = [.. names, keyName];
    }
}
foreach (var (key, first, count) in new (string, int, int)[] {
    ("serial1900",1,3), ("serial1904",1,3), ("duration1900",1,1), ("duration1904",1,1),
    ("stamp",0,2), ("arrays",0,3), ("modern",0,2), ("formats",0,2), ("runstyle",0,2), ("guard0",1,2),
}) names = [.. names, .. Enumerable.Range(first,count).Select(i => $"serials-{key}-{i}")];
// Typed-value diagnostics. All output formula cells must have a typed cache.
foreach (var (key, count, phases) in new (string, int, int)[] {
    ("ratios",16,2), ("criteriaList",15,2), ("partialKeys",13,2),
    ("dimensions",16,1), ("datetime",19,1), ("clock",14,1), ("pct",10,1),
    ("styles1900",18,2), ("styles1904",18,2), ("paste1900",18,1), ("paste1904",18,1),
    ("values1900",29,1), ("values1904",29,1), ("verify-all",39,1),
    ("verify-values",37,1), ("verify-valuesNumberFormats",37,1),
}) {
    for (int i = 0; i < phases; i++) {
        var keyName = $"typed-{key}-{i}";
        semanticFormulas.Add(keyName, count);
        names = [.. names, keyName];
    }
}
names = [.. names, "typed-formats-0", "typed-formats-1"];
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
    static int Nodes(OpenXmlPart p, string tag) {
        using var stream = p.GetStream(FileMode.Open, FileAccess.Read);
        return XDocument.Load(stream).Descendants().Count(x=>x.Name.LocalName==tag);
    }
    bool HasCache(string tag) => book.PivotTableCacheDefinitionParts.Any(c=>Nodes(c,tag)>0);
    bool HasButtons() => sheets.Any(s => s.DrawingsPart?.ChartParts.Any(c=>Nodes(c,"pivotSource")==1 && Nodes(c,"dropZonesVisible")==1) == true);
    bool Timeline(int reports) => SharesCache(reports) &&
        book.Parts.Count(p=>p.OpenXmlPart.RelationshipType.EndsWith("/timelineCache")) == 1 &&
        sheets.SelectMany(s=>s.Parts).Count(p=>p.OpenXmlPart.RelationshipType.EndsWith("/timeline")) == reports;
    static bool HasAttributes(OpenXmlPart part, string tag, params (string Key, string Value)[] attributes) {
        using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
        var node = XDocument.Load(stream).Descendants().SingleOrDefault(x => x.Name.LocalName == tag);
        return node != null && attributes.All(a => (string?)node.Attribute(a.Key) == a.Value);
    }
    bool CalculationCaches(string? total = null) {
        using var stream = sheets.Single().GetStream(FileMode.Open, FileAccess.Read);
        var cells = XDocument.Load(stream).Descendants().Where(x => x.Name.LocalName == "c")
            .ToDictionary(c => c.Attribute("r")!.Value);
        bool Cached(string address, string type, string expected) =>
            cells.TryGetValue(address, out var cell) && ((string?)cell.Attribute("t") ?? "n") == type &&
            cell.Elements().SingleOrDefault(x => x.Name.LocalName == "v")?.Value == expected;
        var count = Nodes(sheets.Single(),"f");
        var changed = fixture.EndsWith("-changed");
        if (total is null) return fixture.Split('-')[1] switch {
            "01" => count == 18 && Cached("B2","n","123456789012345") &&
                Cached("B3","n",changed ? "123456789012347" : "123456789012346") && Cached("B7","b","0"),
            "02" => count == 36 && Cached("D3","n",changed ? "25" : "20") && Cached("F1","n","0") &&
                Cached("E13","e","#N/A"),
            "03" => count == 16 && Cached("D4","n",changed ? "130" : "100") && Cached("C2","n",changed ? "120" : "90"),
            "04" => count == 15 && Cached("C1","str","none") && Cached("B4","n","1e-12"),
            "05" => count == 12 && Cached("C4","n",changed ? "51" : "11") && Cached("C5","n",changed ? "100" : "60"),
            "06" => count == 16 && Cached("C1","n","1") && Cached("C3","n","0") && Cached("C4","n",changed ? "4" : "3"),
            _ => false
        };
        return count == 28 && Cached("C1","n",total) && Cached("D1","n",total) &&
            Cached("C5","e","#DIV/0!") && Cached("C6","str","") && Cached("D6","b","0") &&
            Cached("D7","n","90") && Cached("E8","n","1") && Cached("D9","str","$1,234.57") &&
            Cached("D10","n","-1.01");
    }
    bool DynamicCaches(Dictionary<string,int> cases) {
        var group = fixture[(fixture.IndexOf('-')+1)..fixture.LastIndexOf('-')];
        using var stream = sheets.Single().GetStream(FileMode.Open, FileAccess.Read);
        var xml = XDocument.Load(stream);
        var formulas = xml.Descendants().Where(x => x.Name.LocalName == "f").ToArray();
        if (cases == spillCases) {
            var cells = xml.Descendants().Where(x => x.Name.LocalName == "c").ToDictionary(c => c.Attribute("r")!.Value);
            bool Follower(string addr, string kind, string? value = null) =>
                cells.TryGetValue(addr, out var cell) && ((string?)cell.Attribute("t") ?? "n") == kind &&
                !cell.Elements().Any(e => e.Name.LocalName == "f") &&
                cell.Elements().Any(e => e.Name.LocalName == "v" && (value == null || value == e.Value));
            var changed = fixture.EndsWith("-changed");
            if (formulas.Any(f => (string?)f.Attribute("t") == "array" &&
                (f.Attribute("ref") == null || f.Parent!.Attribute("cm") == null))) return false;
            if (group == "03-typed" && !(Follower("F2","e","#DIV/0!") && Follower("F3","s") &&
                (changed ? Follower("C2","s") && Follower("C3","b","1") && !cells.ContainsKey("C4")
                         : Follower("C2","e","#DIV/0!") && Follower("C3","s") && Follower("C4","b","1")))) return false;
            if (group == "04-stack" && !(Follower("D3","e","#N/A") && Follower("F4","e","#DIV/0!"))) return false;
            if (group == "07-padding" && !(Follower("C2","e","#N/A") && Follower("C5","e","#N/A") && Follower("B9","e","#N/A"))) return false;
            if (group == "10-blank" && !Follower("C2","n",changed ? "19" : "0")) return false;
            if (group == "14-mac" && !Follower("B2","n",changed ? "4" : "2")) return false;
            if (group == "15-extended-errors" && !(Follower("B2","e","#NULL!") && Follower("B3","e","#CALC!") &&
                Follower("B4","s") && Follower("B5","s"))) return false;
        }
        return formulas.Length == cases[group] && formulas.All(f =>
            !f.Value.Contains("CWS", StringComparison.OrdinalIgnoreCase) &&
            f.Parent!.Elements().Any(x => x.Name.LocalName == "v"));
    }
    var linked = fixture switch {
      var name when semanticFormulas.TryGetValue(name, out var count) =>
        Nodes(sheets[0],"f")==count && sheets[0].Worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>()
          .Where(c=>c.CellFormula != null).All(c=>c.CellValue != null && !c.CellFormula!.Text.Contains("CWS",StringComparison.OrdinalIgnoreCase)),
      var name when name.StartsWith("serials-arrays-") => Nodes(sheets[0],"f")==14 &&
        sheets[0].Worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().Count(c=>c.CellMetaIndex!=null)==7,
      var name when name.StartsWith("typed-formats-") || name.StartsWith("serials-formats-") || name.StartsWith("serials-runstyle-") =>
        book.SharedStringTablePart is {} strings && Nodes(strings,"strike")>0 && Nodes(strings,"vertAlign")>=2,
      var name when name.StartsWith("serials-guard0-") => Nodes(sheets[0],"sheetProtection")==1,
      var name when name.StartsWith("serials-") => Nodes(sheets[0],"f")>0,
      "native-props1" or "native-props2" => Nodes(book.WorkbookStylesPart!,"strike")>0 &&
        Nodes(book.WorkbookStylesPart!,"outline")>0 && Nodes(book.WorkbookStylesPart!,"vertAlign")>0,
      "native-guard1" or "native-guard2" => Nodes(sheets[0],"sheetProtection")==1 && Nodes(sheets[0],"f")==6,
      "semantic-checked-1" or "semantic-checked-2" => Nodes(sheets[0],"hyperlink")==1 &&
        Nodes(book.WorkbookStylesPart!,"gradientFill")>0 && Nodes(book.WorkbookStylesPart!,"diagonal")>0,
      "semantic-rights-1" or "semantic-rights-2" => Nodes(sheets[0],"sheetProtection")==1 && Nodes(sheets[0],"f")==2,
      var name when name.StartsWith("arrays-") => DynamicCaches(arrayCases),
      "design-native-plots" => sheets.Any(s => s.DrawingsPart is {} d &&
          new[]{"radarChart","stockChart","bubbleChart","doughnutChart"}.All(tag => d.ChartParts.Any(c => Nodes(c,tag)==1))),
      "design-fractional" => sheets.Any(s=>Nodes(s,"rowBreaks")==1) &&
          book.SharedStringTablePart is {} text && Nodes(text,"sz")>=2,
      var name when name.StartsWith("dynamic-") => DynamicCaches(dynamicCases),
      var name when name.StartsWith("spill-") => DynamicCaches(spillCases),
      var name when name.StartsWith("boundary-") => CalculationCaches(),
      "calculation-untouched" => CalculationCaches("3"),
      "calculation-edited" => CalculationCaches("5"),
      "integrity-metadata" => HasAttributes(book,"workbookPr",("saveExternalLinkValues","0"),("autoCompressPictures","0")) &&
        HasAttributes(sheets.Single(),"sheetPr",("published","0"),("enableFormatConditionsCalculation","0"),("transitionEvaluation","1")),
      "integrity-shift-insert" or "integrity-shift-insertRow" =>
        sheets.Single().TableDefinitionParts.Count() == 1 &&
        HasAttributes(sheets.Single().TableDefinitionParts.Single(),"table",("ref",fixture.EndsWith("Row") ? "D2:D4" : "E1:E3")),
      "integrity-shift-delete" => !sheets.Single().TableDefinitionParts.Any(),
      "integrity-csvText" or "integrity-typedText" or "integrity-mtypes" or "integrity-literal" =>
        Nodes(sheets.Single(),"f") == 0 && book.SharedStringTablePart != null,
      "integrity-precision" => HasAttributes(book,"calcPr",("fullPrecision","0")) && Nodes(sheets.Single(),"f") == 4,
      "integrity-manual" => HasAttributes(book,"calcPr",("calcMode","manual")) && Nodes(sheets.Single(),"f") == 1,
      "integrity-percent" => Nodes(sheets.Single(),"f") == 5,
      "integrity-crossSpill" or "integrity-chain" => sheets.Count == 2 && sheets.All(s => Nodes(s,"sheetData") == 1),
      "integrity-caseCheck" => Nodes(sheets.Single(),"f") == 7,
      "integrity-dax" or "integrity-mnull" or "integrity-csvBlank" => sheets.Single().TableDefinitionParts.Any(),
      "integrity-space" or "integrity-hidden" or "integrity-missingOwner" or "integrity-format" =>
        sheets.Count == 1 && Nodes(sheets.Single(),"sheetData") == 1,
      "data-sparse" => sheets.Count == 2 && sheets.Any(s=>Nodes(s,"f")>0) && sheets.Any(s=>Nodes(s,"c")>=4000),
      "data-threads" => sheets.Any(s=>s.Parts.Any(p=>p.OpenXmlPart.RelationshipType.EndsWith("/threadedComment") && Nodes(p.OpenXmlPart, "threadedComment")==5)) && book.Parts.Any(p=>p.OpenXmlPart.RelationshipType.EndsWith("/person")),
      "xml-extensions" or "xml-reopened" => book.CustomXmlParts.Count()==2 &&
        book.CustomXmlParts.All(p=>p.CustomXmlPropertiesPart != null) &&
        book.Parts.Any(p=>p.OpenXmlPart.RelationshipType.EndsWith("/woinfos") && Nodes(p.OpenXmlPart,"woInfos")==1),
      "guard-properties" => Nodes(book,"workbookProtection")==1 && sheets.Any(s=>Nodes(s,"ignoredError")==1 && Nodes(s,"sheetPr")==1 && Nodes(s,"phoneticPr")==1),
      "guard-wblock" => Nodes(book,"workbookProtection")==1 && sheets.Count==1,
      "guard-shrink" => sheets.Any(s=>s.TableDefinitionParts.Count()==2),
      "guard-validation2" => sheets.Any(s=>Nodes(s,"dataValidation")==2),
      "data-grants" => sheets.Any(s=>Nodes(s,"sheetProtection")==1 && Nodes(s,"protectedRange")==2),
      "data-validation" => sheets.Any(s=>Nodes(s,"dataValidation")==2 && Nodes(s,"sqref")==1),
      "data-steps" => book.CustomXmlParts.Any(p=>Nodes(p,"queries")==1) && sheets.Any(s=>s.TableDefinitionParts.Count()>=1),
      "data-query" => book.CustomXmlParts.Any(p=>p.CustomXmlPropertiesPart != null) && book.ConnectionsPart != null && sheets.Any(s=>s.TableDefinitionParts.Any(t=>t.QueryTableParts.Any())),
      "design-connector" => sheets.Any(s=>s.DrawingsPart is {} d && Nodes(d,"stCxn")==1 && Nodes(d,"endCxn")==1 && Nodes(d,"lnTo")>=3),
      "design-cycle" or "design-hierarchy" or "design-diagram" or "design-diagram-edited" => sheets.Any(s=>s.DrawingsPart is {} d && Nodes(d,"relIds")==1 && Nodes(d,"grpSp")==2 && d.Parts.Count(p=>p.OpenXmlPart.RelationshipType.Contains("/diagram"))==4),
      "design-plots" or "design-edited" => sheets.Any(s => s.DrawingsPart is {} d && Nodes(d,"grpSp")==1 && d.ChartParts.Any(c=>Nodes(c,"valAx")==2) && d.Parts.Count(p=>p.OpenXmlPart.RelationshipType.EndsWith("/chartEx"))==2),
      "design-paragraphs" => sheets.Any(s=>s.DrawingsPart is {} d && Nodes(d,"buChar")==1 && Nodes(d,"buAutoNum")==1 && Nodes(d,"twoCellAnchor")==1),
      "design-advanced" => sheets.Any(s=>s.DrawingsPart is {} d && d.ChartParts.Any(c=>Nodes(c,"areaChart")==1) && d.Parts.Count(p=>p.OpenXmlPart.RelationshipType.EndsWith("/chartEx"))==3),
      "design-picture" => sheets.Any(s => s.DrawingsPart is {} d && Nodes(d,"pic")==1 && Nodes(d,"srcRect")==1 && d.ImageParts.Any()),
      "design-layout" => sheets.Any(s => Nodes(s,"headerFooter")==1 && Nodes(s,"rowBreaks")==1),
      "design-format" => sheets.Any(s => Nodes(s,"conditionalFormattings")==1 && Nodes(s,"negativeFillColor")==1),
      "compact" => SharesCache(1),
      "open-calendar" => SharesCache(1) && Nodes(pivots[0],"filter")==1,
      "rank" or "running" or "runningPct" or "parentRowPct" or "parentColumnPct" or "index" or "changePct" => SharesCache(1) && Nodes(pivots[0],"pageField")==1,
      "dependent" => SharesCache(1) && book.PivotTableCacheDefinitionParts.Any(c=>Nodes(c,"calculatedItem")==2),
      "hierarchy" or "numeric-slicer" => SharesCache(1) && book.SlicerCacheParts.Count()==1 && HasCache("fieldGroup"),
      "mixed-calendar" => Timeline(2),
      "chart-actions" => SharesCache(1) && HasButtons(),
      "model-snapshot" or "model-composite" => SharesCache(1) && sheets.Count==3,
      "office-model" => SharesCache(1) && book.ConnectionsPart != null && book.Parts.Any(p=>p.OpenXmlPart.Uri.OriginalString=="/xl/model/item.data"),
      "office-mixed" => pivots.Count==2 && book.PivotTableCacheDefinitionParts.Count()==2 && book.ConnectionsPart != null,
      "office-combined" => sheets[0].VmlDrawingParts.Count()==1 && sheets[0].WorksheetCommentsPart != null,
      "office-array-picture" or "office-inline" => Nodes(sheets[0], "c") > 0 && book.Parts.Any(p => p.OpenXmlPart.Uri.OriginalString.EndsWith("metadata.xml")),
      "office-empty" or "office-populated" => sheets[0].WorksheetCommentsPart != null && sheets[0].VmlDrawingParts.Any(),
      "office-btn" => sheets[0].VmlDrawingParts.Any(),
      "office-check" => book.WorkbookStylesPart != null && Nodes(book.WorkbookStylesPart,"xfComplement")==1,
      "office-spark" => Nodes(sheets[0], "sparkline")==1,
      "office-prop" => doc.CustomFilePropertiesPart != null,
      "office-getpivot" => SharesCache(1),
      "engine-external" => book.ExternalWorkbookParts.Count()==1 && book.ExternalWorkbookParts.Single().ExternalRelationships.Count()==1,
      "engine-references" => sheets.SelectMany(s => s.TableDefinitionParts).Count()==1,
      "engine-nested" or "engine-groups" => book.CellMetadataPart != null && Nodes(sheets[0],"f")>0,
      "engine-span" => sheets.Count==4 && book.Workbook.CalculationProperties?.Iterate?.Value == true && Nodes(sheets[0],"f")>=4,
      "yoy" => SharesCache(1) && pivots[0].PivotTableDefinition.OuterXml.Contains("percentDiff"),
      "engine-iterations" => book.Workbook.CalculationProperties?.Iterate?.Value == true,
      "engine-dates" => book.Workbook.WorkbookProperties?.Date1904?.Value == true,
      "office-table" => sheets[0].TableDefinitionParts.Count()==1,
      "office-hidden" or "office-filter" or "office-visibility" or "office-threed" => pivots.Count==0,
      "dynamic" => SharesCache(1) && sheets.SelectMany(s => s.TableDefinitionParts).Count() == 1,
      "floating" => SharesCache(1) && controls.Count == 1 && HasButtons(),
      "timeline" or "timeline-again" => Timeline(2) && HasButtons(),
      "subtotal-field" => SharesCache(1) && HasCache("rangePr"),
      "calendar" => Timeline(1) && HasCache("rangePr"),
      "members" or "members-again" => SharesCache(1) && HasCache("calculatedItem"),
      "grouped" => SharesCache(1) && HasCache("discretePr") && HasCache("rangePr"),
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
