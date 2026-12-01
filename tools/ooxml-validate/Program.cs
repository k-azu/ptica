// Validate PPTX parts, presentation relationships and embedded chart workbooks using the Open XML SDK.
// Run `pnpm validate-pptx [--json] [--version Office2010] <file.pptx>...` from the repository root.
// Exit codes are 0 for valid packages, 1 for validation errors and 2 for invalid arguments.

using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using DocumentFormat.OpenXml.Validation;

var json = false;
// 既定は最も古い Office2007。拡張なしの基本スキーマだけで書けていることを確かめる。
var version = FileFormatVersions.Office2007;
var files = new List<string>();
for (var i = 0; i < args.Length; i++)
{
    switch (args[i])
    {
        case "--json":
            json = true;
            break;
        case "--version" when i + 1 < args.Length:
            if (!Enum.TryParse(args[++i], out version))
            {
                Console.Error.WriteLine($"unknown version: {args[i]}");
                return 2;
            }
            break;
        default:
            files.Add(args[i]);
            break;
    }
}
if (files.Count == 0)
{
    Console.Error.WriteLine("usage: ooxml-validate [--json] [--version <FileFormatVersions>] <file.pptx>...");
    return 2;
}

var results = files.Select(file => Validate(file, version)).ToList();

if (json)
{
    Console.WriteLine(JsonSerializer.Serialize(results, new JsonSerializerOptions { WriteIndented = true, PropertyNamingPolicy = JsonNamingPolicy.CamelCase }));
}
else
{
    foreach (var r in results)
    {
        Console.WriteLine($"{(r.Errors.Count == 0 ? "ok" : "NG")}  {r.File}  ({r.Errors.Count} errors, {version})");
        foreach (var e in r.Errors)
        {
            Console.WriteLine($"    {e.Part} {e.Path}");
            Console.WriteLine($"      [{e.Id}] {e.Description}");
        }
    }
}
return results.All(r => r.Errors.Count == 0) ? 0 : 1;

static FileResult Validate(string file, FileFormatVersions version)
{
    try
    {
        using var doc = PresentationDocument.Open(file, false);
        var validator = new OpenXmlValidator(version) { MaxNumberOfErrors = 0 };
        var errors = validator.Validate(doc)
            .Select(e => new ValidationIssue(e.Id, e.ErrorType.ToString(), e.Description, e.Part?.Uri.ToString(), e.Path?.XPath, e.Node?.LocalName))
            .ToList();
        if (doc.PresentationPart is not null)
        {
            // パーツをまたぐマスター・レイアウトのID衝突は、XSD検証だけでは検出できない。
            var designIds = new Dictionary<uint, string>();
            void CheckDesignId(string? value, OpenXmlPart part, string node)
            {
                if (!uint.TryParse(value, out var id)) return;
                var location = $"{part.Uri} ({node})";
                if (designIds.TryGetValue(id, out var owner))
                    errors.Add(new ValidationIssue("DuplicateMasterLayoutId", "Compatibility",
                        $"マスター・レイアウトのID {id} が {owner} と {location} で重複しています。文書全体で一意なIDが必要です。",
                        part.Uri.ToString(), null, node));
                else
                    designIds[id] = location;
            }
            foreach (var entry in doc.PresentationPart.Presentation.SlideMasterIdList?.Elements<SlideMasterId>() ?? [])
                CheckDesignId(entry.Id?.InnerText, doc.PresentationPart, "sldMasterId");
            foreach (var master in doc.PresentationPart.SlideMasterParts)
                foreach (var entry in master.SlideMaster.SlideLayoutIdList?.Elements<SlideLayoutId>() ?? [])
                    CheckDesignId(entry.Id?.InnerText, master, "sldLayoutId");
            // XSD検証では見逃すマスター間のテーマ共有を、PowerPoint互換性の検査として補う。
            var masters = doc.PresentationPart.Parts.Select(p => p.OpenXmlPart)
                .Where(p => p is SlideMasterPart or NotesMasterPart or HandoutMasterPart);
            var owners = new Dictionary<Uri, Uri>();
            foreach (var master in masters)
                foreach (var theme in master.Parts.Select(p => p.OpenXmlPart).OfType<ThemePart>())
                {
                    if (owners.TryGetValue(theme.Uri, out var owner) && owner != master.Uri)
                        errors.Add(new ValidationIssue("SharedMasterTheme", "Compatibility",
                            $"マスター {owner} と {master.Uri} がテーマ {theme.Uri} を共有しています。マスターごとに独立したテーマパーツが必要です。",
                            master.Uri.ToString(), null, null));
                    else
                        owners[theme.Uri] = master.Uri;
                }
            foreach (var part in doc.PresentationPart.SlideParts.SelectMany(s => s.ChartParts).SelectMany(c => c.Parts).Select(p => p.OpenXmlPart).OfType<EmbeddedPackagePart>())
            {
                using var stream = part.GetStream();
                using var workbook = SpreadsheetDocument.Open(stream, false);
                errors.AddRange(validator.Validate(workbook).Select(e => new ValidationIssue(e.Id, e.ErrorType.ToString(), e.Description, $"{part.Uri}!{e.Part?.Uri}", e.Path?.XPath, e.Node?.LocalName)));
            }
        }
        return new FileResult(file, errors);
    }
    catch (Exception ex) when (ex is OpenXmlPackageException or InvalidDataException or IOException)
    {
        // パッケージとして開けない（ZIPやリレーションシップの破損など）
        return new FileResult(file, [new ValidationIssue("Package", "Package", ex.Message, null, null, null)]);
    }
}

record FileResult(string File, List<ValidationIssue> Errors);

record ValidationIssue(string Id, string ErrorType, string Description, string? Part, string? Path, string? Node);
