using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

// Validate a .pptx with the Microsoft Open XML SDK validator — the authoritative
// "will PowerPoint repair this?" check. Exit 0 = clean, 1 = validation errors,
// 2 = usage/IO error. Pass --json for machine-readable output.

if (args.Length < 1)
{
    Console.Error.WriteLine("usage: ooxml-validate <file.pptx> [--json] [--office <2007|2010|2013|2016|2019|2021>]");
    return 2;
}

var file = args[0];
var json = args.Contains("--json");

var version = FileFormatVersions.Office2021;
var officeIdx = Array.IndexOf(args, "--office");
if (officeIdx >= 0 && officeIdx + 1 < args.Length)
{
    version = args[officeIdx + 1] switch
    {
        "2007" => FileFormatVersions.Office2007,
        "2010" => FileFormatVersions.Office2010,
        "2013" => FileFormatVersions.Office2013,
        "2016" => FileFormatVersions.Office2016,
        "2019" => FileFormatVersions.Office2019,
        _ => FileFormatVersions.Office2021,
    };
}

List<ValidationErrorInfo> errors;
try
{
    using var doc = PresentationDocument.Open(file, false);
    var validator = new OpenXmlValidator(version);
    errors = validator.Validate(doc).ToList();
}
catch (Exception ex)
{
    Console.Error.WriteLine($"failed to open/validate {file}: {ex.Message}");
    return 2;
}

if (json)
{
    var items = errors.Select(e => new
    {
        id = e.Id,
        type = e.ErrorType.ToString(),
        description = e.Description,
        part = e.Part?.Uri?.ToString(),
        path = e.Path?.XPath,
        node = e.Node?.LocalName,
    });
    Console.WriteLine(JsonSerializer.Serialize(items, new JsonSerializerOptions { WriteIndented = true }));
}
else
{
    Console.WriteLine($"OpenXmlValidator ({version}): {errors.Count} error(s) in {file}");
    var i = 0;
    foreach (var e in errors)
    {
        Console.WriteLine($"[{++i}] {e.ErrorType} {e.Id}: {e.Description}");
        if (e.Part is not null) Console.WriteLine($"    part: {e.Part.Uri}");
        if (e.Path?.XPath is not null) Console.WriteLine($"    path: {e.Path.XPath}");
    }
}

return errors.Count == 0 ? 0 : 1;
