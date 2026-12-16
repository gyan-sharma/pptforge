// Checks .pptx files with the validator of Microsoft's Open XML SDK, including the workbooks inside them
// Usage: dotnet run --project tools/validate -- <file or directory>...

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

var files = args
    .SelectMany(arg => Directory.Exists(arg) ? Directory.GetFiles(arg, "*.pptx", SearchOption.AllDirectories) : [arg])
    .Order()
    .ToList();
if (files.Count == 0)
{
    Console.Error.WriteLine("Usage: dotnet run --project tools/validate -- <file or directory>...");
    return 2;
}

// Older versions do not know everything newer ones add, so a file has to be valid in each of them
FileFormatVersions[] versions = [FileFormatVersions.Office2013, FileFormatVersions.Office2019, FileFormatVersions.Microsoft365];
var failures = 0;

foreach (var file in files)
{
    var errors = new SortedSet<string>();
    try
    {
        using var deck = PresentationDocument.Open(file, false);
        foreach (var version in versions) Validate(deck, version, "", errors);

        foreach (var chart in deck.PresentationPart!.SlideParts.SelectMany(slide => slide.ChartParts))
        {
            if (chart.EmbeddedPackagePart is not { } package) continue;
            using var stream = package.GetStream();
            using var workbook = SpreadsheetDocument.Open(stream, false);
            foreach (var version in versions) Validate(workbook, version, package.Uri.ToString(), errors);
        }
    }
    catch (Exception ex)
    {
        errors.Add($"{ex.GetType().Name}: {ex.Message}");
    }

    Console.WriteLine($"{(errors.Count == 0 ? "ok  " : "FAIL")} {Path.GetFileName(file)}");
    foreach (var error in errors) Console.WriteLine($"     {error}");
    failures += errors.Count;
}

Console.WriteLine($"{files.Count} files, {failures} errors");
return failures == 0 ? 0 : 1;

static void Validate(OpenXmlPackage package, FileFormatVersions version, string container, ISet<string> errors)
{
    foreach (var error in new OpenXmlValidator(version) { MaxNumberOfErrors = 200 }.Validate(package))
    {
        errors.Add($"[{version}] {container}{error.Part?.Uri} {error.Path?.XPath}\n       {error.Description}");
    }
}
