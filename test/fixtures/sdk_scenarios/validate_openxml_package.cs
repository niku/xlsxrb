using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

var document = SpreadsheetDocument.Open(XlsxPath, false);
try
{
    var hasOffice2019Parts = document.WorkbookPart != null &&
        document.WorkbookPart.WorksheetParts.Any(ws => ws.WorksheetThreadedCommentsParts.Any());
    var version = hasOffice2019Parts ? FileFormatVersions.Office2019 : FileFormatVersions.Office2007;

    var validator = new OpenXmlValidator(version);
    var errors = validator.Validate(document).ToList();
    if (errors.Count > 0)
    {
        var messages = string.Join("\n", errors.Take(25).Select(e =>
            $"  - [{e.ErrorType}] {e.Description} (Part: {e.Part?.Uri}, XPath: {e.Path?.XPath})"));
        throw new Exception($"OpenXML Validation ({version}) failed with {errors.Count} error(s):\n{messages}");
    }

    Console.Error.WriteLine($"SCENARIO_PASS ({version})");
}
finally
{
    document.Dispose();
}
