using System.Text.Json;
using WordTempate.Templating;

if (args.Length != 3)
{
    Console.Error.WriteLine("Usage: WordTempate <data.json> <template.docx> <output.docx>");
    return 1;
}

var dataPath = Path.GetFullPath(args[0]);
var templatePath = Path.GetFullPath(args[1]);
var outputPath = Path.GetFullPath(args[2]);

if (!File.Exists(dataPath))
{
    Console.Error.WriteLine($"JSON data file not found: {dataPath}");
    return 1;
}

if (!string.Equals(Path.GetExtension(dataPath), ".json", StringComparison.OrdinalIgnoreCase))
{
    Console.Error.WriteLine("Data file must have a .json extension.");
    return 1;
}

if (!File.Exists(templatePath))
{
    Console.Error.WriteLine($"Template file not found: {templatePath}");
    return 1;
}

if (!string.Equals(Path.GetExtension(templatePath), ".docx", StringComparison.OrdinalIgnoreCase))
{
    Console.Error.WriteLine("Template file must have a .docx extension.");
    return 1;
}

if (!string.Equals(Path.GetExtension(outputPath), ".docx", StringComparison.OrdinalIgnoreCase))
{
    Console.Error.WriteLine("Output file must have a .docx extension.");
    return 1;
}

JsonDocument document;
try
{
    document = JsonDocument.Parse(File.ReadAllText(dataPath));
}
catch (JsonException ex)
{
    Console.Error.WriteLine($"Invalid JSON: {ex.Message}");
    return 1;
}

using (document)
{
    if (document.RootElement.ValueKind != JsonValueKind.Object)
    {
        Console.Error.WriteLine("JSON root must be an object.");
        return 1;
    }

    try
    {
        var result = DocxTemplateProcessor.Process(templatePath, outputPath, document.RootElement);

        Console.WriteLine($"Created: {outputPath}");
        Console.WriteLine($"Filled fields: {(result.FilledFields.Count == 0 ? "(none)" : string.Join(", ", result.FilledFields))}");

        foreach (var section in result.Sections)
        {
            if (section.TableRemoved)
            {
                Console.WriteLine($"Section '{section.Tag}': table removed (no items)");
            }
            else
            {
                Console.WriteLine($"Section '{section.Tag}': {section.RowCount} row(s)");
            }
        }

        if (result.UnmatchedFields.Count > 0)
        {
            Console.WriteLine($"Warning: template fields with no matching JSON property (filled with empty string): {string.Join(", ", result.UnmatchedFields)}");
        }

        if (result.UnusedJsonProperties.Count > 0)
        {
            Console.WriteLine($"Warning: JSON properties with no matching template field: {string.Join(", ", result.UnusedJsonProperties)}");
        }

        foreach (var warning in result.Warnings)
        {
            Console.WriteLine($"Warning: {warning}");
        }

        return 0;
    }
    catch (IOException ex)
    {
        Console.Error.WriteLine($"Could not write output file (is it open in Word?): {ex.Message}");
        return 2;
    }
    catch (Exception ex)
    {
        Console.Error.WriteLine($"Failed to process template: {ex.Message}");
        return 2;
    }
}
