using WordTempate;
using WordTempate.Templating;

if (args.Length != 2)
{
    Console.Error.WriteLine("Usage: WordTempate <template.docx> <output.docx>");
    return 1;
}

var templatePath = Path.GetFullPath(args[0]);
var outputPath = Path.GetFullPath(args[1]);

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

try
{
    var person = SampleData.CreatePerson();
    var tableItems = SampleData.CreateTableItems();

    var result = DocxTemplateProcessor.Process(
        templatePath,
        outputPath,
        person,
        sectionTag: "Items",
        rows: tableItems);

    Console.WriteLine($"Created: {outputPath}");
    Console.WriteLine($"Filled fields: {string.Join(", ", result.FilledTags)}");
    if (result.TableRemoved)
    {
        Console.WriteLine("Table: removed (no items)");
    }
    else
    {
        Console.WriteLine($"Table rows: {tableItems.Length} (repeating section {(result.RepeatingSectionFilled ? "found" : "NOT found")})");
    }

    if (result.MissingTags.Count > 0)
    {
        Console.WriteLine($"Warning: template tags with no matching data: {string.Join(", ", result.MissingTags)}");
    }

    if (result.UnusedProperties.Count > 0)
    {
        Console.WriteLine($"Warning: data properties with no matching template tag: {string.Join(", ", result.UnusedProperties)}");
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
