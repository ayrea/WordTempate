#:package DocumentFormat.OpenXml@3.5.1

using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using W15 = DocumentFormat.OpenXml.Office2013.Word;

if (args.Length != 2)
{
    Console.Error.WriteLine("Usage: CreateContentControlTemplate <source.docx> <destination.docx>");
    return 1;
}

var sourcePath = Path.GetFullPath(args[0]);
var destinationPath = Path.GetFullPath(args[1]);

if (!File.Exists(sourcePath))
{
    Console.Error.WriteLine($"Source template not found: {sourcePath}");
    return 1;
}

Directory.CreateDirectory(Path.GetDirectoryName(destinationPath)!);
File.Copy(sourcePath, destinationPath, overwrite: true);

var nextId = Random.Shared.Next(100000000, 2000000000);

using (var document = WordprocessingDocument.Open(destinationPath, true))
{
    var mainPart = document.MainDocumentPart
        ?? throw new InvalidOperationException("Template has no main document part.");
    var body = mainPart.Document?.Body
        ?? throw new InvalidOperationException("Template has no document body.");

    foreach (var paragraph in body.Descendants<Paragraph>().ToList())
    {
        ConvertParagraphPlaceholders(paragraph, ref nextId);
    }

    WrapTableRowInRepeatingSection(body, "Items", ref nextId);
    mainPart.Document.Save();
}

Console.WriteLine($"Created content-control template: {destinationPath}");
return 0;

static void ConvertParagraphPlaceholders(Paragraph paragraph, ref int nextId)
{
    foreach (var proofError in paragraph.Elements<ProofError>().ToList())
    {
        proofError.Remove();
    }

    var chars = FlattenParagraphText(paragraph);
    if (chars.Count == 0)
    {
        return;
    }

    var fullText = string.Concat(chars.Select(c => c.Character));
    var matches = Regex.Matches(fullText, @"\{\{(\w+)\}\}");
    if (matches.Count == 0)
    {
        return;
    }

    var paragraphProperties = paragraph.ParagraphProperties?.CloneNode(true) as ParagraphProperties;
    paragraph.RemoveAllChildren();
    if (paragraphProperties is not null)
    {
        paragraph.AppendChild(paragraphProperties);
    }

    var cursor = 0;
    foreach (Match match in matches)
    {
        if (match.Index > cursor)
        {
            AppendTextRun(paragraph, chars, cursor, match.Index - cursor);
        }

        var tag = match.Groups[1].Value;
        var props = chars[match.Index].Properties?.CloneNode(true) as RunProperties;
        paragraph.AppendChild(CreatePlainTextControl(tag, tag, props, ref nextId));
        cursor = match.Index + match.Length;
    }

    if (cursor < chars.Count)
    {
        AppendTextRun(paragraph, chars, cursor, chars.Count - cursor);
    }
}

static List<CharInfo> FlattenParagraphText(Paragraph paragraph)
{
    var chars = new List<CharInfo>();
    foreach (var run in paragraph.Elements<Run>())
    {
        var props = run.RunProperties?.CloneNode(true) as RunProperties;
        foreach (var text in run.Elements<Text>())
        {
            foreach (var character in text.Text ?? string.Empty)
            {
                chars.Add(new CharInfo(character, props));
            }
        }
    }

    return chars;
}

static void AppendTextRun(Paragraph paragraph, List<CharInfo> chars, int start, int length)
{
    if (length <= 0)
    {
        return;
    }

    var text = new StringBuilder(length);
    for (var i = 0; i < length; i++)
    {
        text.Append(chars[start + i].Character);
    }

    var run = new Run();
    if (chars[start].Properties is not null)
    {
        run.RunProperties = chars[start].Properties!.CloneNode(true) as RunProperties;
    }

    var value = text.ToString();
    var textElement = new Text(value);
    if (value.StartsWith(' ') || value.EndsWith(' '))
    {
        textElement.Space = SpaceProcessingModeValues.Preserve;
    }

    run.AppendChild(textElement);
    paragraph.AppendChild(run);
}

static SdtRun CreatePlainTextControl(string tag, string displayText, RunProperties? runProperties, ref int nextId)
{
    var run = new Run();
    if (runProperties is not null)
    {
        run.RunProperties = runProperties.CloneNode(true) as RunProperties;
    }

    run.AppendChild(new Text(displayText));

    return new SdtRun(
        new SdtProperties(
            new SdtAlias { Val = tag },
            new Tag { Val = tag },
            new SdtId { Val = nextId++ },
            new SdtContentText()),
        new SdtContentRun(run));
}

static void WrapTableRowInRepeatingSection(Body body, string sectionTag, ref int nextId)
{
    var templateRow = body.Descendants<TableRow>()
        .FirstOrDefault(row =>
            row.Descendants<Tag>().Any(tag =>
                string.Equals(tag.Val?.Value, "Col1", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(tag.Val?.Value, "Col2", StringComparison.OrdinalIgnoreCase)));

    if (templateRow is null)
    {
        throw new InvalidOperationException("Could not find a table row containing Col1/Col2 content controls.");
    }

    var parent = templateRow.Parent
        ?? throw new InvalidOperationException("Template table row has no parent.");

    var itemId = nextId++;
    var sectionId = nextId++;

    var repeatingItem = new SdtRow(
        new SdtProperties(
            new SdtId { Val = itemId },
            new W15.SdtRepeatedSectionItem()),
        new SdtContentRow(templateRow.CloneNode(true)));

    var repeatingSection = new SdtRow(
        new SdtProperties(
            new SdtAlias { Val = sectionTag },
            new Tag { Val = sectionTag },
            new SdtId { Val = sectionId },
            new W15.SdtRepeatedSection()),
        new SdtContentRow(repeatingItem));

    parent.InsertBefore(repeatingSection, templateRow);
    templateRow.Remove();
}

readonly record struct CharInfo(char Character, RunProperties? Properties);
