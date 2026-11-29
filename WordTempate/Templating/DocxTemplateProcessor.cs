using System.Text.Json;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace WordTempate.Templating;

internal sealed record SectionProcessResult(string Tag, int RowCount, bool TableRemoved);

internal sealed record ProcessResult(
    IReadOnlyList<string> FilledFields,
    IReadOnlyList<string> UnmatchedFields,
    IReadOnlyList<SectionProcessResult> Sections,
    IReadOnlyList<string> UnusedJsonProperties,
    IReadOnlyList<string> Warnings);

internal static class DocxTemplateProcessor
{
    public static ProcessResult Process(
        string templatePath,
        string outputPath,
        JsonElement data,
        bool keepContentControls = false)
    {
        var outputDirectory = Path.GetDirectoryName(outputPath);
        if (!string.IsNullOrWhiteSpace(outputDirectory))
        {
            Directory.CreateDirectory(outputDirectory);
        }

        File.Copy(templatePath, outputPath, overwrite: true);

        using var document = WordprocessingDocument.Open(outputPath, true);
        var schema = TemplateFieldScanner.Scan(document);
        var dataResult = JsonTemplateData.Build(data, schema);
        var filledFields = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var sectionResults = new List<SectionProcessResult>();

        foreach (var root in DocumentRoots.GetEditableRoots(document))
        {
            foreach (var section in schema.RepeatingSections)
            {
                dataResult.SectionRows.TryGetValue(section.Tag, out var rows);
                rows ??= [];

                var sectionResult = RepeatingSectionFiller.Fill(root, section.Tag, rows);
                if (sectionResult.SectionFound)
                {
                    sectionResults.Add(new SectionProcessResult(
                        section.Tag,
                        rows.Count,
                        sectionResult.TableRemoved));
                }
            }

            foreach (var tag in ContentControlFiller.Fill(
                         root,
                         dataResult.FieldValues,
                         skipControlsInsideRepeatingSections: true))
            {
                filledFields.Add(tag);
            }

            if (!keepContentControls)
            {
                UnwrapContentControls(root);
            }
        }

        document.MainDocumentPart?.Document?.Save();

        return new ProcessResult(
            filledFields.OrderBy(tag => tag, StringComparer.OrdinalIgnoreCase).ToList(),
            dataResult.UnmatchedFields,
            sectionResults,
            dataResult.UnusedJsonProperties,
            dataResult.Warnings);
    }

    private static void UnwrapContentControls(OpenXmlElement root)
    {
        while (true)
        {
            var control = root.Descendants<SdtElement>()
                .FirstOrDefault(candidate => !candidate.Descendants<SdtElement>().Any());

            if (control is null)
            {
                break;
            }

            var content = control.ChildElements.FirstOrDefault(child =>
                child is SdtContentRun or SdtContentBlock or SdtContentRow or SdtContentCell);

            if (content is null || control.Parent is null)
            {
                control.Remove();
                continue;
            }

            foreach (var child in content.ChildElements.ToList())
            {
                control.InsertBeforeSelf(child.CloneNode(true));
            }

            control.Remove();
        }
    }
}
