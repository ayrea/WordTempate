using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using W15 = DocumentFormat.OpenXml.Office2013.Word;

namespace WordTempate.Templating;

internal sealed record ProcessResult(
    IReadOnlyList<string> FilledTags,
    IReadOnlyList<string> MissingTags,
    IReadOnlyList<string> UnusedProperties,
    bool RepeatingSectionFilled,
    bool TableRemoved);

internal static class DocxTemplateProcessor
{
    public static ProcessResult Process(
        string templatePath,
        string outputPath,
        object fields,
        string sectionTag,
        IEnumerable<object>? rows,
        bool keepContentControls = false)
    {
        var outputDirectory = Path.GetDirectoryName(outputPath);
        if (!string.IsNullOrWhiteSpace(outputDirectory))
        {
            Directory.CreateDirectory(outputDirectory);
        }

        File.Copy(templatePath, outputPath, overwrite: true);

        var fieldValues = PropertyMap.FromObject(fields);
        var rowValues = PropertyMap.FromObjects(rows);
        var filledTags = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var repeatingSectionFilled = false;
        var tableRemoved = false;

        using (var document = WordprocessingDocument.Open(outputPath, true))
        {
            foreach (var root in GetEditableRoots(document))
            {
                var sectionResult = RepeatingSectionFiller.Fill(root, sectionTag, rowValues);
                if (sectionResult.SectionFound)
                {
                    repeatingSectionFilled = true;
                }

                if (sectionResult.TableRemoved)
                {
                    tableRemoved = true;
                }

                foreach (var tag in ContentControlFiller.Fill(root, fieldValues))
                {
                    filledTags.Add(tag);
                }

                if (!keepContentControls)
                {
                    UnwrapContentControls(root);
                }
            }

            document.MainDocumentPart?.Document?.Save();
        }

        var repeatingInnerTags = CollectTagsInsideRepeatingSection(templatePath, sectionTag);
        var templateTags = CollectTemplateTags(templatePath, sectionTag);
        var missingTags = templateTags
            .Where(tag => !filledTags.Contains(tag) && !repeatingInnerTags.Contains(tag))
            .OrderBy(tag => tag, StringComparer.OrdinalIgnoreCase)
            .ToList();

        var usedRowProperties = rowValues
            .SelectMany(row => row.Keys)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToHashSet(StringComparer.OrdinalIgnoreCase);

        var unusedProperties = fieldValues.Keys
            .Where(key => !filledTags.Contains(key) && !usedRowProperties.Contains(key))
            .OrderBy(key => key, StringComparer.OrdinalIgnoreCase)
            .ToList();

        return new ProcessResult(
            filledTags.OrderBy(tag => tag, StringComparer.OrdinalIgnoreCase).ToList(),
            missingTags,
            unusedProperties,
            repeatingSectionFilled,
            tableRemoved);
    }

    private static IEnumerable<OpenXmlElement> GetEditableRoots(WordprocessingDocument document)
    {
        if (document.MainDocumentPart?.Document?.Body is { } body)
        {
            yield return body;
        }

        if (document.MainDocumentPart is null)
        {
            yield break;
        }

        foreach (var headerPart in document.MainDocumentPart.HeaderParts)
        {
            if (headerPart.Header is not null)
            {
                yield return headerPart.Header;
            }
        }

        foreach (var footerPart in document.MainDocumentPart.FooterParts)
        {
            if (footerPart.Footer is not null)
            {
                yield return footerPart.Footer;
            }
        }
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

    private static HashSet<string> CollectTemplateTags(string templatePath, string sectionTag)
    {
        var tags = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        using var document = WordprocessingDocument.Open(templatePath, false);
        if (document.MainDocumentPart?.Document?.Body is not { } body)
        {
            return tags;
        }

        foreach (var tag in body.Descendants<Tag>())
        {
            var value = tag.Val?.Value;
            if (!string.IsNullOrWhiteSpace(value) &&
                !string.Equals(value, sectionTag, StringComparison.OrdinalIgnoreCase))
            {
                tags.Add(value);
            }
        }

        return tags;
    }

    private static HashSet<string> CollectTagsInsideRepeatingSection(string templatePath, string sectionTag)
    {
        var tags = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        using var document = WordprocessingDocument.Open(templatePath, false);
        if (document.MainDocumentPart?.Document?.Body is not { } body)
        {
            return tags;
        }

        var section = body.Descendants<SdtElement>()
            .FirstOrDefault(control =>
                control.SdtProperties?.GetFirstChild<W15.SdtRepeatedSection>() is not null &&
                string.Equals(
                    control.SdtProperties?.GetFirstChild<Tag>()?.Val?.Value,
                    sectionTag,
                    StringComparison.OrdinalIgnoreCase));

        if (section is null)
        {
            return tags;
        }

        foreach (var tag in section.Descendants<Tag>())
        {
            var value = tag.Val?.Value;
            if (!string.IsNullOrWhiteSpace(value) &&
                !string.Equals(value, sectionTag, StringComparison.OrdinalIgnoreCase))
            {
                tags.Add(value);
            }
        }

        return tags;
    }
}
