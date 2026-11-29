using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using W15 = DocumentFormat.OpenXml.Office2013.Word;

namespace WordTempate.Templating;

internal sealed record RepeatingSectionSchema(
    string Tag,
    IReadOnlyList<string> FieldTags);

internal sealed record TemplateSchema(
    IReadOnlyList<string> SimpleFields,
    IReadOnlyList<RepeatingSectionSchema> RepeatingSections);

internal static class TemplateFieldScanner
{
    public static TemplateSchema Scan(WordprocessingDocument document)
    {
        var simpleFields = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var sections = new List<RepeatingSectionSchema>();
        var seenSectionTags = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (var root in DocumentRoots.GetEditableRoots(document))
        {
            foreach (var control in root.Descendants<SdtElement>())
            {
                if (IsRepeatingSection(control))
                {
                    var sectionTag = GetTag(control);
                    if (string.IsNullOrWhiteSpace(sectionTag) || !seenSectionTags.Add(sectionTag))
                    {
                        continue;
                    }

                    var innerTags = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    foreach (var inner in control.Descendants<SdtElement>())
                    {
                        if (ReferenceEquals(inner, control) ||
                            IsRepeatingSection(inner) ||
                            IsRepeatingSectionItem(inner))
                        {
                            continue;
                        }

                        var innerTag = GetTag(inner);
                        if (!string.IsNullOrWhiteSpace(innerTag))
                        {
                            innerTags.Add(innerTag);
                        }
                    }

                    sections.Add(new RepeatingSectionSchema(
                        sectionTag,
                        innerTags.OrderBy(tag => tag, StringComparer.OrdinalIgnoreCase).ToList()));
                    continue;
                }

                if (IsRepeatingSectionItem(control) || IsInsideRepeatingSection(control))
                {
                    continue;
                }

                var tag = GetTag(control);
                if (!string.IsNullOrWhiteSpace(tag))
                {
                    simpleFields.Add(tag);
                }
            }
        }

        return new TemplateSchema(
            simpleFields.OrderBy(tag => tag, StringComparer.OrdinalIgnoreCase).ToList(),
            sections);
    }

    private static string? GetTag(SdtElement control) =>
        control.SdtProperties?.GetFirstChild<Tag>()?.Val?.Value;

    private static bool IsInsideRepeatingSection(OpenXmlElement control) =>
        control.Ancestors<SdtElement>().Any(IsRepeatingSection);

    private static bool IsRepeatingSection(SdtElement control) =>
        control.SdtProperties?.GetFirstChild<W15.SdtRepeatedSection>() is not null;

    private static bool IsRepeatingSectionItem(SdtElement control) =>
        control.SdtProperties?.GetFirstChild<W15.SdtRepeatedSectionItem>() is not null;
}
