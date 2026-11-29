using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using W15 = DocumentFormat.OpenXml.Office2013.Word;

namespace WordTempate.Templating;

internal static class ContentControlFiller
{
    public static IReadOnlyList<string> Fill(
        OpenXmlElement scope,
        IReadOnlyDictionary<string, string> values,
        bool skipControlsInsideRepeatingSections = false)
    {
        var filledTags = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (var control in scope.Descendants<SdtElement>().ToList())
        {
            var tag = control.SdtProperties?.GetFirstChild<Tag>()?.Val?.Value;
            if (string.IsNullOrWhiteSpace(tag) || !values.TryGetValue(tag, out var value))
            {
                continue;
            }

            if (IsRepeatingSection(control) || IsRepeatingSectionItem(control))
            {
                continue;
            }

            if (skipControlsInsideRepeatingSections && IsInsideRepeatingSection(control))
            {
                continue;
            }

            SetControlText(control, value);
            filledTags.Add(tag);
        }

        return filledTags.OrderBy(tag => tag, StringComparer.OrdinalIgnoreCase).ToList();
    }

    public static void SetControlText(SdtElement control, string value)
    {
        control.SdtProperties?.GetFirstChild<ShowingPlaceholder>()?.Remove();

        var content = GetContentElement(control);
        if (content is null)
        {
            return;
        }

        var firstRun = content.Descendants<Run>().FirstOrDefault();
        var runProperties = firstRun?.RunProperties?.CloneNode(true) as RunProperties;

        foreach (var existingRun in content.Descendants<Run>().ToList())
        {
            existingRun.Remove();
        }

        var newRun = new Run();
        if (runProperties is not null)
        {
            newRun.RunProperties = runProperties;
        }

        var text = new Text(value);
        if (value.Length > 0 && (value[0] == ' ' || value[^1] == ' '))
        {
            text.Space = SpaceProcessingModeValues.Preserve;
        }

        newRun.AppendChild(text);

        var paragraph = content.Descendants<Paragraph>().FirstOrDefault();
        if (paragraph is not null)
        {
            paragraph.AppendChild(newRun);
            return;
        }

        content.AppendChild(newRun);
    }

    private static OpenXmlElement? GetContentElement(SdtElement control) =>
        control.ChildElements.FirstOrDefault(child =>
            child is SdtContentRun or SdtContentBlock or SdtContentRow or SdtContentCell);

    private static bool IsInsideRepeatingSection(OpenXmlElement control) =>
        control.Ancestors<SdtElement>().Any(IsRepeatingSection);

    private static bool IsRepeatingSection(SdtElement control) =>
        control.SdtProperties?.GetFirstChild<W15.SdtRepeatedSection>() is not null;

    private static bool IsRepeatingSectionItem(SdtElement control) =>
        control.SdtProperties?.GetFirstChild<W15.SdtRepeatedSectionItem>() is not null;
}
