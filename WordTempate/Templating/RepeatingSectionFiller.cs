using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using W15 = DocumentFormat.OpenXml.Office2013.Word;

namespace WordTempate.Templating;

internal sealed record RepeatingSectionResult(bool SectionFound, bool TableRemoved);

internal static class RepeatingSectionFiller
{
    private static int _nextId = Random.Shared.Next(100000000, 2000000000);

    public static RepeatingSectionResult Fill(
        OpenXmlElement scope,
        string sectionTag,
        IEnumerable<IReadOnlyDictionary<string, string>>? items)
    {
        var section = FindRepeatingSection(scope, sectionTag);
        if (section is null)
        {
            return new RepeatingSectionResult(SectionFound: false, TableRemoved: false);
        }

        var content = GetContentElement(section);
        if (content is null)
        {
            return new RepeatingSectionResult(SectionFound: false, TableRemoved: false);
        }

        var templateItem = content.Elements<SdtElement>()
            .FirstOrDefault(IsRepeatingSectionItem);
        if (templateItem is null)
        {
            return new RepeatingSectionResult(SectionFound: false, TableRemoved: false);
        }

        var itemList = items?.ToList() ?? [];
        if (itemList.Count == 0)
        {
            RemoveTableOrSection(section);
            return new RepeatingSectionResult(SectionFound: true, TableRemoved: true);
        }

        foreach (var itemValues in itemList)
        {
            var clone = (SdtElement)templateItem.CloneNode(true);
            AssignNewIds(clone);
            ContentControlFiller.Fill(clone, itemValues);
            content.InsertBefore(clone, templateItem);
        }

        templateItem.Remove();
        return new RepeatingSectionResult(SectionFound: true, TableRemoved: false);
    }

    private static void RemoveTableOrSection(SdtElement section)
    {
        var table = section.Ancestors<Table>().FirstOrDefault();
        if (table is not null)
        {
            var followingParagraph = table.NextSibling<Paragraph>();
            table.Remove();

            // Word often leaves a blank paragraph after a table; remove it if empty.
            if (followingParagraph is not null && IsEmptyParagraph(followingParagraph))
            {
                followingParagraph.Remove();
            }

            return;
        }

        section.Remove();
    }

    private static bool IsEmptyParagraph(Paragraph paragraph)
    {
        var text = string.Concat(paragraph.Descendants<Text>().Select(t => t.Text));
        return string.IsNullOrWhiteSpace(text) && !paragraph.Descendants<SdtElement>().Any();
    }

    private static SdtElement? FindRepeatingSection(OpenXmlElement scope, string sectionTag) =>
        scope.Descendants<SdtElement>()
            .FirstOrDefault(control =>
                IsRepeatingSection(control) &&
                string.Equals(
                    control.SdtProperties?.GetFirstChild<Tag>()?.Val?.Value,
                    sectionTag,
                    StringComparison.OrdinalIgnoreCase));

    private static void AssignNewIds(OpenXmlElement root)
    {
        foreach (var id in root.Descendants<SdtId>())
        {
            id.Val = Interlocked.Increment(ref _nextId);
        }

        var rootId = (root as SdtElement)?.SdtProperties?.GetFirstChild<SdtId>();
        if (rootId is not null)
        {
            rootId.Val = Interlocked.Increment(ref _nextId);
        }
    }

    private static OpenXmlElement? GetContentElement(SdtElement control) =>
        control.ChildElements.FirstOrDefault(child =>
            child is SdtContentRun or SdtContentBlock or SdtContentRow or SdtContentCell);

    private static bool IsRepeatingSection(SdtElement control) =>
        control.SdtProperties?.GetFirstChild<W15.SdtRepeatedSection>() is not null;

    private static bool IsRepeatingSectionItem(SdtElement control) =>
        control.SdtProperties?.GetFirstChild<W15.SdtRepeatedSectionItem>() is not null;
}
