using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;

namespace WordTempate.Templating;

internal static class DocumentRoots
{
    public static IEnumerable<OpenXmlElement> GetEditableRoots(WordprocessingDocument document)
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
}
