using System.Reflection;

namespace WordTempate.Templating;

internal static class PropertyMap
{
    public static IReadOnlyDictionary<string, string> FromObject(object source)
    {
        var values = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        foreach (var property in source.GetType().GetProperties(BindingFlags.Instance | BindingFlags.Public))
        {
            if (property.GetIndexParameters().Length > 0)
            {
                continue;
            }

            var raw = property.GetValue(source);
            values[property.Name] = raw?.ToString() ?? string.Empty;
        }

        return values;
    }

    public static IReadOnlyList<IReadOnlyDictionary<string, string>> FromObjects(IEnumerable<object>? sources) =>
        sources?.Select(FromObject).ToList() ?? [];
}
