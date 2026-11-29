using System.Text.Json;

namespace WordTempate.Templating;

internal sealed record JsonTemplateDataResult(
    IReadOnlyDictionary<string, string> FieldValues,
    IReadOnlyDictionary<string, IReadOnlyList<IReadOnlyDictionary<string, string>>> SectionRows,
    IReadOnlyList<string> UnmatchedFields,
    IReadOnlyList<string> UnusedJsonProperties,
    IReadOnlyList<string> Warnings);

internal static class JsonTemplateData
{
    public static JsonTemplateDataResult Build(JsonElement root, TemplateSchema schema)
    {
        if (root.ValueKind != JsonValueKind.Object)
        {
            throw new ArgumentException("JSON root must be an object.", nameof(root));
        }

        var properties = new Dictionary<string, JsonElement>(StringComparer.OrdinalIgnoreCase);
        foreach (var property in root.EnumerateObject())
        {
            properties[property.Name] = property.Value;
        }

        var fieldValues = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var unmatchedFields = new List<string>();
        var warnings = new List<string>();
        var matchedPropertyNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (var field in schema.SimpleFields)
        {
            if (!properties.TryGetValue(field, out var value))
            {
                fieldValues[field] = string.Empty;
                unmatchedFields.Add(field);
                continue;
            }

            matchedPropertyNames.Add(field);
            if (TryConvertScalar(value, out var text))
            {
                fieldValues[field] = text;
            }
            else
            {
                fieldValues[field] = string.Empty;
                warnings.Add($"JSON property '{field}' is not a scalar value; using an empty string.");
            }
        }

        var sectionRows = new Dictionary<string, IReadOnlyList<IReadOnlyDictionary<string, string>>>(
            StringComparer.OrdinalIgnoreCase);

        foreach (var section in schema.RepeatingSections)
        {
            if (!properties.TryGetValue(section.Tag, out var value) || value.ValueKind == JsonValueKind.Null)
            {
                sectionRows[section.Tag] = [];
                unmatchedFields.Add(section.Tag);
                warnings.Add($"Repeating section '{section.Tag}' has no matching JSON array; removing its table.");
                continue;
            }

            matchedPropertyNames.Add(section.Tag);

            if (value.ValueKind != JsonValueKind.Array)
            {
                sectionRows[section.Tag] = [];
                warnings.Add($"JSON property '{section.Tag}' is not an array; removing its table.");
                continue;
            }

            var rows = new List<IReadOnlyDictionary<string, string>>();
            var index = 0;
            foreach (var element in value.EnumerateArray())
            {
                if (element.ValueKind != JsonValueKind.Object)
                {
                    warnings.Add($"Items[{index}] in '{section.Tag}' is not an object and was skipped.");
                    index++;
                    continue;
                }

                var rowProperties = new Dictionary<string, JsonElement>(StringComparer.OrdinalIgnoreCase);
                foreach (var property in element.EnumerateObject())
                {
                    rowProperties[property.Name] = property.Value;
                }

                var row = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                foreach (var fieldTag in section.FieldTags)
                {
                    if (!rowProperties.TryGetValue(fieldTag, out var fieldValue))
                    {
                        row[fieldTag] = string.Empty;
                        continue;
                    }

                    if (TryConvertScalar(fieldValue, out var text))
                    {
                        row[fieldTag] = text;
                    }
                    else
                    {
                        row[fieldTag] = string.Empty;
                        warnings.Add($"Items[{index}].{fieldTag} in '{section.Tag}' is not a scalar value; using an empty string.");
                    }
                }

                rows.Add(row);
                index++;
            }

            sectionRows[section.Tag] = rows;
        }

        var knownTags = new HashSet<string>(schema.SimpleFields, StringComparer.OrdinalIgnoreCase);
        foreach (var section in schema.RepeatingSections)
        {
            knownTags.Add(section.Tag);
        }

        var unusedJsonProperties = properties.Keys
            .Where(name => !knownTags.Contains(name))
            .OrderBy(name => name, StringComparer.OrdinalIgnoreCase)
            .ToList();

        return new JsonTemplateDataResult(
            fieldValues,
            sectionRows,
            unmatchedFields.OrderBy(name => name, StringComparer.OrdinalIgnoreCase).ToList(),
            unusedJsonProperties,
            warnings);
    }

    private static bool TryConvertScalar(JsonElement value, out string text)
    {
        switch (value.ValueKind)
        {
            case JsonValueKind.String:
                text = value.GetString() ?? string.Empty;
                return true;
            case JsonValueKind.Number:
                text = value.GetRawText();
                return true;
            case JsonValueKind.True:
                text = "true";
                return true;
            case JsonValueKind.False:
                text = "false";
                return true;
            case JsonValueKind.Null:
                text = string.Empty;
                return true;
            default:
                text = string.Empty;
                return false;
        }
    }
}
