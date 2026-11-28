using WordTempate.Models;

namespace WordTempate;

internal static class SampleData
{
    public static PersonDetails CreatePerson() => new("Smith", "Jane");

    public static TableItem[] CreateTableItems() =>
    [
        new("1", "Widget A"),
        new("2", "Widget B"),
        new("3", "Gadget C"),
        new("4", "Component D"),
        new("5", "Assembly E"),
    ];
}
