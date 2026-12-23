static class WordText
{
    // WordDocument.Paragraphs has an entry for each run and leaves out those in tables, so the text is
    // read from the markup of a saved docx
    public static List<string> ReadParagraphs(Stream docx)
    {
        using var archive = new ZipArchive(docx, ZipArchiveMode.Read, leaveOpen: true);
        var mainPart = ReadPart(archive, "_rels/.rels")
            .Elements()
            .Single(_ => _.Attribute("Type")!.Value.EndsWith("/officeDocument"))
            .Attribute("Target")!
            .Value;
        var document = ReadPart(archive, mainPart.TrimStart('/'));

        // transitional and strict documents have different namespaces
        var word = document.Name.Namespace;
        return document
            .Elements(word + "body")
            .Descendants(word + "p")
            .Select(InnerText)
            .ToList();
    }

    // Only from the innermost elements, so the whitespace that indents the markup is left out, while a
    // run that is only a space is kept
    static string InnerText(XElement paragraph) =>
        string.Concat(
            paragraph
                .Descendants()
                .Where(_ => !_.HasElements)
                .Select(_ => _.Value));

    // part names are not case sensitive
    static XElement ReadPart(ZipArchive archive, string name)
    {
        var entry = archive.Entries.Single(_ => _.FullName.Equals(name, StringComparison.OrdinalIgnoreCase));
        using var stream = entry.Open();
        return XElement.Load(stream, LoadOptions.PreserveWhitespace);
    }
}
