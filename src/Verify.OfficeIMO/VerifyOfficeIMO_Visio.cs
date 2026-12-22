namespace VerifyTests;

public static partial class VerifyOfficeIMO
{
    static void RegisterVisio()
    {
        VerifierSettings.RegisterStreamConverter(
            "vsdx",
            (_, stream, context) => Loaded(VisioDocument.Load(stream), context, Convert));
        VerifierSettings.RegisterFileConverter<VisioDocument>(Convert);
    }

    static ConversionResult Convert(VisioDocument document, IReadOnlyDictionary<string, object> context)
    {
        var pages = document.Pages;
        var info = new
        {
            document.Properties.Title,
            document.Properties.Author,
            Pages = pages.Select(_ => _.Name).ToList()
        };

        var derived = Pages(
            context,
            pages.Count,
            _ => string.Join(
                "\n",
                pages[_].Shapes
                    .Select(_ => _.Text)
                    .Where(_ => !string.IsNullOrEmpty(_))),
            _ => pages[_].ToImage(Render(new VisioImageExportOptions())).Bytes);
        return new(info, DeterministicSource("vsdx", document.ToBytes(), context), derived);
    }
}
