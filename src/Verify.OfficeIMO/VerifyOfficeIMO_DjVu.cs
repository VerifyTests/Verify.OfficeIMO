namespace VerifyTests;

public static partial class VerifyOfficeIMO
{
    static void RegisterDjVu()
    {
        VerifierSettings.RegisterStreamConverter(
            "djvu",
            (_, stream, context) => Loaded(DjVuDocument.Load(stream), context, Convert));
        VerifierSettings.RegisterFileConverter<DjVuDocument>(Convert);
    }

    // OfficeIMO reads DjVu but does not write it, so there is no document to verify, only what was read
    static ConversionResult Convert(DjVuDocument document, IReadOnlyDictionary<string, object> context)
    {
        var pages = document.Pages;
        var info = new
        {
            Pages = pages
                .Select(_ => new
                {
                    Title = NullIfEmpty(_.Title),
                    _.Width,
                    _.Height,
                    _.Dpi
                })
                .ToList(),
            Bookmarks = document.Bookmarks.Select(_ => _.Title).ToList()
        };

        // A page is a scan, so is rendered at the resolution it was scanned at, rather than at the
        // 96 dpi that Scale 1 means
        var derived = Pages(
            context,
            pages.Count,
            _ => pages[_].GetText().Text,
            _ => pages[_]
                .ToImage(
                    Render(
                        new DjVuImageExportOptions
                        {
                            Scale = pages[_].Dpi / 96d
                        }))
                .Bytes);
        return new(info, derived);
    }
}
