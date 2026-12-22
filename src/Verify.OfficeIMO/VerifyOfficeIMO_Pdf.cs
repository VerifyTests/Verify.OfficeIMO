namespace VerifyTests;

public static partial class VerifyOfficeIMO
{
    static void RegisterPdf()
    {
        VerifierSettings.RegisterStreamConverter(
            "pdf",
            (_, stream, context) => Loaded(PdfDocument.Load(stream), context, ConvertRead));
        VerifierSettings.RegisterFileConverter<PdfDocument>(Convert);
    }

    // A document is what is authored, so it is saved as the pdf, then read back for the rest
    static ConversionResult Convert(PdfDocument document, IReadOnlyDictionary<string, object> context)
    {
        var bytes = document.ToBytes();
        var result = Loaded(PdfDocument.Load(new MemoryStream(bytes)), context, ConvertRead);
        return new(result.Info, Source("pdf", bytes, context), result.Targets.ToList());
    }

    static ConversionResult ConvertRead(PdfDocument document, IReadOnlyDictionary<string, object> context)
    {
        var properties = document.Properties;
        var pages = document.Pages;
        var info = new
        {
            properties.Title,
            properties.Author,
            properties.Subject,
            properties.Keywords,
            PageCount = pages.Count
        };

        var derived = Pages(
            context,
            pages.Count,
            _ => pages[_].ExtractText(),
            Rendered(() => document.ToImages(Render(new PdfImageExportOptions()))));
        return new(info, derived);
    }
}
