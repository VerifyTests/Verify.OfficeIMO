namespace VerifyTests;

public static partial class VerifyOfficeIMO
{
    static void RegisterEmail()
    {
        VerifierSettings.RegisterStreamConverter(
            "eml",
            (_, stream, context) => Loaded(EmailDocument.Load(stream), context, Convert));
        VerifierSettings.RegisterStreamConverter(
            "msg",
            (_, stream, context) => Loaded(EmailDocument.Load(stream), context, Convert));
        VerifierSettings.RegisterFileConverter<EmailDocument>(Convert);
    }

    // verified as eml, whatever it was loaded from, since eml is text and so diffs
    static ConversionResult Convert(EmailDocument document, IReadOnlyDictionary<string, object> context)
    {
        var info = new
        {
            document.Subject,
            From = Address(document.From),
            Recipients = document.Recipients
                .Select(_ => $"{_.Kind}: {Address(_.Address)}")
                .ToList(),
            document.Date,
            Attachments = document.Attachments.Select(_ => _.FileName).ToList()
        };

        List<Target> derived = [];
        var text = document.Body.Text;
        if (text != null &&
            !context.IsDerivedTargetExcluded("txt"))
        {
            derived.Add(new("txt", text, "Body"));
        }

        if (document.Body.Html != null &&
            !context.IsDerivedTargetExcluded("html"))
        {
            derived.Add(new("html", document.Body.Html, "Body"));
        }

        if (!context.IsDerivedTargetExcluded("png"))
        {
            derived.Add(new("png", new MemoryStream(document.ToImage(Render(new EmailImageExportOptions())).Bytes), "Body"));
        }

        // eml cannot hold all of a msg, nor an address group as it was written, and is written
        // anyway rather than failing the verification
        var bytes = document.ToBytes(
            new()
            {
                Format = EmailFileFormat.Eml,
                LossPolicy = OfficeLossPolicy.Report
            });
        var source = Source("eml", bytes, context);
        return new(info, source, derived);
    }

    static string? Address(EmailAddress? address)
    {
        if (address == null)
        {
            return null;
        }

        if (string.IsNullOrEmpty(address.DisplayName))
        {
            return address.Address;
        }

        return $"{address.DisplayName} <{address.Address}>";
    }
}
