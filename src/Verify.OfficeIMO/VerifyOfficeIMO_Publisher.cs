namespace VerifyTests;

public static partial class VerifyOfficeIMO
{
    static void RegisterPublisher()
    {
        VerifierSettings.RegisterStreamConverter(
            "pub",
            (_, stream, context) => Loaded(PublisherDocument.Load(stream), context, Convert));
        VerifierSettings.RegisterFileConverter<PublisherDocument>(Convert);
    }

    // OfficeIMO reads Publisher documents but does not write them, so there is no document to verify,
    // only what was read
    static ConversionResult Convert(PublisherDocument document, IReadOnlyDictionary<string, object> context)
    {
        var pages = document.Pages;
        var stories = document.TextStories.ToDictionary(_ => _.Id, _ => _.Text);
        var info = new
        {
            Pages = pages
                .Select(_ => new
                {
                    Name = NullIfEmpty(_.Name),
                    _.Width,
                    _.Height
                })
                .ToList(),
            Images = document.ImageAssets.Count
        };

        var derived = Pages(
            context,
            pages.Count,
            _ => string.Join(
                "\n",
                pages[_].TextFrames
                    .OrderBy(_ => _.Order)
                    .Select(_ => _.StoryId)
                    .Distinct()
                    .Select(_ => stories.GetValueOrDefault(_, ""))),
            _ => pages[_].CreateDrawing().ToImage(Render(new OfficeImageExportOptions())).Bytes);
        return new(info, derived);
    }
}
