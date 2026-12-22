public class FormatTests
{
    #region VisioDocument

    [Test]
    public Task Visio()
    {
        var document = VisioDocument.Create();
        document.Properties.Title = "The Title";
        var page = document.AddPage("First");
        var shape = page.AddRectangle(
            OfficeLength.Inches(1),
            OfficeLength.Inches(1),
            OfficeLength.Inches(2),
            OfficeLength.Inches(1));
        shape.Text = "Hello World";
        return Verify(document);
    }

    #endregion

    [Test]
    public Task Pdf()
    {
        var document = PdfDocument.Create(
            _ => _.Content(_ => _
                .H1("Hello World")
                .Paragraph("Second paragraph")),
            AptosPdfOptions());
        document.UpdateProperties(
            new()
            {
                Title = "The Title"
            });
        return Verify(document);
    }

    // A generated pdf embeds the theme font installed on the machine (Aptos only where Office is
    // installed, otherwise a fallback such as Calibri). VerifyOfficeIMO.Fonts applies only to
    // rendering, so the pdf is given the repo's Aptos files to be the same everywhere.
    static PdfCreateOptions AptosPdfOptions()
    {
        var directory = ProjectFiles.ProjectDirectory + ".." + "Fonts";
        return new PdfCreateOptions()
            .FontFamily(
                "Aptos",
                File.ReadAllBytes(directory + "Aptos_400.ttf"),
                File.ReadAllBytes(directory + "Aptos_700.ttf"),
                File.ReadAllBytes(directory + "Aptos_400_Italic.ttf"),
                File.ReadAllBytes(directory + "Aptos_700_Italic.ttf"));
    }

    [Test]
    public Task Odt()
    {
        var document = OdtDocument.Create();
        document.Properties.Title = "The Title";
        document.AddParagraph("Hello World");
        document.AddParagraph("Second paragraph");
        return Verify(document);
    }

    [Test]
    public Task Ods()
    {
        var document = OdsDocument.Create();
        var sheet = document.AddSheet("Data");
        sheet.Cell(0, 0).Text("ID");
        sheet.Cell(0, 1).Text("Name");
        sheet.Cell(1, 0).Text("1");
        sheet.Cell(1, 1).Text("John, Doe");
        return Verify(document);
    }

    [Test]
    public Task Rtf()
    {
        var document = RtfDocument.Create();
        document.Properties.Title = "The Title";
        document.AddParagraph("Hello World");
        document.AddParagraph("Second paragraph");
        return Verify(document);
    }

    [Test]
    public Task Epub()
    {
        var publication = EpubPublication.Create(
            new()
            {
                Title = "The Title",
                Identifier = "urn:uuid:8b0c3c55-3a8f-4f4b-9d6c-1f0f6d6c1a11"
            });
        publication.AddChapter("c1", "chapter1.xhtml", "Chapter One", "<p>Hello World</p>");
        publication.AddChapter("c2", "chapter2.xhtml", "Chapter Two", "<p>Second chapter</p>");
        return Verify(publication);
    }

    [Test]
    public Task Email()
    {
        var document = EmailDocument.Create();
        document.Subject = "The Subject";
        document.From = new("from@example.com", "From Name");
        document.Date = new DateTimeOffset(2026, 1, 2, 3, 4, 5, TimeSpan.Zero);
        document.MessageId = "<message@example.com>";
        document.AddRecipient(new(EmailRecipientKind.To, new("to@example.com")));
        document.Body.Text = "Hello World";
        return Verify(document);
    }

    // an address group is flattened when the message is written as eml
    [Test]
    public Task EmailWithAddressGroup()
    {
        var eml = """
                  From: from@example.com
                  To: Team: one@example.com, two@example.com;
                  Subject: The Subject
                  Date: Fri, 02 Jan 2026 03:04:05 +0000
                  Message-ID: <message@example.com>
                  Content-Type: text/plain

                  Hello World
                  """;
        return Verify(new MemoryStream(Encoding.UTF8.GetBytes(eml.ReplaceLineEndings("\r\n"))), "eml");
    }

    [Test]
    public Task Mhtml()
    {
        var document = MhtmlDocument.Create(
            "<html><body><h1>Hello World</h1><p>Second paragraph</p></body></html>",
            new()
            {
                ContentLocation = "https://example.com/page.html",
                Subject = "The Subject"
            });
        return Verify(document);
    }

    [Test]
    public Task OneNote()
    {
        var section = OneNoteSection.Create(
            new()
            {
                Name = "Section"
            });
        var page = new OneNotePage
        {
            Title = "The Page"
        };
        var outline = new OneNoteOutline();
        var paragraph = new OneNoteParagraph();
        paragraph.AddRun(
            new()
            {
                Text = "Hello World"
            });
        outline.AddChild(paragraph);
        page.AddOutline(outline);
        section.AddPage(page);
        return Verify(section);
    }

    [Test]
    public Task Project()
    {
        using var document = ProjectDocument.Create();
        document.Properties.Title = "The Title";
        document.Settings.StartDate = new(2026, 10, 5, 8, 0, 0);
        document.Calendar = document.Calendars.AddStandardWorkingWeek();
        var summary = document.Tasks.AddSummary("Delivery");
        var design = summary.Children.Add("Design");
        design.Duration = ProjectDuration.WorkingDays(3);
        var build = summary.Children.Add("Build");
        build.Duration = ProjectDuration.WorkingDays(5);
        document.Dependencies.Add(design, build);
        return Verify(document);
    }

    [Test]
    public Task PublisherFile() =>
        VerifyFile("Samples/Simple.pub");

    [Test]
    public Task DjVuFile() =>
        VerifyFile("Samples/unicode.djvu");

    [Test]
    public Task AccessFile() =>
        VerifyFile("Samples/catalog-scaffold.accdb");

    [Test]
    public Task KeynoteFile() =>
        VerifyFile("Samples/keynote-created-v15.4.key");

    [Test]
    public Task XpsFile() =>
        VerifyFile("Samples/Test_Document.xps")
            .PagesToInclude(1);

    [Test]
    public Task ProjectFile() =>
        VerifyFile("Samples/delivery.mpp");
}
