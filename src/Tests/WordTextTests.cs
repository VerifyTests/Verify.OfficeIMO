using System.IO.Compression;

public class WordTextTests
{
    // The main part can have any name, part names are not case sensitive, and markup may be indented. A
    // run that is only a space is text, while the space between elements is not.
    [Test]
    public Task Paragraphs()
    {
        var stream = Build(
            """
            <w:p>
              <w:r><w:t>Three</w:t></w:r>
              <w:r><w:t> </w:t></w:r>
              <w:r><w:t>runs</w:t></w:r>
            </w:p>
            <w:p/>
            <w:tbl>
              <w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr>
            </w:tbl>
            <w:sdt>
              <w:sdtContent><w:p><w:r><w:t>Content &amp; control</w:t></w:r></w:p></w:sdtContent>
            </w:sdt>
            """);
        return Verify(stream, "docx")
            .ExcludeTargets("docx")
            .ExcludeDerivedTargets("png");
    }

    static MemoryStream Build(string body)
    {
        var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true))
        {
            AddEntry(
                archive,
                "[Content_Types].xml",
                """
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/word/document2.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                </Types>
                """);
            AddEntry(
                archive,
                "_rels/.rels",
                """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="/Word/Document2.xml"/>
                </Relationships>
                """);
            AddEntry(
                archive,
                "word/document2.xml",
                $"""
                 <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                   <w:body>{body}</w:body>
                 </w:document>
                 """);
        }

        stream.Position = 0;
        return stream;
    }

    static void AddEntry(ZipArchive archive, string name, string content)
    {
        using var writer = new StreamWriter(archive.CreateEntry(name).Open());
        writer.Write(content);
    }
}
