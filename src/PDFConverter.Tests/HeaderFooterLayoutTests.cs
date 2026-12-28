using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using SkiaSharp;
using Xunit;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace PDFConverter.Tests;

public class HeaderFooterLayoutTests
{
    const double PageWidth = 612, PageHeight = 792, Margin = 72;

    const string Namespaces =
        "xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" "
        + "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" "
        + "xmlns:wp=\"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing\" "
        + "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" "
        + "xmlns:pic=\"http://schemas.openxmlformats.org/drawingml/2006/picture\" "
        + "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" "
        + "xmlns:wps=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"";

    const string Styles =
        "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/>"
        + "<w:rPr><w:sz w:val=\"24\"/></w:rPr></w:style>"
        + "<w:style w:type=\"paragraph\" w:styleId=\"Title\"><w:name w:val=\"Title\"/><w:basedOn w:val=\"Normal\"/>"
        + "<w:pPr><w:jc w:val=\"center\"/></w:pPr></w:style>";

    // One pixel is enough: Word stretches a picture to the extent stored in the drawing.
    static byte[] Pixel()
    {
        using var bitmap = new SKBitmap(1, 1);
        bitmap.Erase(SKColors.Red);
        using var image = SKImage.FromBitmap(bitmap);
        using var encoded = image.Encode(SKEncodedImageFormat.Png, 100);
        return encoded.ToArray();
    }

    static byte[] Build(string body, string? header = null, string? footer = null, string? firstHeader = null)
    {
        using var stream = new MemoryStream();
        using (var document = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.AddNewPart<StyleDefinitionsPart>().Styles = new W.Styles($"<w:styles {Namespaces}>{Styles}</w:styles>");

            var references = AddHeader(main, header, "default") + AddHeader(main, firstHeader, "first");
            if (footer != null)
            {
                var part = main.AddNewPart<FooterPart>();
                part.Footer = new W.Footer($"<w:ftr {Namespaces}>{footer}</w:ftr>");
                references += $"<w:footerReference w:type=\"default\" r:id=\"{main.GetIdOfPart(part)}\"/>";
            }

            main.Document = new W.Document($"<w:document {Namespaces}><w:body>{body}<w:sectPr>{references}"
                + "<w:pgSz w:w=\"12240\" w:h=\"15840\"/>"
                + "<w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:header=\"720\" w:footer=\"720\" w:gutter=\"0\"/>"
                + (firstHeader == null ? "" : "<w:titlePg/>") + "</w:sectPr></w:body></w:document>");
        }
        return stream.ToArray();
    }

    static string AddHeader(MainDocumentPart main, string? content, string type)
    {
        if (content == null) return string.Empty;
        var part = main.AddNewPart<HeaderPart>();
        var image = part.AddImagePart(ImagePartType.Png, "rIdPicture");
        using (var pixel = new MemoryStream(Pixel())) image.FeedData(pixel);
        part.Header = new W.Header($"<w:hdr {Namespaces}>{content}</w:hdr>");
        return $"<w:headerReference w:type=\"{type}\" r:id=\"{main.GetIdOfPart(part)}\"/>";
    }

    static string Text(string text, string properties = "") =>
        $"<w:p><w:pPr>{properties}</w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";

    static string Offset(double points) => $"<wp:posOffset>{(long)(points * 12700)}</wp:posOffset>";

    static string Anchor(string horizontal, string vertical, double width, double height, string graphic, bool behind = false) =>
        $"<w:drawing><wp:anchor distT=\"0\" distB=\"0\" distL=\"0\" distR=\"0\" simplePos=\"0\" relativeHeight=\"1\" behindDoc=\"{(behind ? 1 : 0)}\" "
        + "locked=\"0\" layoutInCell=\"1\" allowOverlap=\"1\"><wp:simplePos x=\"0\" y=\"0\"/>"
        + $"<wp:positionH relativeFrom=\"margin\">{horizontal}</wp:positionH><wp:positionV relativeFrom=\"paragraph\">{vertical}</wp:positionV>"
        + $"<wp:extent cx=\"{(long)(width * 12700)}\" cy=\"{(long)(height * 12700)}\"/><wp:wrapNone/><wp:docPr id=\"1\" name=\"Shape\"/>"
        + $"<wp:cNvGraphicFramePr/><a:graphic>{graphic}</a:graphic></wp:anchor></w:drawing>";

    static string PictureParagraph(double left, double top, double width, double height, bool behind) =>
        "<w:p><w:r>" + Anchor(Offset(left), Offset(top), width, height,
            "<a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/picture\"><pic:pic><pic:nvPicPr>"
            + "<pic:cNvPr id=\"1\" name=\"Picture\"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed=\"rIdPicture\"/>"
            + "<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr/></pic:pic></a:graphicData>", behind) + "</w:r></w:p>";

    static string TextBox(string horizontal, double top, double width, string content) =>
        Anchor(horizontal, Offset(top), width, 60,
            "<a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingShape\"><wps:wsp>"
            + "<wps:cNvSpPr txBox=\"1\"/><wps:spPr/><wps:txbx><w:txbxContent>" + content + "</w:txbxContent></wps:txbx>"
            + "<wps:bodyPr lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\"/></wps:wsp></a:graphicData>");

    static PdfText Find(byte[] pdf, string text) => PdfProbe.Texts(pdf).First(t => t.Content.Contains(text));

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void AnchoredHeaderPicture_IsDrawnAtItsOffset(bool behindText)
    {
        var docx = Build(Text("Body"), header: PictureParagraph(30, 10, 100, 40, behindText));

        var image = Assert.Single(PdfProbe.Images(DocxConverter.DocxToPdfBytes(docx)));

        Assert.Equal(Margin + 30, image.X, 0.5);
        Assert.Equal(PageHeight - 36 - 10 - 40, image.Y, 0.5);
        Assert.Equal(100, image.Width, 0.5);
        Assert.Equal(40, image.Height, 0.5);
    }

    [Fact]
    public void FirstPageHeaderPicture_IsNotRepeatedOnLaterPages()
    {
        var docx = Build(Text("One") + Text("Two", "<w:pageBreakBefore/>"),
            header: Text("Running"), firstHeader: PictureParagraph(0, 0, 100, 20, behind: true));

        var pdf = DocxConverter.DocxToPdfBytes(docx);

        Assert.Single(PdfProbe.Images(pdf, 1));
        Assert.Empty(PdfProbe.Images(pdf, 2));
    }

    [Fact]
    public void HeaderTallerThanTheTopMargin_PushesTheBodyDown()
    {
        var header = string.Concat(Enumerable.Range(1, 6).Select(i => Text($"Header{i}")));

        var pdf = DocxConverter.DocxToPdfBytes(Build(Text("Body"), header: header));

        Assert.True(Find(pdf, "Body").Y < Find(pdf, "Header6").Y - 5);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void HeaderTextBox_IsRenderedAtItsOffset(bool wrappedInAlternateContent)
    {
        var box = TextBox(Offset(200), 0, 200, Text("Boxed"));
        if (wrappedInAlternateContent)
            box = $"<mc:AlternateContent><mc:Choice Requires=\"wps\">{box}</mc:Choice>"
                + "<mc:Fallback><w:pict/></mc:Fallback></mc:AlternateContent>";

        var pdf = DocxConverter.DocxToPdfBytes(Build(Text("Body"), header: $"<w:p><w:r>{box}</w:r></w:p>"));

        Assert.Equal(Margin + 200, Find(pdf, "Boxed").X, 2.0);
        Assert.Single(PdfProbe.Words(pdf), word => word == "Boxed");
    }

    [Fact]
    public void CenteredTextBox_IsCenteredBetweenTheMargins()
    {
        var box = TextBox("<wp:align>center</wp:align>", 0, 100, Text("Boxed"));

        var pdf = DocxConverter.DocxToPdfBytes(Build(Text("Body"), header: $"<w:p><w:r>{box}</w:r></w:p>"));

        Assert.Equal((PageWidth - 100) / 2, Find(pdf, "Boxed").X, 2.0);
    }

    [Fact]
    public void BodyTextBox_IsRendered()
    {
        var box = TextBox(Offset(200), 0, 200, Text("Boxed"));

        var pdf = DocxConverter.DocxToPdfBytes(Build($"<w:p><w:r>{box}</w:r></w:p>" + Text("Body")));

        Assert.Equal(Margin + 200, Find(pdf, "Boxed").X, 2.0);
    }

    [Fact]
    public void FooterInsideContentControls_IsRendered()
    {
        var footer = "<w:sdt><w:sdtContent><w:sdt><w:sdtContent>" + Text("Controlled")
            + "</w:sdtContent></w:sdt></w:sdtContent></w:sdt>";

        var pdf = DocxConverter.DocxToPdfBytes(Build(Text("Body"), footer: footer));

        Assert.True(Find(pdf, "Controlled").Y < Margin);
    }

    [Fact]
    public void HeaderTable_IsRendered()
    {
        var table = "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc>"
            + Text("Cell") + "</w:tc></w:tr></w:tbl>" + Text("");

        var pdf = DocxConverter.DocxToPdfBytes(Build(Text("Body"), header: table));

        Assert.True(Find(pdf, "Cell").Y > PageHeight - Margin);
    }

    [Fact]
    public void TableCell_TakesAlignmentFromTheParagraphStyle()
    {
        var table = "<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w=\"9360\"/></w:tblGrid><w:tr><w:tc>"
            + Text("Heading", "<w:pStyle w:val=\"Title\"/>") + "</w:tc></w:tr></w:tbl>";

        var heading = Find(DocxConverter.DocxToPdfBytes(Build(table)), "Heading");

        Assert.InRange(heading.X, PageWidth / 2 - 50, PageWidth / 2 - 10);
    }

    [Fact]
    public void NegativeTableIndent_HangsTheTableIntoTheMarginWithoutShrinkingIt()
    {
        var table = "<w:tbl><w:tblPr><w:tblW w:w=\"9560\" w:type=\"dxa\"/><w:tblInd w:w=\"-200\" w:type=\"dxa\"/></w:tblPr>"
            + "<w:tblGrid><w:gridCol w:w=\"9560\"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcBorders>"
            + "<w:top w:val=\"single\" w:sz=\"8\"/></w:tcBorders></w:tcPr>" + Text("Cell") + "</w:tc></w:tr></w:tbl>";

        var lines = PdfProbe.Lines(DocxConverter.DocxToPdfBytes(Build(table)));

        Assert.Equal(Margin - 10, lines.Min(l => Math.Min(l.X1, l.X2)), 0.5);
        Assert.Equal(PageWidth - Margin, lines.Max(l => Math.Max(l.X1, l.X2)), 0.5);
    }

    [Fact]
    public void ParagraphWithoutStyle_TakesTheDefaultParagraphStyle()
    {
        using var stream = new MemoryStream(Build(Text("Body")));
        using var document = WordprocessingDocument.Open(stream, false);
        var main = document.MainDocumentPart!;
        var paragraph = main.Document!.Body!.GetFirstChild<W.Paragraph>()!;

        var format = WordHelpers.ResolveRunFormatting(main, paragraph.GetFirstChild<W.Run>()!, paragraph);

        Assert.Equal(12.0, format.Size);
    }
}
