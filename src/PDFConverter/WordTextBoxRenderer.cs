using DocumentFormat.OpenXml;
using PDFConverter.Layout;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace PDFConverter;

/// <summary>Turns DrawingML text boxes (wps:wsp shapes holding w:txbxContent) into floating blocks.</summary>
internal static class WordTextBoxRenderer
{
    // Insets Word applies when wps:bodyPr leaves them out: 0.1" at the sides, 0.05" above and below.
    const long DefaultHorizontalInsetEmu = 91440;
    const long DefaultVerticalInsetEmu = 45720;

    /// <summary>The text boxes anchored in <paramref name="source"/>, ready to precede it in the block flow.</summary>
    public static IEnumerable<FloatingBlock> Render(WordRenderContext ctx, W.Paragraph source)
    {
        foreach (var shape in source.Descendants().Where(d => d.LocalName == "wsp"))
        {
            // A nested box is rendered with the paragraph of the box that holds it.
            if (shape.Ancestors().TakeWhile(a => a != source).Any(a => a.LocalName == "txbxContent")) continue;

            var content = shape.Descendants().FirstOrDefault(d => d.LocalName == "txbxContent");
            var frame = shape.Ancestors().FirstOrDefault(a => a.LocalName is "anchor" or "inline");
            if (content == null || frame == null) continue;

            if (RenderShape(ctx, shape, frame, content) is { } block) yield return block;
        }
    }

    static FloatingBlock? RenderShape(WordRenderContext ctx, OpenXmlElement shape, OpenXmlElement frame,
        OpenXmlElement content)
    {
        var extent = Child(frame, "extent");
        long width = Emu(extent, "cx") ?? 0, height = Emu(extent, "cy") ?? 0;
        long groupX = 0, groupY = 0;
        var inGroup = WordImageExtractor.IsInsideGroupShape(shape);
        if (inGroup)
        {
            if (WordImageExtractor.ResolveGroupPlacement(shape) is not { } placement) return null;
            (groupX, groupY, width, height) = placement;
        }
        if (width <= 0) return null;

        var (horizontalFrom, offsetX) = WordImageExtractor.ReadPosition(frame, "positionH");
        var (verticalFrom, offsetY) = WordImageExtractor.ReadPosition(frame, "positionV");
        var wrap = frame.ChildElements.FirstOrDefault(c => c.LocalName.StartsWith("wrap", StringComparison.Ordinal));
        var isInline = frame.LocalName == "inline";

        var widthPoints = Units.EmuToPoints(width);
        var box = ReadTextBox(shape);
        AddContent(ctx, content, box, Math.Max(widthPoints - box.PaddingLeft - box.PaddingRight, 1));

        return new FloatingBlock
        {
            TextBox = box,
            Left = Units.EmuToPoints((offsetX ?? 0) + groupX),
            Top = Units.EmuToPoints((offsetY ?? 0) + groupY),
            Width = widthPoints,
            Height = Units.EmuToPoints(height),
            RelativeHorizontal = WordDocumentBuilder.HorizontalAnchor(horizontalFrom),
            RelativeVertical = WordDocumentBuilder.VerticalAnchor(verticalFrom),
            HorizontalAlignment = inGroup ? null : HorizontalAlignmentOf(frame),
            VerticalAlignment = inGroup ? null : VerticalAlignmentOf(frame),
            ReservesSpace = isInline || wrap?.LocalName == "wrapTopAndBottom",
            WrapSide = WordDocumentBuilder.WrapSideOf(wrap?.LocalName, WordImageExtractor.Attribute(wrap, "wrapText")),
            DistanceTop = WordImageExtractor.Distance(frame, "distT"),
            DistanceBottom = WordImageExtractor.Distance(frame, "distB"),
            DistanceLeft = WordImageExtractor.Distance(frame, "distL"),
            DistanceRight = WordImageExtractor.Distance(frame, "distR"),
            BehindText = WordImageExtractor.Attribute(frame, "behindDoc") is "1" or "true",
        };
    }

    static TextBox ReadTextBox(OpenXmlElement shape)
    {
        var properties = Child(shape, "spPr");
        var body = Child(shape, "bodyPr");
        var outline = Child(properties, "ln");

        double Inset(string attribute, long fallback) => Units.EmuToPoints(Emu(body, attribute) ?? fallback);

        return new TextBox
        {
            PaddingLeft = Inset("lIns", DefaultHorizontalInsetEmu),
            PaddingRight = Inset("rIns", DefaultHorizontalInsetEmu),
            PaddingTop = Inset("tIns", DefaultVerticalInsetEmu),
            PaddingBottom = Inset("bIns", DefaultVerticalInsetEmu),
            Fill = ColorUtils.TryParse(SolidColor(properties), out var fill) ? fill : null,
            Outline = ColorUtils.TryParse(SolidColor(outline), out var line)
                ? new BorderEdge(Emu(outline, "w") is { } w ? Units.EmuToPoints(w) : LayoutDefaults.BorderWidthPoints, line)
                : null,
            FitsContent = Child(body, "spAutoFit") != null,
            ContentAlignment = WordImageExtractor.Attribute(body, "anchor") switch
            {
                "ctr" => VerticalAlignment.Center,
                "b" => VerticalAlignment.Bottom,
                _ => VerticalAlignment.Top,
            },
        };
    }

    static void AddContent(WordRenderContext ctx, OpenXmlElement content, TextBox box, double width)
    {
        foreach (var element in WordDocumentBuilder.Flatten(content))
        {
            if (element is W.Table table)
            {
                if (WordTableRenderer.BuildTable(ctx, table, width) is { } built) box.Blocks.Add(built);
            }
            else if (element is W.Paragraph source)
            {
                box.Blocks.AddRange(Render(ctx, source));

                var target = ctx.Prepare(new Paragraph());
                box.Blocks.Add(target);
                WordDocumentBuilder.ApplyParagraphFormat(target, WordDocumentBuilder.ResolveParagraphFormat(ctx, source));
                if (WordDocumentBuilder.ListLabel(ctx, source) is { } label)
                    target.Add(new TextRun(label, target.DefaultStyle));
                WordContentRenderer.Render(ctx, source, source, target, new InlineOptions(MaxImageWidthPoints: width));
                WordDocumentBuilder.ApplyParagraphMark(ctx, source, target);
            }
        }
    }

    static ParagraphAlignment? HorizontalAlignmentOf(OpenXmlElement frame) =>
        Child(Child(frame, "positionH"), "align")?.InnerText switch
        {
            "left" or "inside" => ParagraphAlignment.Left,
            "center" => ParagraphAlignment.Center,
            "right" or "outside" => ParagraphAlignment.Right,
            _ => null,
        };

    static VerticalAlignment? VerticalAlignmentOf(OpenXmlElement frame) =>
        Child(Child(frame, "positionV"), "align")?.InnerText switch
        {
            "top" or "inside" => VerticalAlignment.Top,
            "center" => VerticalAlignment.Center,
            "bottom" or "outside" => VerticalAlignment.Bottom,
            _ => null,
        };

    static string? SolidColor(OpenXmlElement? owner) =>
        WordImageExtractor.Attribute(Child(Child(owner, "solidFill"), "srgbClr"), "val");

    static OpenXmlElement? Child(OpenXmlElement? parent, string localName) =>
        parent?.ChildElements.FirstOrDefault(c => c.LocalName == localName);

    static long? Emu(OpenXmlElement? element, string attribute) =>
        WordImageExtractor.ParseLong(WordImageExtractor.Attribute(element, attribute));
}
