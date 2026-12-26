using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using MiniSoftware;
using Xunit;

namespace MiniWord.Tests;

public class ColorTextTests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task EachColorSegmentHasItsOwnRunAndKeepsTemplateFormatting(bool useAsync)
    {
        var template = WordTemplate.Create(new Paragraph(new Run(
            new RunProperties(new Bold(), new Color { Val = "123456" },
                new FontSize { Val = "28" }, new Underline { Val = UnderlineValues.Single }),
            new Text("before:"), new Text("{{Value}}"), new Text(":after"))));
        var values = new[]
        {
            new MiniWordColorText { Text = " Ja ", FontColor = "#ff0000", HighlightColor = "#ffff00" },
            new MiniWordColorText { Text = "ck", FontColor = "#0000ff", HighlightColor = "#00ffff" }
        };
        var bytes = await WordTemplate.Render(template, new { Value = values }, useAsync);
        using var stream = new MemoryStream(bytes);
        using var document = WordprocessingDocument.Open(stream, false);
        var paragraph = document.MainDocumentPart!.Document.Body!.Elements<Paragraph>().Single();
        Assert.Equal("before: Ja ck:after", paragraph.InnerText);
        var runs = paragraph.Elements<Run>().ToArray();
        Assert.Equal(new[] { "before:", " Ja ", "ck", ":after" }, runs.Select(r => r.InnerText));
        for (var i = 0; i < values.Length; i++)
        {
            var run = runs[i + 1];
            Assert.Equal(values[i].FontColor.TrimStart('#'), run.RunProperties!.Color!.Val!.Value);
            Assert.Equal(values[i].HighlightColor.TrimStart('#'), run.RunProperties.Shading!.Fill!.Value);
            Assert.Equal(SpaceProcessingModeValues.Preserve, run.GetFirstChild<Text>()!.Space!.Value);
        }
        Assert.All(runs, run =>
        {
            Assert.Single(run.Elements<RunProperties>());
            Assert.NotNull(run.RunProperties!.Bold);
            Assert.Equal("28", run.RunProperties.FontSize!.Val!.Value);
            Assert.Equal(UnderlineValues.Single, run.RunProperties.Underline!.Val!.Value);
        });
        Assert.Empty(new OpenXmlValidator().Validate(document));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task UnspecifiedColorsKeepExistingStylesAndDoNotWriteInvalidAttributes(bool useAsync)
    {
        var template = WordTemplate.Create(new Paragraph(new Run(
            new RunProperties(new Color { Val = "123456" },
                new Shading { Val = ShadingPatternValues.Clear, Fill = "abcdef" }),
            new Text("{{Value}}"))));
        var bytes = await WordTemplate.Render(template,
            new { Value = new MiniWordColorText { Text = "plain" } }, useAsync);
        using var stream = new MemoryStream(bytes);
        using var document = WordprocessingDocument.Open(stream, false);
        var run = document.MainDocumentPart!.Document.Descendants<Run>().Single(r => r.InnerText == "plain");
        Assert.Equal("123456", run.RunProperties!.Color!.Val!.Value);
        Assert.Equal("abcdef", run.RunProperties.Shading!.Fill!.Value);
        Assert.Empty(new OpenXmlValidator().Validate(document));
    }

    [Fact]
    public async Task MissingTemplatePropertiesAndNullTextProduceValidXml()
    {
        var template = WordTemplate.Create(WordTemplate.Paragraph("{{Value}}"));
        var bytes = await WordTemplate.Render(template, new { Value = new[]
        {
            new MiniWordColorText { Text = null, FontColor = "#ff0000" },
            new MiniWordColorText { Text = "visible", HighlightColor = "#ffff00" }
        } }, false);
        using var stream = new MemoryStream(bytes);
        using var document = WordprocessingDocument.Open(stream, false);
        Assert.Equal("visible", document.MainDocumentPart!.Document.InnerText);
        Assert.Empty(new OpenXmlValidator().Validate(document));
    }

    [Theory]
    [InlineData(false, false, false)]
    [InlineData(false, true, false)]
    [InlineData(true, false, false)]
    [InlineData(true, true, false)]
    [InlineData(false, false, true)]
    [InlineData(false, true, true)]
    [InlineData(true, false, true)]
    [InlineData(true, true, true)]
    public async Task CollectionsKeepTheirPositionRelativeToColoredText(
        bool wordsFirst, bool useAsync, bool multipleWords)
    {
        var words = new Text("{{Words}}");
        var color = new Text("{{Color}}");
        var template = WordTemplate.Create(new Paragraph(
            wordsFirst ? new Run(words, color) : new Run(color, words)));
        var bytes = await WordTemplate.Render(template, new
        {
            Color = new MiniWordColorText { Text = "red", FontColor = "#ff0000" },
            Words = multipleWords ? new[] { "word", "next" } : new[] { "word" }
        }, useAsync);
        using var stream = new MemoryStream(bytes);
        using var document = WordprocessingDocument.Open(stream, false);
        var elements = document.MainDocumentPart!.Document.Descendants()
            .Where(e => e is Text or Break)
            .Select(e => e is Break ? "\n" : e.InnerText);
        var expectedWords = multipleWords ? "word\nnext" : "word";
        Assert.Equal(wordsFirst ? expectedWords + "red" : "red" + expectedWords, string.Concat(elements));
        Assert.Empty(new OpenXmlValidator().Validate(document));
    }
}
