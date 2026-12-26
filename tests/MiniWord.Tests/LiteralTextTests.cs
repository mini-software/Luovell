using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace MiniWord.Tests;

public class LiteralTextTests
{
    public static IEnumerable<object[]> TextCases()
    {
        foreach (var useAsync in new[] { false, true })
        foreach (var inTable in new[] { false, true })
        foreach (var value in new[] { "<NA>", "before<NA>after", "<b>plain</b>", "<>&", "a\nb", "a\r\nb", "\na\n", "a\n\nb", "a\r\n\r\nb" })
            yield return new object[] { value, inTable, useAsync };
    }

    [Theory]
    [MemberData(nameof(TextCases))]
    public async Task LiteralMarkupStaysTextAndOnlyNewlinesBecomeBreaks(string value, bool inTable, bool useAsync)
    {
        var paragraph = new Paragraph(new Run(
            new Text("before:"), new Text("{{Value}}"), new Text(":after")));
        OpenXmlElement content = inTable ? new Table(new TableProperties(), new TableGrid(new GridColumn()), new TableRow(new TableCell(paragraph))) : paragraph;
        var bytes = await WordTemplate.Render(WordTemplate.Create(content), new { Value = value }, useAsync);
        using var stream = new MemoryStream(bytes);
        using var document = WordprocessingDocument.Open(stream, false);
        var actual = document.MainDocumentPart!.Document.Descendants<Paragraph>().Single();
        var text = string.Concat(actual.Descendants().Select(element => element switch
        {
            Text t => t.Text,
            Break => "\n",
            _ => ""
        }));
        Assert.Equal("before:" + value.Replace("\r\n", "\n") + ":after", text);
        Assert.Equal(value.Count(c => c == '\n'), actual.Descendants<Break>().Count());
        Assert.Empty(new OpenXmlValidator().Validate(document));
    }
    [Fact]
    public async Task RemovedCollectionPlaceholderIsNotSplitAgain()
    {
        var template = WordTemplate.Create(WordTemplate.Paragraph("{{Value}}\n"));
        var bytes = await WordTemplate.Render(template, new { Value = new[] { "one", "two" } }, false);
        using var stream = new MemoryStream(bytes);
        using var document = WordprocessingDocument.Open(stream, false);
        Assert.Equal("one\ntwo\n", document.MainDocumentPart!.Document.InnerText);
        Assert.DoesNotContain("{{Value}}", document.MainDocumentPart.Document.InnerText);
    }

}
