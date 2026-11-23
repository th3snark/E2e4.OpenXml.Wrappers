using System.IO;
using OpenXml.Wrappers.Word;
using Xunit;

namespace OpenXml.Wrappers.Test;

/// <summary>
/// <c>Fields.Add</c> puts the field in place of a range that is not collapsed, as Word does (#106): the text goes, paragraph marks too, and the
/// field takes the formatting of the first character it replaced. What Word 16 gave over COM is in the comments.
/// </summary>
public class FieldsAddReplacesRangeTest
{
    private static WordprocessingDocumentWrapper Create(Stream stream)
    {
        WordprocessingDocumentWrapper document = WordprocessingDocumentWrapper.Create(stream, true, false);
        document.Content.Text = "Body text.\rSecond";
        return document;
    }

    //Word: "x text.\rSecond\r", the field bold like "Body".
    [Fact]
    public void FieldReplacesTheTextInItsFormatting()
    {
        using MemoryStream stream = new MemoryStream();
        using WordprocessingDocumentWrapper document = Create(stream);
        document.Range(0, 4).Font.Bold = true;

        FieldWrapper field = document.Fields.Add(document.Range(0, 4), FieldType.Empty, "QUOTE \"x\"");

        Assert.Equal("x text.\rSecond\r", document.Content.Text);
        Assert.Equal("x", field.Result.Text);
        Assert.True(field.Result.Range.Font.Bold);
    }

    //Word: the formatting of the first character replaced, "Bo" (plain), not of "dy" (italic).
    [Fact]
    public void FieldTakesTheFormattingOfTheFirstCharacter()
    {
        using MemoryStream stream = new MemoryStream();
        using WordprocessingDocumentWrapper document = Create(stream);
        document.Range(2, 4).Font.Italic = true;

        FieldWrapper field = document.Fields.Add(document.Range(0, 4), FieldType.Empty, "QUOTE \"x\"");

        Assert.Equal("x text.\rSecond\r", document.Content.Text);
        Assert.False(field.Result.Range.Font.Italic);
    }

    //Word: a paragraph's range takes its mark too, so the field joins the next paragraph: "xSecond\r".
    [Fact]
    public void FieldReplacesAWholeParagraph()
    {
        using MemoryStream stream = new MemoryStream();
        using WordprocessingDocumentWrapper document = Create(stream);

        document.Fields.Add(document.Paragraphs[0].Range, FieldType.Empty, "QUOTE \"x\"");

        Assert.Equal("xSecond\r", document.Content.Text);
    }

    //Word: "Body xond\r" for the range from "text." to "Sec".
    [Fact]
    public void FieldReplacesTextAcrossParagraphs()
    {
        using MemoryStream stream = new MemoryStream();
        using WordprocessingDocumentWrapper document = Create(stream);

        document.Fields.Add(document.Range(5, 14), FieldType.Empty, "QUOTE \"x\"");

        Assert.Equal("Body xond\r", document.Content.Text);
    }

    //Word: a text box's whole text is replaced, so the box holds only the field.
    [Fact]
    public void FieldReplacesTheTextOfATextBox()
    {
        using MemoryStream stream = new MemoryStream();
        using WordprocessingDocumentWrapper document = Create(stream);
        ShapeWrapper box = document.Shapes.AddTextbox(TextOrientation.Horizontal, 20, 30, 120, 60, document.Range(0, 0));
        box.TextFrame.TextRange.Text = "One";

        document.Fields.Add(box.TextFrame.TextRange, FieldType.Empty, "QUOTE \"x\"");

        Assert.Equal("x\r", box.TextFrame.TextRange.Text);
        Assert.Equal("Body text.\rSecond\r", document.Content.Text);
    }

    //A collapsed range gets the field where it is, as before.
    [Fact]
    public void CollapsedRangeGetsTheFieldWhereItIs()
    {
        using MemoryStream stream = new MemoryStream();
        using WordprocessingDocumentWrapper document = Create(stream);

        document.Fields.Add(document.Range(4, 4), FieldType.Empty, "QUOTE \"x\"");

        Assert.Equal("Bodyx text.\rSecond\r", document.Content.Text);
    }
}
