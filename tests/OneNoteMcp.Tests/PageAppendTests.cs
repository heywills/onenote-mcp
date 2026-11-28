using System.Xml.Linq;
using ModelContextProtocol;

namespace OneNoteMcp.Tests;

/// <summary>
/// Adding content to the bottom of a page's XML.
/// </summary>
public class PageAppendTests
{
    private static readonly XNamespace One = Hierarchy.One;

    /// <summary>An outline as OneNote reads it: an ID, a place, a size, and one paragraph.</summary>
    private static string Outline(string id, double x, double y, double height, string extra = "", int z = 0) => $"""
        <one:Outline objectID="{id}">
          <one:Position x="{x}" y="{y}" z="{z}"/><one:Size width="300" height="{height}"/>
          <one:OEChildren><one:OE objectID="{id}-oe"><one:T><![CDATA[{id} text]]></one:T>{extra}</one:OE></one:OEChildren>
        </one:Outline>
        """;

    private static XElement Page(params string[] outlines) => XElement.Parse($"""
        <one:Page xmlns:one="{FakeOneNote.Ns}" ID="page" name="P">
          <one:QuickStyleDef index="0" name="p" font="Calibri" fontSize="11.0"/>
          <one:Title><one:OE objectID="t"><one:T><![CDATA[P]]></one:T></one:OE></one:Title>
          {string.Concat(outlines)}
        </one:Page>
        """);

    private static List<XElement> Outlines(XElement update) => [.. update.Elements(One + "Outline")];

    private static List<string> Texts(XElement outline) => [.. outline.Descendants(One + "T").Select(t => t.Value)];

    [Fact]
    public void JoinsTheOutlineThatReachesFurthestDown()
    {
        // The margin note starts lower, but the main outline ends lower
        var page = Page(Outline("main", 36, 80, 500), Outline("note", 400, 300, 40));
        var append = PageAppends.Build(page, "<p>added</p>", join: true);

        Assert.True(append.Joined);
        var outline = Assert.Single(Outlines(append.Update));
        Assert.Equal("main", outline.Attribute("objectID")!.Value);
        Assert.Equal(["main text", "added"], Texts(outline));
        // The paragraph already there keeps its ID
        Assert.Equal("main-oe", outline.Descendants(One + "OE").First().Attribute("objectID")!.Value);
        Assert.Null(append.Update.Element(One + "Title"));
    }

    [Fact]
    public void AddsANewOutlineBelowWhenTheBottomOneHoldsAFile()
    {
        var page = Page(Outline("top", 36, 80, 100, z: 3), Outline("filed", 50, 200, 60, """<one:InsertedFile pathCache="x" preferredName="a.pdf"/>""", z: 1));
        var append = PageAppends.Build(page, "<p>added</p>", join: true);

        Assert.False(append.Joined);
        var outline = Assert.Single(Outlines(append.Update));
        Assert.Null(outline.Attribute("objectID"));
        Assert.Equal(["added"], Texts(outline));
        var position = outline.Element(One + "Position")!;
        // Lined up with the bottom outline, 20 pt under it, on top of the rest
        Assert.Equal(("50", "280", "4"), (position.Attribute("x")!.Value, position.Attribute("y")!.Value, position.Attribute("z")!.Value));
    }

    [Fact]
    public void AddsANewOutlineWhenAskedNotToJoin()
    {
        var append = PageAppends.Build(Page(Outline("main", 36, 80, 100)), "<p>added</p>", join: false);

        Assert.False(append.Joined);
        Assert.Equal("200", Assert.Single(Outlines(append.Update)).Element(One + "Position")!.Attribute("y")!.Value);
    }

    [Fact]
    public void LeavesANewOutlineOnAnEmptyPageToOneNote()
    {
        var append = PageAppends.Build(Page(), "<p>added</p>", join: true);

        Assert.False(append.Joined);
        Assert.Null(Assert.Single(Outlines(append.Update)).Element(One + "Position"));
    }

    [Fact]
    public void FlattensPlacedOutlinesInTheContent()
    {
        var html = """<p>added</p><div class="outline" style="position:absolute;left:400pt;top:50pt;z-index:0"><p>note</p></div>""";
        var append = PageAppends.Build(Page(Outline("main", 36, 80, 100)), html, join: true);

        Assert.True(append.Joined);
        Assert.Equal(["main text", "added", "note"], Texts(Assert.Single(Outlines(append.Update))));
    }

    /// <summary>A page-level element, such as a pasted screenshot, with its place and size.</summary>
    private const string Screenshot = """<one:Image objectID="img"><one:Position x="40" y="300" z="5"/><one:Size width="200" height="100"/><one:CallbackID callbackID="c"/></one:Image>""";

    [Fact]
    public void AddsANewOutlineBelowAScreenshotUnderTheText()
    {
        var append = PageAppends.Build(Page(Outline("main", 36, 80, 100), Screenshot), "<p>added</p>", join: true);

        Assert.False(append.Joined);
        var position = Assert.Single(Outlines(append.Update)).Element(One + "Position")!;
        Assert.Equal(("36", "420", "6"), (position.Attribute("x")!.Value, position.Attribute("y")!.Value, position.Attribute("z")!.Value));
    }

    [Fact]
    public void PlacesANewOutlineBelowAPageWithOnlyAScreenshot()
    {
        var append = PageAppends.Build(Page(Screenshot.Replace("x=\"40\"", "x=\"90\"")), "<p>added</p>", join: true);

        var position = Assert.Single(Outlines(append.Update)).Element(One + "Position")!;
        Assert.Equal(("36", "420"), (position.Attribute("x")!.Value, position.Attribute("y")!.Value));
    }

    [Fact]
    public void LeavesTheSelectionOutOfTheResentOutline()
    {
        var page = Page(Outline("main", 36, 80, 100).Replace("<one:Outline ", "<one:Outline selected=\"partial\" ").Replace("<one:OE ", "<one:OE selected=\"all\" "));
        var append = PageAppends.Build(page, "<p>added</p>", join: true);

        Assert.True(append.Joined);
        Assert.Empty(append.Update.DescendantsAndSelf().Attributes("selected"));
    }

    [Fact]
    public void SendsTheStylesTheContentNeeds()
    {
        var append = PageAppends.Build(Page(Outline("main", 36, 80, 100)), "<h1>Heading</h1>", join: true);

        Assert.Equal(["p", "h1"], append.Update.Elements(One + "QuickStyleDef").Select(d => d.Attribute("name")!.Value));
    }

    [Fact]
    public void RefusesEmptyContent() =>
        Assert.Equal("No content to append", Assert.Throws<McpException>(() => PageAppends.Build(Page(), "<script>x</script>", join: true)).Message);

    [Theory]
    [InlineData("""<one:Image><one:CallbackID callbackID="c"/><one:OCRData><one:OCRText><![CDATA[x]]></one:OCRText></one:OCRData></one:Image>""", true)]
    [InlineData("""<one:InkWord/>""", false)]
    [InlineData("""<one:MediaFile/>""", false)]
    public void JoinsOnlyOutlinesThatSurviveAResend(string extra, bool canJoin) =>
        Assert.Equal(canJoin, PageAppends.CanJoin(XElement.Parse($"""<one:Page xmlns:one="{FakeOneNote.Ns}">{Outline("o", 0, 0, 10, extra)}</one:Page>""").Elements().Single()));
}
