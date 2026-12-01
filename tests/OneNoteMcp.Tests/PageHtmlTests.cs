using System.Xml.Linq;

namespace OneNoteMcp.Tests;

public class PageHtmlTests
{
    private static readonly XNamespace One = Hierarchy.One;

    private static string Body(string oes, string tableAndMore = "") =>
        PageHtml.Convert($"""
            <one:Page xmlns:one="{One}" name="My page">
              <one:QuickStyleDef index="0" name="PageTitle"/>
              <one:QuickStyleDef index="1" name="p"/>
              <one:QuickStyleDef index="2" name="h2"/>
              <one:QuickStyleDef index="3" name="blockquote"/>
              <one:QuickStyleDef index="4" name="code"/>
              <one:Title><one:OE><one:T><![CDATA[My page]]></one:T></one:OE></one:Title>
              <one:Outline><one:OEChildren>{oes}</one:OEChildren></one:Outline>{tableAndMore}
            </one:Page>
            """).Html.Split("<body>\n")[1].Split("</body>")[0];

    [Fact]
    public void WritesADocumentWithTheTitle()
    {
        var html = PageHtml.Convert($"""<one:Page xmlns:one="{One}" name="Q&amp;A"><one:Title><one:OE><one:T>title</one:T></one:OE></one:Title></one:Page>""").Html;
        Assert.StartsWith("<!DOCTYPE html>\n<html>\n<head>\n<meta charset=\"utf-8\">\n<title>Q&amp;A</title>", html);
    }

    [Fact]
    public void StylesThePageAsOneNoteDoes()
    {
        var html = PageHtml.Convert($"""
            <one:Page xmlns:one="{One}" name="P">
              <one:QuickStyleDef index="0" name="p" fontColor="automatic" font="Aptos" fontSize="11.0" spaceBefore="0.0" spaceAfter="3.0"/>
              <one:QuickStyleDef index="1" name="h2" fontColor="#2E75B5" font="Aptos" fontSize="14.0" spaceAfter="6.0"/>
              <one:QuickStyleDef index="2" name="code" font="Lucida Console" fontSize="9.0" bold="true"/>
              <one:QuickStyleDef index="3" name="h1" font="x&quot;;color:red" fontSize="16.0" bold="true" italic="true"/>
              <one:QuickStyleDef index="4" name="p" font="Times New Roman" fontSize="20.0"/>
              <one:Title><one:OE><one:T>title</one:T></one:OE></one:Title>
            </one:Page>
            """).Html;

        // Zero margins first, so a def's spacing wins. The p def's spacing reaches list items. Fonts get their stand-ins.
        // A style with an unsafe font name keeps the body's font. The first def of a name wins.
        Assert.Contains("""
            [style*="font-family:Lucida Console;" i],[style$="font-family:Lucida Console" i],[style*="font-family:'Lucida Console'" i],[style*='font-family:"Lucida Console"' i]{font-family:"Lucida Console","Lucida Console Fallback",monospace!important}
            p,h1,h2,h3,h4,h5,h6,ul,ol,pre,table{margin-top:0;margin-bottom:0}
            blockquote{margin:0}
            ul,ol{padding-left:24pt}
            div.indent>ul,div.indent>ol{padding-left:0}
            body{overflow-wrap:break-word}
            pre{white-space:pre-wrap}
            td,th{vertical-align:top}
            body{font-family:"Aptos","Aptos Fallback",sans-serif;font-size:11pt}
            p,li{margin-bottom:3pt}
            h2{font-family:"Aptos","Aptos Fallback",sans-serif;font-size:14pt;color:#2E75B5;font-weight:normal}
            h2{margin-bottom:6pt}
            pre{font-family:"Lucida Console","Lucida Console Fallback",monospace;font-size:9pt;font-weight:bold}
            h1{font-size:16pt;font-weight:bold;font-style:italic}
            </style>
            </head>
            """, html);
    }

    [Fact]
    public void ScalesAStandInToTheFont()
    {
        var css = FontFallbacks.Css();

        // Arial is 4.3% wider than Aptos, and 6.4% in bold. Aptos's ascent and descent are 0.939 and 0.2817 of its size.
        Assert.Contains("""@font-face{font-family:"Aptos Fallback";font-weight:400;src:local("Arial"),local("ArialMT");size-adjust:95.88%;ascent-override:97.94%;descent-override:29.38%;line-gap-override:0%}""", css);
        Assert.Contains("""@font-face{font-family:"Aptos Fallback";font-weight:700;font-style:italic;src:local("Arial Bold Italic"),local("Arial-BoldItalicMT");size-adjust:93.98%;""", css);
        Assert.Equal("\"Calibri\",\"Carlito\",\"Calibri Fallback\",sans-serif", FontFallbacks.Stack("Calibri", "serif"));
        Assert.Equal("\"Consolas\",monospace", FontFallbacks.Stack("Consolas", "monospace"));
    }

    [Fact]
    public void StylesAPageWithNoParagraphStyle() =>
        Assert.Contains("body{font-family:sans-serif;font-size:11pt}\n",
            PageHtml.Convert($"""<one:Page xmlns:one="{One}" name="P"><one:Title><one:OE><one:T>t</one:T></one:OE></one:Title></one:Page>""").Html);

    [Fact]
    public void KeepsParagraphStyleAlignmentAndInlineHtml() =>
        Assert.Equal(
            "<p style=\"font-family:Calibri;font-size:12.0pt;color:#14324D;text-align:center\">Big <span style=\"color:red\">red</span></p>\n",
            Body("""<one:OE quickStyleIndex="1" alignment="center" style="font-family:Calibri;font-size:12.0pt;&#xA;color:#14324D"><one:T><![CDATA[Big <span style='color:red'>red</span>]]></one:T></one:OE>"""));

    [Fact]
    public void WritesSpacingAsMargins() =>
        Assert.Equal(
            "<p style=\"margin-top:6pt;margin-bottom:12pt\">Spaced</p>\n<h2 style=\"margin-bottom:12pt\">Heading</h2>\n<p>Tight</p>\n",
            Body("""
                <one:OE spaceBefore="6.0" spaceAfter="12.0"><one:T>Spaced</one:T></one:OE>
                <one:OE quickStyleIndex="2" spaceAfter="12.0"><one:T>Heading</one:T></one:OE>
                <one:OE spaceAfter="0.0"><one:T>Tight</one:T></one:OE>
                """));

    [Fact]
    public void WritesCodeAndTableSpacing() =>
        Assert.Equal(
            "<pre style=\"margin-top:6pt;margin-bottom:12pt\">\na\nb</pre>\n<table style=\"margin-bottom:12pt\">\n",
            Body("""
                <one:OE quickStyleIndex="4" spaceBefore="6.0"><one:T>a</one:T></one:OE>
                <one:OE quickStyleIndex="4" spaceAfter="12.0"><one:T>b</one:T></one:OE>
                <one:OE spaceAfter="12.0"><one:Table><one:Columns><one:Column index="0" width="120"/></one:Columns><one:Row><one:Cell><one:OEChildren><one:OE><one:T>c</one:T></one:OE></one:OEChildren></one:Cell></one:Row></one:Table></one:OE>
                """).Split("<tr>")[0]);

    [Fact]
    public void GroupsListsQuotesAndCode()
    {
        const string bullet = "<one:List><one:Bullet bullet=\"2\"/></one:List>";
        var html = Body($"""
            <one:OE>{bullet}<one:T>a</one:T><one:OEChildren><one:OE><one:List><one:Number numberSequence="0" numberFormat="##." text="3."/></one:List><one:T>three</one:T></one:OE></one:OEChildren></one:OE>
            <one:OE>{bullet}<one:T>b</one:T></one:OE>
            <one:OE quickStyleIndex="3"><one:T>quoted</one:T></one:OE>
            <one:OE quickStyleIndex="3"><one:T>more</one:T></one:OE>
            <one:OE quickStyleIndex="4"><one:T>x &lt; 1</one:T></one:OE>
            <one:OE quickStyleIndex="4"><one:T>  y</one:T></one:OE>
            <one:OE quickStyleIndex="2"><one:T>Heading</one:T></one:OE>
            """);

        Assert.Equal("""
            <ul>
            <li>a<ol start="3">
            <li>three</li>
            </ol>
            </li>
            <li>b</li>
            </ul>
            <blockquote>
            <p>quoted</p>
            <p>more</p>
            </blockquote>
            <pre>
            x &lt; 1
              y</pre>
            <h2>Heading</h2>

            """.Replace("\r\n", "\n"), html);
    }

    [Fact]
    public void IndentsChildrenOfAParagraph() =>
        Assert.Equal("<p>Parent</p>\n<div class=\"indent\" style=\"margin-left:24pt\">\n<p>Child</p>\n</div>\n",
            Body("<one:OE><one:T>Parent</one:T><one:OEChildren><one:OE><one:T>Child</one:T></one:OE></one:OEChildren></one:OE>"));

    [Fact]
    public void KeepsTableHeadersAndShading() =>
        Assert.Equal("<table>\n<tr><th>\n<p>H</p>\n</th></tr>\n<tr><td style=\"background-color:#DDEBF7\">\n<p>Shaded</p>\n</td></tr>\n</table>\n",
            Body("""
                <one:OE><one:Table hasHeaderRow="true">
                  <one:Row><one:Cell><one:OEChildren><one:OE><one:T>H</one:T></one:OE></one:OEChildren></one:Cell></one:Row>
                  <one:Row><one:Cell shadingColor="#DDEBF7"><one:OEChildren><one:OE><one:T>Shaded</one:T></one:OE></one:OEChildren></one:Cell></one:Row>
                </one:Table></one:OE>
                """));

    [Fact]
    public void WritesImagesWithTheirSize()
    {
        var html = Body("""<one:OE><one:Image><one:Size width="120.5" height="60"/><one:CallbackID callbackID="cb"/></one:Image></one:OE>""");
        Assert.Equal("<p><img data-callback-id=\"cb\" alt=\"Image 1\" style=\"width:120.5pt;height:60pt\"></p>\n", html);
    }

    [Theory]
    [InlineData("png", "<img src=\"My%20page_images/image-2.png\" alt=\"Image 2\">")]
    [InlineData("bin", "<a href=\"My%20page_images/image-2.bin\">Image 2: unsupported type</a>")]
    public void LinksSavedImages(string extension, string html) =>
        Assert.Equal(html, PageHtml.ImageLink(new ImageRef("cb", 2, null, null), "My page_images", extension));

    [Fact]
    public void KeepsOnlySafeInlineHtml() =>
        Assert.Equal(
            "<p><b>b</b>bad <a href=\"https://x.test/?a=1&amp;b=2\">ok</a> <span style=\"color:red\">s</span>&nbsp;é</p>\n",
            Body("""<one:OE><one:T><![CDATA[<b>b</b><script>x()</script><a href="java&#9;script:alert(1)">bad</a> <a href="https://x.test/?a=1&b=2" onclick="x()">ok</a> <span style="color:red;position:fixed" lang="en-US">s</span><img src=x onerror=y>&nbsp;é]]></one:T></one:OE>"""));

    [Fact]
    public void KeepsAppLinksAndDropsScriptLinks() =>
        Assert.Equal("<p><a href=\"tel:+15551234\">Call</a> d</p>\n",
            Body("""<one:OE><one:T><![CDATA[<a href="tel:+15551234">Call</a> <a href="data:text/html,x">d</a>]]></one:T></one:OE>"""));

    [Fact]
    public void ShowsContentUnderACodeLine() =>
        Assert.Equal("<pre>\n\nx</pre>\n<p><img data-callback-id=\"cb\" alt=\"Image 1\"></p>\n<pre>\ny</pre>\n",
            Body("""
                <one:OE quickStyleIndex="4"><one:T></one:T></one:OE>
                <one:OE quickStyleIndex="4"><one:T>x</one:T><one:Image><one:CallbackID callbackID="cb"/></one:Image></one:OE>
                <one:OE quickStyleIndex="4"><one:T>y</one:T></one:OE>
                """));

    [Fact]
    public void LeavesImageOnlyLinesOutOfCode() =>
        Assert.Equal("<pre>\nx</pre>\n<p><img data-callback-id=\"cb\" alt=\"Image 1\"></p>\n<pre>\ny</pre>\n",
            Body("""
                <one:OE quickStyleIndex="4"><one:T>x</one:T></one:OE>
                <one:OE quickStyleIndex="4"><one:Image><one:CallbackID callbackID="cb"/></one:Image></one:OE>
                <one:OE quickStyleIndex="4"><one:T>y</one:T></one:OE>
                """));

    [Fact]
    public void KeepsCodeLinesWithNoText() =>
        Assert.Equal("<pre>\nx\n\ny</pre>\n",
            Body("""<one:OE quickStyleIndex="4"><one:T>x</one:T></one:OE><one:OE quickStyleIndex="4"/><one:OE quickStyleIndex="4"><one:T>y</one:T></one:OE>"""));

    [Fact]
    public void WritesBlankLinesThatShow() =>
        Assert.Equal("<p>a</p>\n<p><br></p>\n<p>b</p>\n", Body("<one:OE><one:T>a</one:T></one:OE><one:OE><one:T></one:T></one:OE><one:OE><one:T>b</one:T></one:OE>"));

    [Fact]
    public void FiltersParagraphStylesAndShading() =>
        Assert.Equal("<p style=\"color:red\">P</p>\n<table>\n<tr><td>\n<p>C</p>\n</td></tr>\n</table>\n",
            Body("""
                <one:OE style="position:fixed;color:red;background:url(https://x.test/a.png)"><one:T>P</one:T></one:OE>
                <one:OE><one:Table><one:Row><one:Cell shadingColor="red;background:url(x)"><one:OEChildren><one:OE><one:T>C</one:T></one:OE></one:OEChildren></one:Cell></one:Row></one:Table></one:OE>
                """));

    [Fact]
    public void PlacesSideBySideOutlines()
    {
        var html = PageHtml.Convert($"""
            <one:Page xmlns:one="{One}" name="P"><one:Title><one:OE><one:T>title</one:T></one:OE></one:Title>
              <one:Outline><one:Position x="36.0" y="86.4000015258789" z="0"/><one:Size width="540.0" height="459" isSetByUser="true"/>
                <one:OEChildren><one:OE><one:T>Main</one:T></one:OE></one:OEChildren></one:Outline>
              <one:Outline><one:Position x="612.0" y="104.400001525879" z="1"/><one:Size width="342.9000549316406" height="20"/>
                <one:OEChildren><one:OE><one:T>Note</one:T></one:OE></one:OEChildren></one:Outline>
              <one:Image><one:Position x="100" y="500" z="2"/><one:Size width="50" height="40"/><one:CallbackID callbackID="cb"/></one:Image>
            </one:Page>
            """).Html;

        // Only a width the user set is fixed. Others cap the width. A page-level image keeps its place too.
        Assert.Contains("""
            <div class="outline" style="position:absolute;left:36pt;top:86.4pt;width:540pt;z-index:0">
            <p>Main</p>
            </div>
            <div class="outline" style="position:absolute;left:612pt;top:104.4pt;max-width:342.9pt;z-index:1">
            <p>Note</p>
            </div>
            <div class="outline" style="position:absolute;left:100pt;top:500pt;max-width:50pt;z-index:2">
            <p><img data-callback-id="cb" alt="Image 1" style="width:50pt;height:40pt"></p>
            </div>
            """, html);
    }

    [Fact]
    public void PlacesACheckboxOnlyNote()
    {
        var html = PageHtml.Convert($"""
            <one:Page xmlns:one="{One}" name="P"><one:TagDef index="0" type="0" symbol="3" name="To Do"/><one:Title><one:OE><one:T>title</one:T></one:OE></one:Title>
              <one:Outline><one:Position x="36" y="86" z="0"/><one:Size width="100" height="20"/><one:OEChildren><one:OE><one:T>Text</one:T></one:OE></one:OEChildren></one:Outline>
              <one:Outline><one:Position x="-0.001" y="86" z="1"/><one:Size width="20" height="20"/><one:OEChildren><one:OE><one:Tag index="0" completed="false"/><one:T></one:T></one:OE></one:OEChildren></one:Outline>
            </one:Page>
            """).Html;

        Assert.Contains("<div class=\"outline\" style=\"position:absolute;left:0pt;top:86pt;max-width:20pt;z-index:1\">", html);
    }

    [Fact]
    public void FlowsStackedOutlinesTopToBottom()
    {
        // The lower outline comes first in the XML, and the image between them last. One outline has no place.
        var html = PageHtml.Convert($"""
            <one:Page xmlns:one="{One}" name="P"><one:Title><one:OE><one:T>title</one:T></one:OE></one:Title>
              <one:Outline><one:OEChildren><one:OE><one:T></one:T></one:OE></one:OEChildren></one:Outline>
              <one:Outline><one:Position x="36" y="200" z="1"/><one:Size width="100" height="20"/><one:OEChildren><one:OE><one:T>Lower</one:T></one:OE></one:OEChildren></one:Outline>
              <one:Outline><one:Position x="36" y="86" z="0"/><one:Size width="100" height="50"/><one:OEChildren><one:OE><one:T>Upper</one:T></one:OE></one:OEChildren></one:Outline>
              <one:Image><one:Position x="36" y="150" z="2"/><one:Size width="50" height="40"/><one:CallbackID callbackID="cb"/></one:Image>
            </one:Page>
            """).Html;

        Assert.DoesNotContain("class=\"outline\"", html);
        Assert.Contains("<p>Upper</p>\n<p><img data-callback-id=\"cb\" alt=\"Image 1\" style=\"width:50pt;height:40pt\"></p>\n<p>Lower</p>\n<p><br></p>", html);
    }

    [Fact]
    public void PlacesOutlinesItCantCompare()
    {
        // The note has no height, so nothing says it sits below the text
        var page = XElement.Parse($"""
            <one:Page xmlns:one="{One}" name="P">
              <one:Outline><one:Position x="36" y="86" z="0"/><one:Size width="100" height="20"/><one:OEChildren><one:OE><one:T>Text</one:T></one:OE></one:OEChildren></one:Outline>
              <one:Outline><one:Position x="400" y="300" z="1"/><one:OEChildren><one:OE><one:T>Note</one:T></one:OE></one:OEChildren></one:Outline>
            </one:Page>
            """);

        Assert.True(PageHtml.KeepsPlaces(page));
    }

    [Fact]
    public void PlacesAnImageBesideText()
    {
        var page = XElement.Parse($"""
            <one:Page xmlns:one="{One}" name="P">
              <one:Outline><one:Position x="36" y="86" z="0"/><one:Size width="100" height="100"/><one:OEChildren><one:OE><one:T>Text</one:T></one:OE></one:OEChildren></one:Outline>
              <one:Image><one:Position x="200" y="150" z="1"/><one:Size width="50" height="40"/><one:CallbackID callbackID="cb"/></one:Image>
            </one:Page>
            """);

        Assert.True(PageHtml.KeepsPlaces(page));
    }

    [Theory]
    [InlineData(500, true)] // A note to the side, starting below one line of text
    [InlineData(100, false)] // Below the text, in its column
    public void PlacesANoteInAnotherColumn(int x, bool placed)
    {
        var page = XElement.Parse($"""
            <one:Page xmlns:one="{One}" name="P">
              <one:Outline><one:Position x="36" y="86.4" z="0"/><one:Size width="400" height="13.43"/><one:OEChildren><one:OE><one:T>Text</one:T></one:OE></one:OEChildren></one:Outline>
              <one:Outline><one:Position x="{x}" y="120" z="1"/><one:Size width="200" height="13.43"/><one:OEChildren><one:OE><one:T>Note</one:T></one:OE></one:OEChildren></one:Outline>
            </one:Page>
            """);

        Assert.Equal(placed, PageHtml.KeepsPlaces(page));
    }

    [Fact]
    public void FlowsAPageWithOneOutlineOfText()
    {
        // Empty outlines, even with a blank line, and a page-level image without an ID, don't make it a placed page
        var html = PageHtml.Convert($"""
            <one:Page xmlns:one="{One}" name="P"><one:Title><one:OE><one:T>title</one:T></one:OE></one:Title>
              <one:Outline><one:Position x="36" y="86" z="0"/><one:OEChildren><one:OE><one:T>Text</one:T></one:OE></one:OEChildren></one:Outline>
              <one:Outline><one:Position x="400" y="86" z="1"/></one:Outline>
              <one:Outline><one:Position x="400" y="300" z="3"/><one:OEChildren><one:OE><one:T><![CDATA[ ]]></one:T></one:OE></one:OEChildren></one:Outline>
              <one:Image><one:Position x="100" y="500" z="2"/></one:Image>
            </one:Page>
            """).Html;

        Assert.DoesNotContain("class=\"outline\"", html);
        Assert.Contains("<p>Text</p>", html);
    }

    [Fact]
    public void DescribesImagesItCouldntSave() =>
        Assert.Equal("[Image 3: Can&#39;t save &lt;x&gt;]", PageHtml.ImageProblem(3, "Can't save <x>"));
}
