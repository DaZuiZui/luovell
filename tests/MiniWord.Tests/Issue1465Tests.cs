// Licensed to the Apache Software Foundation (ASF) under one
// or more contributor license agreements.  See the NOTICE file
// distributed with this work for additional information
// regarding copyright ownership.  The ASF licenses this file
// to you under the Apache License, Version 2.0 (the
// "License"); you may not use this file except in compliance
// with the License.  You may obtain a copy of the License at
//
//   http://www.apache.org/licenses/LICENSE-2.0
//
// Unless required by applicable law or agreed to in writing,
// software distributed under the License is distributed on an
// "AS IS" BASIS, WITHOUT WARRANTIES OR CONDITIONS OF ANY
// KIND, either express or implied.  See the License for the
// specific language governing permissions and limitations
// under the License.

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using Apache.Luovell.Utility;
using Xunit;
using WordUnderline = DocumentFormat.OpenXml.Wordprocessing.UnderlineValues;

namespace Apache.Luovell.Tests.Word;

// https://github.com/apache/luovell/issues/1465
public class Issue1465Tests
{
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task InlineHyperlink_PreservesSurroundingTextAndFormatting(bool useAsync)
    {
        var template = WordTemplate.Create(new Paragraph(new Run(new RunProperties(new Bold()),
            new Text("See {{Link}} for {{Topic}}."))));
        var link = new MiniWordHyperLink
        {
            Text = "API & docs",
            Url = "https://example.org/docs?a=1&b=2",
            TargetFrame = TargetFrameType.Self,
            UnderLineValue = UnderlineValues.Double
        };
        var bytes = await WordTemplate.Render(template, new { Link = link, Topic = "details" }, useAsync);
        using var output = new MemoryStream(bytes);
        using var document = WordprocessingDocument.Open(output, false);
        var part = document.MainDocumentPart!;
        var paragraph = Assert.Single(part.Document.Body!.Elements<Paragraph>());
        var hyperlink = Assert.Single(paragraph.Elements<Hyperlink>());
        Assert.Equal("See API & docs for details.", paragraph.InnerText);
        Assert.Equal("_self", hyperlink.TargetFrame!.Value);
        var run = Assert.Single(hyperlink.Elements<Run>());
        Assert.Equal(link.Text, Assert.Single(run.Elements<Text>()).Text);
        Assert.Equal("Hyperlink", run.RunProperties!.RunStyle!.Val!.Value);
        Assert.Equal(WordUnderline.Double, run.RunProperties.Underline!.Val!.Value);
        Assert.All(paragraph.Elements<Run>(), r =>
        {
            Assert.NotNull(r.RunProperties?.Bold);
            Assert.Equal(SpaceProcessingModeValues.Preserve, Assert.Single(r.Elements<Text>()).Space!.Value);
        });
        var relationship = Assert.Single(part.HyperlinkRelationships);
        Assert.Equal(relationship.Id, hyperlink.Id!.Value);
        Assert.True(relationship.IsExternal);
        Assert.Equal(new Uri(link.Url), relationship.Uri);
        Assert.Empty(new OpenXmlValidator().Validate(document).Select(e => e.Description));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task HyperlinkCollection_WritesLinksInOrderWithSeparateBreaks(bool useAsync)
    {
        var template = WordTemplate.Create(new Paragraph(new Run(
            new Text("Before"), new Text("{{Links}}"), new Text("After"))));
        var links = new[]
        {
            new MiniWordHyperLink { Text = "First", Url = "https://example.org/first" },
            new MiniWordHyperLink { Text = "Second", Url = "https://example.org/second" }
        };
        var bytes = await WordTemplate.Render(template, new Dictionary<string, object> { ["Links"] = links }, useAsync);
        using var output = new MemoryStream(bytes);
        using var document = WordprocessingDocument.Open(output, false);
        var part = document.MainDocumentPart!;
        var paragraph = Assert.Single(part.Document.Body!.Elements<Paragraph>());
        var hyperlinks = paragraph.Elements<Hyperlink>().ToArray();
        Assert.Equal(links.Select(l => l.Text), hyperlinks.Select(h => h.InnerText));
        Assert.Equal("BeforeFirstSecondAfter", paragraph.InnerText);
        var lineBreak = Assert.Single(paragraph.Descendants<Break>());
        Assert.Same(lineBreak.Parent, hyperlinks[0].NextSibling());
        Assert.Same(lineBreak.Parent, hyperlinks[1].PreviousSibling());
        Assert.Equal(links.Select(l => new Uri(l.Url)),
            hyperlinks.Select(h => part.HyperlinkRelationships.Single(r => r.Id == h.Id!.Value).Uri));
        Assert.Empty(new OpenXmlValidator().Validate(document).Select(e => e.Description));
    }
}
