// Copyright (c) John Scrudato IV. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System.IO;
using System.Text;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using Docxodus;
using Xunit;

namespace OxPt
{
    /// <summary>
    /// Word 6's numbering (<c>w:legacy</c>, kept by documents made from old ones): Word lays out the text of a level
    /// without a legacy indent right after its number (after a space for a legacy space), not after a tab, though its
    /// <c>ListLevel.TrailingCharacter</c> reports a tab. With a legacy indent a tab follows the number.
    /// </summary>
    public class LegacyNumberingSuffixTests
    {
        private const string WNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        private static byte[] BuildDocx(string levelXml)
        {
            using var ms = new MemoryStream();
            using (var doc = WordprocessingDocument.Create(ms, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
            {
                var main = doc.AddMainDocumentPart();
                Write(main, $"<w:document xmlns:w=\"{WNs}\"><w:body>" +
                    "<w:p><w:pPr><w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr><w:ind w:left=\"0\"/></w:pPr>" +
                    "<w:r><w:t>Formation</w:t></w:r></w:p>" +
                    "<w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:right=\"1440\" w:bottom=\"1440\" w:left=\"1440\"/></w:sectPr>" +
                    "</w:body></w:document>");
                Write(main.AddNewPart<StyleDefinitionsPart>(),
                    $"<w:styles xmlns:w=\"{WNs}\"><w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Normal\"><w:name w:val=\"Normal\"/></w:style></w:styles>");
                Write(main.AddNewPart<DocumentSettingsPart>(),
                    $"<w:settings xmlns:w=\"{WNs}\"><w:defaultTabStop w:val=\"720\"/></w:settings>");
                Write(main.AddNewPart<NumberingDefinitionsPart>(), $"<w:numbering xmlns:w=\"{WNs}\">" +
                    "<w:abstractNum w:abstractNumId=\"0\"><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/><w:numFmt w:val=\"decimal\"/>" +
                    $"<w:lvlText w:val=\"%1.\"/>{levelXml}<w:lvlJc w:val=\"left\"/></w:lvl></w:abstractNum>" +
                    "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>");
            }
            return ms.ToArray();
        }

        private static void Write(OpenXmlPart part, string xml)
        {
            using var stream = part.GetStream(FileMode.Create);
            var bytes = Encoding.UTF8.GetBytes(xml);
            stream.Write(bytes, 0, bytes.Length);
        }

        /// <summary>The HTML body of a one-item list whose level has <paramref name="levelXml"/>.</summary>
        private static string Body(string levelXml) =>
            WmlToHtmlConverter.ConvertToHtml(new WmlDocument("t.docx", BuildDocx(levelXml)), new WmlToHtmlConverterSettings
            {
                FabricateCssClasses = false,
            }).Descendants().First(e => e.Name.LocalName == "body").ToString(SaveOptions.DisableFormatting);

        [Fact]
        public void LegacyWithoutIndentOrSpaceHasNothingAfterTheNumber()
        {
            var legacy = Body("<w:legacy w:legacy=\"1\" w:legacySpace=\"0\" w:legacyIndent=\"0\"/>");
            Assert.Equal(Body("<w:suff w:val=\"nothing\"/>"), legacy);
            Assert.NotEqual(Body(""), legacy);
        }

        [Fact]
        public void LegacySpaceWithoutIndentIsASpace()
        {
            Assert.Equal(Body("<w:suff w:val=\"space\"/>"), Body("<w:legacy w:legacy=\"1\" w:legacySpace=\"120\" w:legacyIndent=\"0\"/>"));
        }

        [Fact]
        public void LegacyIndentHasATab()
        {
            Assert.Equal(Body(""), Body("<w:legacy w:legacy=\"1\" w:legacySpace=\"0\" w:legacyIndent=\"360\"/>"));
        }

        [Fact]
        public void LegacyOffIsIgnored()
        {
            Assert.Equal(Body(""), Body("<w:legacy w:legacy=\"0\" w:legacySpace=\"0\" w:legacyIndent=\"0\"/>"));
        }
    }
}
