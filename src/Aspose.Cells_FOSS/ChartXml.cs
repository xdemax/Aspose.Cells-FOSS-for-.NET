// Правка заголовка диаграммы и параметров оси прямо в XML диаграммы.

using System;
using Aspose.Cells_FOSS.Core;
using System.Globalization;
using System.Linq;
using System.Xml.Linq;

namespace Aspose.Cells_FOSS.Charts
{
    internal static class ChartXml
    {
        private static readonly XNamespace C = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";

        private static XDocument Load(string raw)
        {
            if (string.IsNullOrEmpty(raw))
            {
                throw new CellsException("The chart has no XML content to edit.");
            }
            try
            {
                return XDocument.Parse(raw, System.Xml.Linq.LoadOptions.PreserveWhitespace);
            }
            catch (Exception exception)
            {
                throw new CellsException("The chart XML could not be parsed.", exception);
            }
        }

        private static string Save(XDocument document)
        {
            var body = document.ToString(System.Xml.Linq.SaveOptions.DisableFormatting);
            return document.Declaration != null ? document.Declaration + body : body;
        }

        internal static string GetTitle(string raw)
        {
            var document = Load(raw);
            var title = document.Descendants(C + "title").FirstOrDefault();
            if (title == null)
            {
                return string.Empty;
            }
            var text = title.Descendants(A + "t").FirstOrDefault();
            return text == null ? string.Empty : text.Value;
        }

        internal static string SetTitle(string raw, string text)
        {
            if (text == null) throw new ArgumentNullException("text");

            var document = Load(raw);
            var chart = document.Descendants(C + "chart").FirstOrDefault();
            if (chart == null)
            {
                throw new CellsException("The chart XML does not contain a chart element.");
            }

            var title = new XElement(C + "title",
                new XElement(C + "tx",
                    new XElement(C + "rich",
                        new XElement(A + "bodyPr"),
                        new XElement(A + "lstStyle"),
                        new XElement(A + "p",
                            new XElement(A + "r",
                                new XElement(A + "t", text))))),
                new XElement(C + "overlay", new XAttribute("val", "0")));

            var existing = chart.Element(C + "title");
            if (existing != null)
            {
                existing.ReplaceWith(title);
            }
            else
            {
                chart.AddFirst(title);
            }

            // Заголовок задан явно — автоматический больше не нужен.
            var autoTitle = chart.Element(C + "autoTitleDeleted");
            if (autoTitle == null)
            {
                chart.Add(new XElement(C + "autoTitleDeleted", new XAttribute("val", "1")));
            }
            else
            {
                autoTitle.SetAttributeValue("val", "1");
            }

            return Save(document);
        }

        /// <summary>Максимум оси. Для категорийной берётся catAx, иначе первая valAx.</summary>
        internal static string SetAxisMax(string raw, bool category, double value)
        {
            var document = Load(raw);
            var axis = category
                ? document.Descendants(C + "catAx").FirstOrDefault() ?? document.Descendants(C + "valAx").FirstOrDefault()
                : document.Descendants(C + "valAx").FirstOrDefault();

            if (axis == null)
            {
                throw new CellsException("The chart has no axis to configure.");
            }

            var scaling = axis.Element(C + "scaling");
            if (scaling == null)
            {
                scaling = new XElement(C + "scaling");
                axis.AddFirst(scaling);
            }

            var max = scaling.Element(C + "max");
            var text = value.ToString(CultureInfo.InvariantCulture);
            if (max == null)
            {
                scaling.Add(new XElement(C + "max", new XAttribute("val", text)));
            }
            else
            {
                max.SetAttributeValue("val", text);
            }

            return Save(document);
        }

        /// <summary>Снять ограничение оси (автоматический максимум).</summary>
        internal static string ClearAxisMax(string raw, bool category)
        {
            var document = Load(raw);
            var axis = category
                ? document.Descendants(C + "catAx").FirstOrDefault() ?? document.Descendants(C + "valAx").FirstOrDefault()
                : document.Descendants(C + "valAx").FirstOrDefault();
            if (axis == null)
            {
                return raw;
            }

            var scaling = axis.Element(C + "scaling");
            var max = scaling == null ? null : scaling.Element(C + "max");
            if (max != null)
            {
                max.Remove();
                return Save(document);
            }
            return raw;
        }
    }
}
