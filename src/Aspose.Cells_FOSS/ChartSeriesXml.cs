// Чтение и запись формул серий в XML диаграммы.
//
// Диаграмма хранится как исходный XML (ChartModel.RawChartXml) и пишется
// обратно без разбора модели, поэтому правка серий — это точечное изменение
// XML: c:ser[N] -> c:val/c:numRef/c:f (значения) и c:cat/... (категории).
//
// Точечные диаграммы (scatter) устроены иначе: вместо cat/val у них
// xVal/yVal. Это определяется по содержимому самой серии, а не по типу.

using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;

namespace Aspose.Cells_FOSS
{
    internal static class ChartSeriesXml
    {
        private const string ChartNs = "http://schemas.openxmlformats.org/drawingml/2006/chart";

        private static readonly XNamespace C = ChartNs;

        internal static XDocument Load(string rawChartXml)
        {
            if (string.IsNullOrEmpty(rawChartXml))
            {
                throw new CellsException("The chart has no XML content to edit.");
            }

            try
            {
                return XDocument.Parse(rawChartXml, System.Xml.Linq.LoadOptions.PreserveWhitespace);
            }
            catch (Exception exception)
            {
                throw new CellsException("The chart XML could not be parsed.", exception);
            }
        }

        internal static string Save(XDocument document)
        {
            var body = document.ToString(System.Xml.Linq.SaveOptions.DisableFormatting);
            return document.Declaration != null
                ? document.Declaration + body
                : body;
        }

        internal static int GetSeriesCount(string rawChartXml)
        {
            if (string.IsNullOrEmpty(rawChartXml))
            {
                return 0;
            }

            try
            {
                return Load(rawChartXml).Descendants(C + "ser").Count();
            }
            catch (CellsException)
            {
                return 0;
            }
        }

        internal static string GetFormula(string rawChartXml, int seriesIndex, bool xValues)
        {
            var document = Load(rawChartXml);
            var series = GetSeries(document, seriesIndex);
            var container = series.Element(C + GetContainerName(series, xValues));
            if (container == null)
            {
                return null;
            }

            var formula = container.Descendants(C + "f").FirstOrDefault();
            return formula == null ? null : "=" + formula.Value;
        }

        internal static string SetFormula(string rawChartXml, int seriesIndex, bool xValues, string formula)
        {
            if (formula == null) throw new ArgumentNullException("formula");

            var document = Load(rawChartXml);
            var series = GetSeries(document, seriesIndex);
            var containerName = GetContainerName(series, xValues);

            var container = series.Element(C + containerName);
            if (container == null)
            {
                container = new XElement(C + containerName);
                InsertContainer(series, containerName, container);
            }

            var reference = container.Element(C + "numRef") ?? container.Element(C + "strRef");
            if (reference == null)
            {
                reference = new XElement(C + "numRef");
                container.RemoveNodes();
                container.Add(reference);
            }

            var formulaElement = reference.Element(C + "f");
            if (formulaElement == null)
            {
                formulaElement = new XElement(C + "f");
                reference.AddFirst(formulaElement);
            }

            // В OOXML формула хранится без ведущего знака равенства.
            formulaElement.Value = formula.TrimStart('=');

            return Save(document);
        }

        private static XElement GetSeries(XDocument document, int seriesIndex)
        {
            var series = document.Descendants(C + "ser").ToList();
            if (seriesIndex < 0 || seriesIndex >= series.Count)
            {
                throw new CellsException(
                    "Series index " + seriesIndex + " is out of range. The chart contains " +
                    series.Count + " series.");
            }

            return series[seriesIndex];
        }

        private static string GetContainerName(XElement series, bool xValues)
        {
            var isScatter = series.Element(C + "xVal") != null || series.Element(C + "yVal") != null;
            if (isScatter)
            {
                return xValues ? "xVal" : "yVal";
            }

            return xValues ? "cat" : "val";
        }

        /// <summary>
        /// Вставляет контейнер в позицию, допустимую схемой: cat перед val,
        /// xVal перед yVal. Иначе Excel может отказаться открывать файл.
        /// </summary>
        private static void InsertContainer(XElement series, string containerName, XElement container)
        {
            string[] laterElements;
            switch (containerName)
            {
                case "cat":
                    laterElements = new[] { "val", "smooth", "trendline", "errBars" };
                    break;
                case "xVal":
                    laterElements = new[] { "yVal", "smooth", "trendline", "errBars" };
                    break;
                default:
                    laterElements = new string[0];
                    break;
            }

            foreach (var later in laterElements)
            {
                var anchor = series.Element(C + later);
                if (anchor != null)
                {
                    anchor.AddBeforeSelf(container);
                    return;
                }
            }

            series.Add(container);
        }
    }
}
