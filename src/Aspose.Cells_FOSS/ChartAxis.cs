// Ось диаграммы — минимальный аналог Aspose.Cells.Charts.Axis.
//
// Пока поддержан только максимум оси: именно это использует клиент
// (CategoryAxis.IsAutomaticMaxValue / MaxValue), чтобы ограничить
// количество показываемых рейсов в диаграмме.

using System.Globalization;
using Aspose.Cells_FOSS.Core;

namespace Aspose.Cells_FOSS.Charts
{
    public sealed class Axis
    {
        private readonly ChartModel _model;
        private readonly bool _category;

        internal Axis(ChartModel model, bool category)
        {
            _model = model;
            _category = category;
        }

        /// <summary>
        /// Автоматический максимум оси. false — использовать MaxValue.
        /// </summary>
        public bool IsAutomaticMaxValue
        {
            get { return !ChartHasMax(_model.RawChartXml, _category); }
            set
            {
                if (value)
                {
                    _model.RawChartXml = ChartXml.ClearAxisMax(_model.RawChartXml, _category);
                }
                else
                {
                    _model.RawChartXml = ChartXml.SetAxisMax(_model.RawChartXml, _category, 0);
                }
            }
        }

        /// <summary>Максимум оси.</summary>
        public object MaxValue
        {
            get
            {
                return ChartGetMax(_model.RawChartXml, _category);
            }
            set
            {
                if (value == null)
                {
                    _model.RawChartXml = ChartXml.ClearAxisMax(_model.RawChartXml, _category);
                    return;
                }
                var number = System.Convert.ToDouble(value, CultureInfo.InvariantCulture);
                _model.RawChartXml = ChartXml.SetAxisMax(_model.RawChartXml, _category, number);
            }
        }

        private static bool ChartHasMax(string raw, bool category)
        {
            return ChartGetMax(raw, category) != null;
        }

        private static double? ChartGetMax(string raw, bool category)
        {
            if (string.IsNullOrEmpty(raw))
            {
                return null;
            }

            var document = System.Xml.Linq.XDocument.Parse(raw);
            var c = System.Xml.Linq.XNamespace.Get("http://schemas.openxmlformats.org/drawingml/2006/chart");
            var axis = category
                ? FirstOrNull(document.Descendants(c + "catAx")) ?? FirstOrNull(document.Descendants(c + "valAx"))
                : FirstOrNull(document.Descendants(c + "valAx"));
            if (axis == null)
            {
                return null;
            }

            var scaling = axis.Element(c + "scaling");
            var max = scaling == null ? null : scaling.Element(c + "max");
            if (max == null)
            {
                return null;
            }

            var attribute = max.Attribute("val");
            double parsed;
            if (attribute != null && double.TryParse(attribute.Value, NumberStyles.Float,
                    CultureInfo.InvariantCulture, out parsed))
            {
                return parsed;
            }
            return null;
        }

        private static System.Xml.Linq.XElement FirstOrNull(System.Collections.Generic.IEnumerable<System.Xml.Linq.XElement> items)
        {
            foreach (var item in items)
            {
                return item;
            }
            return null;
        }
    }
}
