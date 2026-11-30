// Заголовок диаграммы (аналог Aspose.Cells.Charts.Title).

using System;
using Aspose.Cells_FOSS.Core;

namespace Aspose.Cells_FOSS.Charts
{
    public sealed class ChartTitle
    {
        private readonly ChartModel _model;

        internal ChartTitle(ChartModel model)
        {
            _model = model;
        }

        /// <summary>Текст заголовка.</summary>
        public string Text
        {
            get { return ChartXml.GetTitle(_model.RawChartXml); }
            set { _model.RawChartXml = ChartXml.SetTitle(_model.RawChartXml, value); }
        }
    }
}
