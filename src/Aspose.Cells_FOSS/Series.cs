// Серия данных диаграммы — аналог Aspose.Cells.ChartSeries.
//
// Правка идёт прямо в XML диаграммы: чтение сразу после записи возвращает
// записанное значение, поэтому ошибку видно на месте, а не у заказчика.

using System;
using Aspose.Cells_FOSS;
using Aspose.Cells_FOSS.Core;

namespace Aspose.Cells_FOSS.Charts
{
    public sealed class Series
    {
        private readonly ChartModel _model;
        private readonly int _index;

        internal Series(ChartModel model, int index)
        {
            _model = model;
            _index = index;
        }

        /// <summary>Порядковый номер серии (с нуля).</summary>
        public int Index
        {
            get { return _index; }
        }

        /// <summary>
        /// Формула значений серии, например "=ТЭП!$N$11:$N$40".
        /// Для точечной диаграммы это ось значений (yVal).
        /// </summary>
        public string Values
        {
            get { return ChartSeriesXml.GetFormula(_model.RawChartXml, _index, false); }
            set { _model.RawChartXml = ChartSeriesXml.SetFormula(_model.RawChartXml, _index, false, value); }
        }

        /// <summary>
        /// Формула категорий серии. Для точечной диаграммы это ось X (xVal).
        /// </summary>
        public string XValues
        {
            get { return ChartSeriesXml.GetFormula(_model.RawChartXml, _index, true); }
            set { _model.RawChartXml = ChartSeriesXml.SetFormula(_model.RawChartXml, _index, true, value); }
        }

        public override string ToString()
        {
            return "Series " + _index;
        }
    }

    /// <summary>Коллекция серий диаграммы.</summary>
    public sealed class SeriesCollection
    {
        private readonly ChartModel _model;

        internal SeriesCollection(ChartModel model)
        {
            _model = model;
        }

        /// <summary>Количество серий в диаграмме.</summary>
        public int Count
        {
            get { return ChartSeriesXml.GetSeriesCount(_model.RawChartXml); }
        }

        /// <summary>Серия по индексу. Неверный индекс — исключение, а не пропуск.</summary>
        public Series this[int index]
        {
            get
            {
                // Проверяем сразу: дальше код работает с уже валидным индексом.
                if (index < 0 || index >= Count)
                {
                    throw new CellsException(
                        "Series index " + index + " is out of range. The chart contains " +
                        Count + " series.");
                }
                return new Series(_model, index);
            }
        }
    }
}
