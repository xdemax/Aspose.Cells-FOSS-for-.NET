// Range — прямоугольный диапазон ячеек (аналог Aspose.Cells.Range).
//
// Реализованы только те операции, которые использует клиент:
//   SetOutlineBorders(...) — рамка по периметру диапазона;
//   Copy(...)              — копирование значений и стилей;
//   Merge()                — объединение диапазона в одну ячейку.

using System;
using Aspose.Cells_FOSS.Core;

namespace Aspose.Cells_FOSS
{
    public sealed class Range
    {
        private readonly Worksheet _worksheet;
        private readonly int _firstRow;
        private readonly int _firstColumn;
        private readonly int _rowCount;
        private readonly int _columnCount;

        internal Range(Worksheet worksheet, int firstRow, int firstColumn, int rowCount, int columnCount)
        {
            if (worksheet == null) throw new ArgumentNullException("worksheet");
            if (rowCount <= 0) throw new CellsException("Range row count must be positive.");
            if (columnCount <= 0) throw new CellsException("Range column count must be positive.");

            _worksheet = worksheet;
            _firstRow = firstRow;
            _firstColumn = firstColumn;
            _rowCount = rowCount;
            _columnCount = columnCount;
        }

        public int FirstRow { get { return _firstRow; } }

        public int FirstColumn { get { return _firstColumn; } }

        public int RowCount { get { return _rowCount; } }

        public int ColumnCount { get { return _columnCount; } }

        public string Address
        {
            get
            {
                return new CellAddress(_firstRow, _firstColumn).ToString() + ":" +
                       new CellAddress(_firstRow + _rowCount - 1, _firstColumn + _columnCount - 1).ToString();
            }
        }

        /// <summary>
        /// Ставит рамку по периметру диапазона.
        /// </summary>
        public void SetOutlineBorders(CellBorderType borderStyle, Color borderColor)
        {
            var styleType = ToBorderStyle(borderStyle);
            if (styleType == BorderStyleType.None)
            {
                return;
            }

            for (var r = 0; r < _rowCount; r++)
            {
                for (var c = 0; c < _columnCount; c++)
                {
                    var cell = _worksheet.Cells[_firstRow + r, _firstColumn + c];
                    var style = cell.GetStyle();
                    var borders = style.Borders;

                    if (r == 0)
                    {
                        borders.Top.LineStyle = styleType;
                        borders.Top.Color = borderColor;
                    }
                    if (r == _rowCount - 1)
                    {
                        borders.Bottom.LineStyle = styleType;
                        borders.Bottom.Color = borderColor;
                    }
                    if (c == 0)
                    {
                        borders.Left.LineStyle = styleType;
                        borders.Left.Color = borderColor;
                    }
                    if (c == _columnCount - 1)
                    {
                        borders.Right.LineStyle = styleType;
                        borders.Right.Color = borderColor;
                    }

                    cell.SetStyle(style);
                }
            }
        }

        /// <summary>
        /// Копирует значения, формулы и стили из другого диапазона.
        /// Размеры диапазонов должны совпадать.
        /// </summary>
        public void Copy(Range source)
        {
            if (source == null) throw new ArgumentNullException("source");
            if (source._rowCount != _rowCount || source._columnCount != _columnCount)
            {
                throw new CellsException("Source and destination ranges must have the same size.");
            }

            for (var r = 0; r < _rowCount; r++)
            {
                for (var c = 0; c < _columnCount; c++)
                {
                    var from = source._worksheet.Cells[source._firstRow + r, source._firstColumn + c];
                    var to = _worksheet.Cells[_firstRow + r, _firstColumn + c];

                    var formula = from.Formula;
                    if (!string.IsNullOrEmpty(formula))
                    {
                        to.Formula = formula;
                    }
                    else
                    {
                        to.Value = from.Value;
                    }
                    to.SetStyle(from.GetStyle());
                }
            }
        }

        /// <summary>Объединяет диапазон в одну ячейку.</summary>
        public void Merge()
        {
            _worksheet.Cells.Merge(_firstRow, _firstColumn, _rowCount, _columnCount);
        }

        internal static BorderStyleType ToBorderStyle(CellBorderType borderType)
        {
            switch (borderType)
            {
                case CellBorderType.Thin: return BorderStyleType.Thin;
                case CellBorderType.Medium: return BorderStyleType.Medium;
                case CellBorderType.Thick: return BorderStyleType.Thick;
                case CellBorderType.Dotted: return BorderStyleType.Dotted;
                case CellBorderType.Dashed: return BorderStyleType.Dashed;
                case CellBorderType.Double: return BorderStyleType.Double;
                case CellBorderType.Hair: return BorderStyleType.Hair;
                case CellBorderType.MediumDashed: return BorderStyleType.MediumDashed;
                case CellBorderType.DashDot: return BorderStyleType.DashDot;
                case CellBorderType.MediumDashDot: return BorderStyleType.MediumDashDot;
                case CellBorderType.DashDotDot: return BorderStyleType.DashDotDot;
                case CellBorderType.MediumDashDotDot: return BorderStyleType.MediumDashDotDot;
                default: return BorderStyleType.None;
            }
        }
    }
}
