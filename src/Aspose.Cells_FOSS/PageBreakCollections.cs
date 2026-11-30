// Коллекции разрывов страниц — аналоги Aspose.Cells.
//
// В модели разрывы хранятся как индексы строк и столбцов
// (PageSetupModel.HorizontalPageBreaks / VerticalPageBreaks) и пишутся
// сериализатором в rowBreaks/colBreaks. Здесь только удобный API.

using System;
using System.Collections.Generic;
using Aspose.Cells_FOSS.Core;

namespace Aspose.Cells_FOSS
{
    /// <summary>Горизонтальные (по строкам) разрывы страниц.</summary>
    public sealed class HorizontalPageBreakCollection
    {
        private readonly List<int> _breaks;

        internal HorizontalPageBreakCollection(List<int> breaks)
        {
            _breaks = breaks;
        }

        /// <summary>Количество разрывов.</summary>
        public int Count
        {
            get { return _breaks.Count; }
        }

        /// <summary>Индекс строки, на которой стоит разрыв.</summary>
        public int this[int index]
        {
            get
            {
                if (index < 0 || index >= _breaks.Count)
                {
                    throw new CellsException("Page break index " + index + " is out of range.");
                }
                return _breaks[index];
            }
        }

        /// <summary>Удаляет все разрывы.</summary>
        public void Clear()
        {
            _breaks.Clear();
        }

        /// <summary>Разрыв перед строкой с указанным номером.</summary>
        public void Add(int row)
        {
            if (row < 0) throw new CellsException("Row index must be non-negative.");
            if (!_breaks.Contains(row))
            {
                _breaks.Add(row);
                _breaks.Sort();
            }
        }

        /// <summary>Разрыв перед строкой, в которой находится ячейка "M30".</summary>
        public void Add(string cellName)
        {
            if (cellName == null) throw new ArgumentNullException("cellName");
            Add(CellAddress.Parse(cellName).RowIndex);
        }

        /// <summary>Разрыв перед строкой; диапазон столбцов в модели не хранится.</summary>
        public void Add(int row, int startColumn, int endColumn)
        {
            Add(row);
        }
    }

    /// <summary>Вертикальные (по столбцам) разрывы страниц.</summary>
    public sealed class VerticalPageBreakCollection
    {
        private readonly List<int> _breaks;

        internal VerticalPageBreakCollection(List<int> breaks)
        {
            _breaks = breaks;
        }

        /// <summary>Количество разрывов.</summary>
        public int Count
        {
            get { return _breaks.Count; }
        }

        /// <summary>Индекс столбца, на котором стоит разрыв.</summary>
        public int this[int index]
        {
            get
            {
                if (index < 0 || index >= _breaks.Count)
                {
                    throw new CellsException("Page break index " + index + " is out of range.");
                }
                return _breaks[index];
            }
        }

        /// <summary>Удаляет все разрывы.</summary>
        public void Clear()
        {
            _breaks.Clear();
        }

        /// <summary>Разрыв перед столбцом с указанным номером.</summary>
        public void Add(int column)
        {
            if (column < 0) throw new CellsException("Column index must be non-negative.");
            if (!_breaks.Contains(column))
            {
                _breaks.Add(column);
                _breaks.Sort();
            }
        }

        /// <summary>Разрыв перед столбцом, в котором находится ячейка "M30".</summary>
        public void Add(string cellName)
        {
            if (cellName == null) throw new ArgumentNullException("cellName");
            Add(CellAddress.Parse(cellName).ColumnIndex);
        }

        /// <summary>Разрыв перед столбцом; диапазон строк в модели не хранится.</summary>
        public void Add(int column, int startRow, int endRow)
        {
            Add(column);
        }
    }
}
