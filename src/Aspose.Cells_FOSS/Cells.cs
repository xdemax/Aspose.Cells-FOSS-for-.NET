using System.IO;
using System.Collections.Generic;
using System;
using Aspose.Cells_FOSS.Core;

namespace Aspose.Cells_FOSS
{
    /// <summary>
    /// Provides access to worksheet cells, rows, columns, and merged ranges.
    /// </summary>
    /// <example>
    /// <code>
    /// var workbook = new Workbook();
    /// var cells = workbook.Worksheets[0].Cells;
    ///
    /// cells["A1"].PutValue("Total");
    /// cells[1, 1].PutValue(125.75);
    /// cells.Merge(0, 0, 1, 2);
    /// </code>
    /// </example>
    public class Cells
    {
        private readonly Worksheet _worksheet;
        private readonly RowCollection _rows;
        private readonly ColumnCollection _columns;

        internal Cells(Worksheet worksheet)
        {
            _worksheet = worksheet;
            _rows = new RowCollection(worksheet);
            _columns = new ColumnCollection(worksheet);
        }

        /// <summary>
        /// Gets a cell by A1 reference such as <c>A1</c> or <c>BC12</c>.
        /// </summary>
        public Cell this[string cellName]
        {
            get
            {
                try
                {
                    // The public API uses Aspose-style CellsException rather than exposing
                    // the lower-level argument validation coming from A1 parsing.
                    return new Cell(_worksheet, CellAddress.Parse(cellName));
                }
                catch (ArgumentException exception)
                {
                    throw new CellsException(exception.Message, exception);
                }
            }
        }

        /// <summary>
        /// Gets a cell by zero-based row and column index.
        /// </summary>
        public Cell this[int row, int column]
        {
            get
            {
                if (row < 0 || column < 0) throw new CellsException("Row and column indices must be non-negative.");
                return new Cell(_worksheet, new CellAddress(row, column));
            }
        }

        /// <summary>
        /// Gets row-level settings for the worksheet.
        /// </summary>
        public RowCollection Rows
        {
            get
            {
                return _rows;
            }
        }

        /// <summary>
        /// Gets or sets the default style of the worksheet cells scope.
        /// </summary>
        public Style Style
        {
            get
            {
                return Style.FromCore(_worksheet.Workbook.Model.DefaultStyle.Clone());
            }
            set
            {
                if (value == null) throw new ArgumentNullException(nameof(value));
                _worksheet.Workbook.Model.DefaultStyle = value.ToCore();
            }
        }

        /// <summary>
        /// Gets column-level settings for the worksheet.
        /// </summary>
        public ColumnCollection Columns
        {
            get
            {
                return _columns;
            }
        }

        /// <summary>
        /// Gets the current merged-cell regions in worksheet order.
        /// </summary>
        public IList<CellArea> MergedCells
        {
            get
            {
                var mergedCells = new List<CellArea>(_worksheet.Model.MergeRegions.Count);
                foreach (var region in _worksheet.Model.MergeRegions)
                {
                    mergedCells.Add(CellArea.CreateCellArea(region.FirstRow, region.FirstColumn, region.FirstRow + region.TotalRows - 1, region.FirstColumn + region.TotalColumns - 1));
                }

                return mergedCells;
            }
        }

        /// <summary>
        /// Merges a rectangular cell region using zero-based coordinates.
        /// </summary>
        /// <summary>
        /// Ищет ячейку по значению или формуле.
        /// </summary>
        /// <param name="what">Что искать.</param>
        /// <param name="previousCell">Ячейка, после которой продолжать поиск (может быть null).</param>
        /// <param name="options">Параметры поиска; null — искать по значениям, полное совпадение.</param>
        /// <returns>Найденная ячейка или null.</returns>
        public Cell Find(string what, Cell previousCell, FindOptions options)
        {
            if (what == null) throw new ArgumentNullException("what");

            var settings = options ?? new FindOptions();
            var entries = new System.Collections.Generic.List<Core.CellAddress>(
                _worksheet.Model.Cells.Keys);
            entries.Sort(delegate(Core.CellAddress left, Core.CellAddress right)
            {
                if (left.RowIndex != right.RowIndex) return left.RowIndex.CompareTo(right.RowIndex);
                return left.ColumnIndex.CompareTo(right.ColumnIndex);
            });

            var startAfter = previousCell == null;
            foreach (var address in entries)
            {
                if (!startAfter)
                {
                    if (previousCell != null &&
                        address.RowIndex == previousCell.Row && address.ColumnIndex == previousCell.Column)
                    {
                        startAfter = true;
                    }
                    continue;
                }

                var cell = new Cell(_worksheet, address);
                var text = settings.LookInType == LookInType.Formulas
                    ? (cell.Formula ?? string.Empty)
                    : cell.DisplayStringValue;
                if (text == null) continue;

                if (Matches(text, what, settings.LookAtType, settings.CaseSensitive))
                {
                    return cell;
                }
            }
            return null;
        }

        private static bool Matches(string text, string what, LookAtType lookAt, bool caseSensitive)
        {
            var comparison = caseSensitive
                ? StringComparison.Ordinal
                : StringComparison.OrdinalIgnoreCase;
            switch (lookAt)
            {
                case LookAtType.Contains:
                    return text.IndexOf(what, comparison) >= 0;
                case LookAtType.StartWith:
                    return text.StartsWith(what, comparison);
                case LookAtType.EndWith:
                    return text.EndsWith(what, comparison);
                default:
                    return string.Equals(text, what, comparison);
            }
        }

        /// <summary>Высота строки в пунктах (по умолчанию 15).</summary>
        public double GetRowHeight(int row)
        {
            Core.RowModel model;
            if (_worksheet.Model.Rows.TryGetValue(row, out model) && model.Height.HasValue)
            {
                return model.Height.Value;
            }
            return 15.0;
        }

        /// <summary>Задаёт высоту строки в пунктах.</summary>
        public void SetRowHeight(int row, double height)
        {
            Rows[row].Height = height;
        }

        /// <summary>
        /// Вставляет пустую строку: ячейки, объединения и высоты строк ниже
        /// сдвигаются вниз.
        /// </summary>
        public void InsertRow(int rowIndex)
        {
            if (rowIndex < 0) throw new CellsException("Row index must be non-negative.");

            var model = _worksheet.Model;
            var moved = new System.Collections.Generic.Dictionary<Core.CellAddress, Core.CellRecord>();
            foreach (var pair in model.Cells)
            {
                var address = pair.Key;
                var newRow = address.RowIndex >= rowIndex ? address.RowIndex + 1 : address.RowIndex;
                moved.Add(new Core.CellAddress(newRow, address.ColumnIndex), pair.Value);
            }
            model.Cells.Clear();
            foreach (var pair in moved)
            {
                model.Cells.Add(pair.Key, pair.Value);
            }

            var insertedMerges = new System.Collections.Generic.List<Core.MergeRegion>(model.MergeRegions.Count);
            foreach (var merge in model.MergeRegions)
            {
                if (merge.FirstRow >= rowIndex)
                {
                    insertedMerges.Add(new Core.MergeRegion(merge.FirstRow + 1, merge.FirstColumn,
                        merge.TotalRows, merge.TotalColumns));
                }
                else if (merge.FirstRow + merge.TotalRows > rowIndex)
                {
                    // Вставленная строка попала внутрь объединения — оно становится выше.
                    insertedMerges.Add(new Core.MergeRegion(merge.FirstRow, merge.FirstColumn,
                        merge.TotalRows + 1, merge.TotalColumns));
                }
                else
                {
                    insertedMerges.Add(merge);
                }
            }
            model.MergeRegions.Clear();
            model.MergeRegions.AddRange(insertedMerges);

            var rows = new System.Collections.Generic.Dictionary<int, Core.RowModel>();
            foreach (var pair in model.Rows)
            {
                rows.Add(pair.Key >= rowIndex ? pair.Key + 1 : pair.Key, pair.Value);
            }
            model.Rows.Clear();
            foreach (var pair in rows)
            {
                model.Rows.Add(pair.Key, pair.Value);
            }

            // 01.12.2026: Excel при вставке строки наследует оформление строки
            // выше. Без этого вставленные строки получали «пустой» стиль: пропадали
            // рамки, центровка, шрифт и числовой формат (в рапорте часы выглядели
            // как 0,166666672 вместо 0,17, а галочки — как «û»).
            int sourceRow = rowIndex - 1;
            if (sourceRow >= 0)
            {
                var inherited = new System.Collections.Generic.List<System.Collections.Generic.KeyValuePair<int, Core.CellRecord>>();
                foreach (var pair in model.Cells)
                {
                    if (pair.Key.RowIndex == sourceRow)
                    {
                        var blank = new Core.CellRecord();
                        blank.Style = pair.Value.Style;
                        blank.Kind = Core.CellValueKind.Blank;
                        inherited.Add(new System.Collections.Generic.KeyValuePair<int, Core.CellRecord>(
                            pair.Key.ColumnIndex, blank));
                    }
                }
                foreach (var pair in inherited)
                {
                    model.Cells[new Core.CellAddress(rowIndex, pair.Key)] = pair.Value;
                }

                Core.RowModel sourceRowModel;
                if (model.Rows.TryGetValue(sourceRow, out sourceRowModel))
                {
                    model.Rows[rowIndex] = sourceRowModel;
                }
            }
        }

        /// <summary>
        /// Копирует строку: значения, формулы, оформление и высоту.
        /// </summary>
        public void CopyRow(Cells sourceCells, int sourceRowIndex, int destinationRowIndex)
        {
            if (sourceCells == null) throw new ArgumentNullException("sourceCells");

            var source = sourceCells._worksheet;

            // Снимок строки: копирование может идти в тот же лист, а менять
            // коллекцию во время её перебора нельзя.
            var row = new System.Collections.Generic.List<Core.CellAddress>();
            foreach (var pair in source.Model.Cells)
            {
                if (pair.Key.RowIndex == sourceRowIndex)
                {
                    row.Add(pair.Key);
                }
            }
            row.Sort((left, right) => left.ColumnIndex.CompareTo(right.ColumnIndex));

            foreach (var address in row)
            {
                var pair = new System.Collections.Generic.KeyValuePair<Core.CellAddress, Core.CellRecord>(
                    address, source.Model.Cells[address]);

                var from = new Cell(source, pair.Key);
                var to = new Cell(_worksheet, new Core.CellAddress(destinationRowIndex, pair.Key.ColumnIndex));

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

            var height = sourceCells.GetRowHeight(sourceRowIndex);
            SetRowHeight(destinationRowIndex, height);
        }

        /// <summary>
        /// Удаляет столбцы: ячейки справа сдвигаются влево, объединения и
        /// ширины столбцов корректируются.
        /// </summary>
        public void DeleteColumns(int columnIndex, int totalColumns, bool updateReference)
        {
            if (columnIndex < 0) throw new CellsException("Column index must be non-negative.");
            // «Удалить 0 столбцов» — не ошибка: клиент считает количество как
            // 7 - число диаметров и при 8+ диаметрах получает ноль/минус.
            // Excel в такой ситуации ничего не делает.
            if (totalColumns <= 0)
            {
                return;
            }

            var lastDeleted = columnIndex + totalColumns - 1;
            var model = _worksheet.Model;

            var kept = new System.Collections.Generic.Dictionary<Core.CellAddress, Core.CellRecord>();
            foreach (var pair in model.Cells)
            {
                var column = pair.Key.ColumnIndex;
                if (column >= columnIndex && column <= lastDeleted)
                {
                    continue;
                }
                var newColumn = column > lastDeleted ? column - totalColumns : column;
                kept.Add(new Core.CellAddress(pair.Key.RowIndex, newColumn), pair.Value);
            }
            model.Cells.Clear();
            foreach (var pair in kept)
            {
                model.Cells.Add(pair.Key, pair.Value);
            }

            var survivingMerges = new System.Collections.Generic.List<Core.MergeRegion>(model.MergeRegions.Count);
            foreach (var merge in model.MergeRegions)
            {
                var start = merge.FirstColumn;
                var end = merge.FirstColumn + merge.TotalColumns - 1;

                if (start >= columnIndex && end <= lastDeleted)
                {
                    continue;   // объединение целиком внутри удалённых столбцов
                }

                if (start > lastDeleted) start -= totalColumns;
                else if (start >= columnIndex) start = columnIndex;

                if (end > lastDeleted) end -= totalColumns;
                else if (end >= columnIndex) end = columnIndex - 1;

                if (end < start)
                {
                    continue;
                }
                survivingMerges.Add(new Core.MergeRegion(merge.FirstRow, start,
                    merge.TotalRows, end - start + 1));
            }
            model.MergeRegions.Clear();
            model.MergeRegions.AddRange(survivingMerges);

            for (var i = model.Columns.Count - 1; i >= 0; i--)
            {
                var column = model.Columns[i];
                if (column.MinColumnIndex > lastDeleted)
                {
                    column.MinColumnIndex -= totalColumns;
                    column.MaxColumnIndex -= totalColumns;
                }
                else if (column.MaxColumnIndex >= columnIndex)
                {
                    column.MaxColumnIndex = System.Math.Max(column.MinColumnIndex - 1,
                        column.MaxColumnIndex - totalColumns);
                    if (column.MaxColumnIndex < column.MinColumnIndex)
                    {
                        model.Columns.RemoveAt(i);
                    }
                }
            }
        }

        /// <summary>
        /// Создаёт диапазон по адресу вида "A1:AD5".
        /// </summary>
        public Range CreateRange(string range)
        {
            if (range == null) throw new ArgumentNullException("range");
            var parts = range.Split(':');
            if (parts.Length != 2)
            {
                throw new CellsException("Range address must look like A1:B2.");
            }

            Core.CellAddress from;
            Core.CellAddress to;
            try
            {
                from = Core.CellAddress.Parse(parts[0]);
                to = Core.CellAddress.Parse(parts[1]);
            }
            catch (ArgumentException exception)
            {
                throw new CellsException(exception.Message, exception);
            }

            var firstRow = Math.Min(from.RowIndex, to.RowIndex);
            var firstColumn = Math.Min(from.ColumnIndex, to.ColumnIndex);
            var rowCount = Math.Abs(to.RowIndex - from.RowIndex) + 1;
            var columnCount = Math.Abs(to.ColumnIndex - from.ColumnIndex) + 1;
            return new Range(_worksheet, firstRow, firstColumn, rowCount, columnCount);
        }

        /// <summary>Сколько слияний пропущено из-за пересечения (диагностика).</summary>
        public static int SkippedMerges;

        public void Merge(int firstRow, int firstColumn, int totalRows, int totalColumns)
        {
            if (firstRow < 0 || firstColumn < 0) throw new CellsException("Merge origin indices must be non-negative.");
            if (totalRows <= 0 || totalColumns <= 0) throw new CellsException("Merge range dimensions must be positive.");

            // Пересекающиеся слияния в Excel невозможны: вторая операция просто
            // ничего не меняет. Раньше здесь бросалось исключение — старый код
            // клиента натыкался на него в отчётах (повторное слияние той же
            // области при повторном проходе по стволам/рейсам), и рапорт не
            // формировался вовсе. Теперь такое слияние пропускается, а счётчик
            // доступен для диагностики.
            var candidate = new MergeRegion(firstRow, firstColumn, totalRows, totalColumns);
            foreach (var existing in _worksheet.Model.MergeRegions)
            {
                if (Overlaps(existing, candidate))
                {
                    SkippedMerges++;
                    return;
                }
            }

            _worksheet.Model.MergeRegions.Add(candidate);
        }

        private static bool Overlaps(MergeRegion left, MergeRegion right)
        {
            var leftLastRow = left.FirstRow + left.TotalRows - 1;
            var leftLastColumn = left.FirstColumn + left.TotalColumns - 1;
            var rightLastRow = right.FirstRow + right.TotalRows - 1;
            var rightLastColumn = right.FirstColumn + right.TotalColumns - 1;

            return left.FirstRow <= rightLastRow
                && right.FirstRow <= leftLastRow
                && left.FirstColumn <= rightLastColumn
                && right.FirstColumn <= leftLastColumn;
        }
    }
}
