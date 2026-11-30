using System.IO;
using System.Collections.Generic;
using System;
using Aspose.Cells_FOSS.Core;

namespace Aspose.Cells_FOSS
{
    /// <summary>
    /// Encapsulates a single worksheet and its supported v0.1 worksheet features.
    /// </summary>
    /// <example>
    /// <code>
    /// var workbook = new Workbook();
    /// var sheet = workbook.Worksheets[0];
    ///
    /// sheet.Name = "Data";
    /// sheet.Cells["A1"].PutValue("North");
    /// sheet.Cells["B1"].PutValue(42);
    /// sheet.Zoom = 120;
    /// sheet.PageSetup.Orientation = PageOrientationType.Landscape;
    /// </code>
    /// </example>
    public class Worksheet
    {
        private readonly Workbook _workbook;
        private readonly WorksheetModel _model;
        private readonly Cells _cells;
        private readonly HyperlinkCollection _hyperlinks;
        private readonly ValidationCollection _validations;
        private readonly ConditionalFormattingCollection _conditionalFormattings;
        private readonly PageSetup _pageSetup;
        private readonly WorksheetProtection _protection;
        private readonly AutoFilter _autoFilter;
        private readonly ListObjectCollection _listObjects;
        private readonly PictureCollection _pictures;
        private readonly ShapeCollection _shapes;
        private readonly Charts.ChartCollection _charts;
        private readonly CommentCollection _comments;

        internal Worksheet(Workbook workbook, WorksheetModel model)
        {
            _workbook = workbook;
            _model = model;
            _cells = new Cells(this);
            _hyperlinks = new HyperlinkCollection(model.Hyperlinks);
            _validations = new ValidationCollection(model.Validations);
            _conditionalFormattings = new ConditionalFormattingCollection(model.ConditionalFormattings);
            _pageSetup = new PageSetup(model.PageSetup);
            _protection = new WorksheetProtection(model.Protection);
            _autoFilter = new AutoFilter(model.AutoFilter);
            _listObjects = new ListObjectCollection(model);
            _pictures = new PictureCollection(model);
            _shapes = new ShapeCollection(model);
            _charts = new Charts.ChartCollection(model);
            _comments = new CommentCollection(model.Comments);
        }

        internal WorksheetModel Model
        {
            get
            {
                return _model;
            }
        }

        internal Workbook Workbook
        {
            get
            {
                return _workbook;
            }
        }

        /// <summary>
        /// Gets or sets the worksheet name.
        /// </summary>
        public string Name
        {
            get
            {
                return _model.Name;
            }
            set
            {
                if (Compat.TextCompat.IsNullOrWhiteSpace(value)) throw new CellsException("Worksheet name must be non-empty.");
                _workbook.EnsureUniqueSheetName(value, _model);
                _model.Name = value;
            }
        }

        /// <summary>
        /// Gets or sets the worksheet visibility state.
        /// </summary>
        public VisibilityType VisibilityType
        {
            get
            {
                switch (_model.Visibility)
                {
                    case SheetVisibility.Hidden:
                        return Aspose.Cells_FOSS.VisibilityType.Hidden;
                    case SheetVisibility.VeryHidden:
                        return Aspose.Cells_FOSS.VisibilityType.VeryHidden;
                    default:
                        return Aspose.Cells_FOSS.VisibilityType.Visible;
                }
            }
            set
            {
                switch (value)
                {
                    case VisibilityType.Hidden:
                        _model.Visibility = SheetVisibility.Hidden;
                        break;
                    case VisibilityType.VeryHidden:
                        _model.Visibility = SheetVisibility.VeryHidden;
                        break;
                    default:
                        _model.Visibility = SheetVisibility.Visible;
                        break;
                }
            }
        }

        /// <summary>
        /// Gets or sets the worksheet tab color.
        /// </summary>
        public Color TabColor
        {
            get
            {
                if (_model.TabColor.HasValue)
                {
                    return Color.FromCore(_model.TabColor.Value);
                }

                return Color.Empty;
            }
            set
            {
                if (value.Equals(Color.Empty))
                {
                    _model.TabColor = null;
                    return;
                }

                _model.TabColor = value.ToCore();
            }
        }

        /// <summary>
        /// Gets or sets whether gridlines are shown in the worksheet view.
        /// </summary>
        public bool ShowGridlines
        {
            get
            {
                return _model.View.ShowGridLines;
            }
            set
            {
                _model.View.ShowGridLines = value;
            }
        }

        /// <summary>
        /// Gets or sets whether row and column headers are shown in the worksheet view.
        /// </summary>
        public bool ShowRowColumnHeaders
        {
            get
            {
                return _model.View.ShowRowColumnHeaders;
            }
            set
            {
                _model.View.ShowRowColumnHeaders = value;
            }
        }

        /// <summary>
        /// Gets or sets whether zero values are shown in the worksheet view.
        /// </summary>
        public bool ShowZeros
        {
            get
            {
                return _model.View.ShowZeros;
            }
            set
            {
                _model.View.ShowZeros = value;
            }
        }

        /// <summary>
        /// Gets or sets whether the worksheet view is right-to-left.
        /// </summary>
        public bool RightToLeft
        {
            get
            {
                return _model.View.RightToLeft;
            }
            set
            {
                _model.View.RightToLeft = value;
            }
        }

        /// <summary>
        /// Gets or sets the worksheet zoom percentage.
        /// </summary>
        /// <remarks>
        /// Valid zoom values range from 10 to 400, representing 10% to 400% zoom level.
        /// A value of 100 represents normal zoom (100%), lower values zoom out, higher values zoom in.
        /// The zoom setting affects the visual display of the worksheet but does not change the actual cell data.
        /// </remarks>
        /// <example>
        /// <code>
        /// var workbook = new Workbook();
        /// var worksheet = workbook.Worksheets[0];
        ///
        /// // Set zoom to 150% for better visibility
        /// worksheet.Zoom = 150;
        ///
        /// // Set zoom to 50% for overview
        /// worksheet.Zoom = 50;
        /// </code>
        /// </example>
        public int Zoom
        {
            get
            {
                return _model.View.ZoomScale;
            }
            set
            {
                if (value < 10 || value > 400)
                {
                    throw new CellsException("Zoom must be between 10 and 400.");
                }

                _model.View.ZoomScale = value;
            }
        }

        /// <summary>
        /// Gets the cell grid facade for the worksheet.
        /// </summary>
        /// <summary>Позиция листа в книге (ноль — первый).</summary>
        public int Index
        {
            get
            {
                var worksheets = _workbook.Model.Worksheets;
                for (var i = 0; i < worksheets.Count; i++)
                {
                    if (ReferenceEquals(worksheets[i], _model))
                    {
                        return i;
                    }
                }
                return -1;
            }
        }

        /// <summary>
        /// Освобождает ресурсы. Данные хранятся в книге, поэтому освобождать
        /// нечего — метод нужен для совместимости с Aspose.Cells.
        /// </summary>
        public void Dispose()
        {
        }

        /// <summary>
        /// Подбирает высоту строки под содержимое (приближённо: по числу
        /// переносов текста и ширине столбцов).
        /// </summary>
        public void AutoFitRow(int rowIndex)
        {
            if (rowIndex < 0) throw new CellsException("Row index must be non-negative.");

            const double defaultWidth = 8.43;
            const double lineHeight = 15.0;
            var lines = 1;

            foreach (var pair in _model.Cells)
            {
                if (pair.Key.RowIndex != rowIndex) continue;
                var text = new Cell(this, pair.Key).DisplayStringValue;
                if (string.IsNullOrEmpty(text)) continue;

                var width = defaultWidth;
                var columnModel = FindColumnModel(pair.Key.ColumnIndex);
                if (columnModel != null && columnModel.Width.HasValue && columnModel.Width.Value > 0)
                {
                    width = columnModel.Width.Value;
                }

                var cellLines = 1;
                foreach (var part in text.Split('\n'))
                {
                    var needed = (int)Math.Ceiling(part.Length / Math.Max(width, 1.0));
                    if (needed < 1) needed = 1;
                    cellLines += needed - 1;
                }
                if (cellLines > lines) lines = cellLines;
            }

            Cells.Rows[rowIndex].Height = lines * lineHeight;
        }

        /// <summary>Подбирает высоту всех использованных строк.</summary>
        public void AutoFitRows(AutoFitterOptions options)
        {
            var rows = new System.Collections.Generic.List<int>();
            foreach (var pair in _model.Cells)
            {
                if (!rows.Contains(pair.Key.RowIndex)) rows.Add(pair.Key.RowIndex);
            }
            rows.Sort();
            foreach (var row in rows)
            {
                AutoFitRow(row);
            }
        }

        private Core.ColumnRangeModel FindColumnModel(int columnIndex)
        {
            foreach (var range in _model.Columns)
            {
                if (columnIndex >= range.MinColumnIndex &&
                    columnIndex <= range.MaxColumnIndex)
                {
                    return range;
                }
            }
            return null;
        }

        /// <summary>
        /// Копирует содержимое другого листа: ячейки (значения, формулы,
        /// оформление), объединения, ширины столбцов и высоты строк.
        /// Имя листа не меняется.
        /// </summary>
        public void Copy(Worksheet source)
        {
            if (source == null) throw new ArgumentNullException("source");
            if (ReferenceEquals(source, this))
            {
                return;
            }

            _model.Cells.Clear();
            _model.MergeRegions.Clear();
            _model.Columns.Clear();
            _model.Rows.Clear();

            foreach (var pair in source.Model.Cells)
            {
                _model.Cells.Add(new Core.CellAddress(pair.Key.RowIndex, pair.Key.ColumnIndex), pair.Value);
            }

            foreach (var merge in source.Model.MergeRegions)
            {
                _model.MergeRegions.Add(merge);
            }

            foreach (var column in source.Model.Columns)
            {
                _model.Columns.Add(column);
            }

            foreach (var row in source.Model.Rows)
            {
                _model.Rows.Add(row.Key, row.Value);
            }

            // Рисунки и диаграммы тоже переносятся: иначе на листе-приёмнике
            // остались бы его собственные, а скопированные потерялись.
            _model.Pictures.Clear();
            foreach (var picture in source.Model.Pictures)
            {
                _model.Pictures.Add(ClonePicture(picture));
            }

            _model.Charts.Clear();
            foreach (var chart in source.Model.Charts)
            {
                _model.Charts.Add(CloneChart(chart));
            }
        }

        private static Core.PictureModel ClonePicture(Core.PictureModel source)
        {
            var clone = new Core.PictureModel
            {
                Name = source.Name,
                UpperLeftRow = source.UpperLeftRow,
                UpperLeftColumn = source.UpperLeftColumn,
                UpperLeftRowOffset = source.UpperLeftRowOffset,
                UpperLeftColumnOffset = source.UpperLeftColumnOffset,
                LowerRightRow = source.LowerRightRow,
                LowerRightColumn = source.LowerRightColumn,
                LowerRightRowOffset = source.LowerRightRowOffset,
                LowerRightColumnOffset = source.LowerRightColumnOffset,
                ExtentCx = source.ExtentCx,
                ExtentCy = source.ExtentCy,
                ImageExtension = source.ImageExtension,
                ImageData = source.ImageData,
            };
            return clone;
        }

        private static Core.ChartModel CloneChart(Core.ChartModel source)
        {
            var clone = new Core.ChartModel
            {
                Name = source.Name,
                ChartType = source.ChartType,
                UpperLeftRow = source.UpperLeftRow,
                UpperLeftColumn = source.UpperLeftColumn,
                UpperLeftRowOffset = source.UpperLeftRowOffset,
                UpperLeftColumnOffset = source.UpperLeftColumnOffset,
                LowerRightRow = source.LowerRightRow,
                LowerRightColumn = source.LowerRightColumn,
                LowerRightRowOffset = source.LowerRightRowOffset,
                LowerRightColumnOffset = source.LowerRightColumnOffset,
                ExtentCx = source.ExtentCx,
                ExtentCy = source.ExtentCy,
                RawChartXml = source.RawChartXml,
                RawGraphicFrameXml = source.RawGraphicFrameXml,
                IsChartEx = source.IsChartEx,
            };
            foreach (var companion in source.CompanionFiles)
            {
                clone.CompanionFiles.Add(companion);
            }
            return clone;
        }

        /// <summary>Горизонтальные разрывы страниц (по строкам).</summary>
        public HorizontalPageBreakCollection HorizontalPageBreaks
        {
            get { return new HorizontalPageBreakCollection(_model.PageSetup.HorizontalPageBreaks); }
        }

        /// <summary>Вертикальные разрывы страниц (по столбцам).</summary>
        public VerticalPageBreakCollection VerticalPageBreaks
        {
            get { return new VerticalPageBreakCollection(_model.PageSetup.VerticalPageBreaks); }
        }

        public Cells Cells
        {
            get
            {
                return _cells;
            }
        }

        /// <summary>
        /// Gets the worksheet hyperlink collection.
        /// </summary>
        public HyperlinkCollection Hyperlinks
        {
            get
            {
                return _hyperlinks;
            }
        }

        /// <summary>
        /// Gets the worksheet data validation collection.
        /// </summary>
        public ValidationCollection Validations
        {
            get
            {
                return _validations;
            }
        }

        /// <summary>
        /// Gets the worksheet conditional formatting collection.
        /// </summary>
        public ConditionalFormattingCollection ConditionalFormattings
        {
            get
            {
                return _conditionalFormattings;
            }
        }

        /// <summary>
        /// Gets page setup settings for the worksheet.
        /// </summary>
        public PageSetup PageSetup
        {
            get
            {
                return _pageSetup;
            }
        }

        /// <summary>
        /// Gets worksheet protection settings.
        /// </summary>
        public WorksheetProtection Protection
        {
            get
            {
                return _protection;
            }
        }

        /// <summary>
        /// Gets auto-filter settings for the worksheet.
        /// </summary>
        public AutoFilter AutoFilter
        {
            get
            {
                return _autoFilter;
            }
        }

        /// <summary>
        /// Gets the collection of Excel tables on this worksheet.
        /// </summary>
        public ListObjectCollection ListObjects
        {
            get
            {
                return _listObjects;
            }
        }

        /// <summary>
        /// Gets the collection of pictures on this worksheet.
        /// </summary>
        public PictureCollection Pictures
        {
            get
            {
                return _pictures;
            }
        }

        /// <summary>
        /// Gets the collection of drawing objects (shapes) on this worksheet.
        /// </summary>
        public ShapeCollection Shapes
        {
            get
            {
                return _shapes;
            }
        }

        /// <summary>
        /// Gets the collection of charts on this worksheet.
        /// </summary>
        public Charts.ChartCollection Charts
        {
            get
            {
                return _charts;
            }
        }

        /// <summary>
        /// Gets the collection of comments (legacy notes) on this worksheet.
        /// </summary>
        public CommentCollection Comments
        {
            get
            {
                return _comments;
            }
        }

        /// <summary>
        /// Marks the worksheet as protected using the current protection settings.
        /// </summary>
        public void Protect()
        {
            _model.Protection.IsProtected = true;
        }

        /// <summary>
        /// Clears worksheet protection and resets supported protection flags.
        /// </summary>
        public void Unprotect()
        {
            _protection.Reset();
        }
    }
}
