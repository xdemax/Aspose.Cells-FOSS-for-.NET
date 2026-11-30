// Совместимость с типами Aspose.Cells, которых нет в FOSS-библиотеке.
//
// Сделаны так, чтобы существующий код клиента (246 обращений) компилировался
// без правок: значения имеют неявные преобразования к внутренним типам
// библиотеки.

namespace Aspose.Cells_FOSS
{
    /// <summary>
    /// Выравнивание как в Aspose.Cells: одно значение используется и для
    /// горизонтали, и для вертикали. Каждая константа несёт оба смысла,
    /// поэтому неявное преобразование даёт правильный результат в обоих случаях.
    /// </summary>
    public struct TextAlignmentType
    {
        private readonly HorizontalAlignmentType _horizontal;
        private readonly VerticalAlignmentType _vertical;

        private TextAlignmentType(HorizontalAlignmentType horizontal, VerticalAlignmentType vertical)
        {
            _horizontal = horizontal;
            _vertical = vertical;
        }

        public static readonly TextAlignmentType General =
            new TextAlignmentType(HorizontalAlignmentType.General, VerticalAlignmentType.Bottom);

        public static readonly TextAlignmentType Left =
            new TextAlignmentType(HorizontalAlignmentType.Left, VerticalAlignmentType.Bottom);

        public static readonly TextAlignmentType Center =
            new TextAlignmentType(HorizontalAlignmentType.Center, VerticalAlignmentType.Center);

        public static readonly TextAlignmentType Right =
            new TextAlignmentType(HorizontalAlignmentType.Right, VerticalAlignmentType.Bottom);

        public static readonly TextAlignmentType Fill =
            new TextAlignmentType(HorizontalAlignmentType.Fill, VerticalAlignmentType.Bottom);

        public static readonly TextAlignmentType Justify =
            new TextAlignmentType(HorizontalAlignmentType.Justify, VerticalAlignmentType.Justify);

        public static readonly TextAlignmentType CenterContinuous =
            new TextAlignmentType(HorizontalAlignmentType.CenterContinuous, VerticalAlignmentType.Center);

        public static readonly TextAlignmentType Distributed =
            new TextAlignmentType(HorizontalAlignmentType.Distributed, VerticalAlignmentType.Distributed);

        public static readonly TextAlignmentType Top =
            new TextAlignmentType(HorizontalAlignmentType.General, VerticalAlignmentType.Top);

        public static readonly TextAlignmentType Bottom =
            new TextAlignmentType(HorizontalAlignmentType.General, VerticalAlignmentType.Bottom);

        public static implicit operator HorizontalAlignmentType(TextAlignmentType value)
        {
            return value._horizontal;
        }

        public static implicit operator VerticalAlignmentType(TextAlignmentType value)
        {
            return value._vertical;
        }

        public override string ToString()
        {
            return _horizontal.ToString() + "/" + _vertical;
        }
    }

    /// <summary>Тип заливки в терминах Aspose.Cells (BackgroundType).</summary>
    public struct BackgroundType
    {
        private readonly FillPattern _pattern;

        private BackgroundType(FillPattern pattern)
        {
            _pattern = pattern;
        }

        public static readonly BackgroundType None = new BackgroundType(FillPattern.None);
        public static readonly BackgroundType Solid = new BackgroundType(FillPattern.Solid);
        public static readonly BackgroundType MediumGray = new BackgroundType(FillPattern.MediumGray);
        public static readonly BackgroundType DarkGray = new BackgroundType(FillPattern.DarkGray);
        public static readonly BackgroundType LightGray = new BackgroundType(FillPattern.LightGray);
        public static readonly BackgroundType DarkHorizontal = new BackgroundType(FillPattern.DarkHorizontal);
        public static readonly BackgroundType DarkVertical = new BackgroundType(FillPattern.DarkVertical);
        public static readonly BackgroundType DarkDown = new BackgroundType(FillPattern.DarkDown);
        public static readonly BackgroundType DarkUp = new BackgroundType(FillPattern.DarkUp);
        public static readonly BackgroundType DarkGrid = new BackgroundType(FillPattern.DarkGrid);
        public static readonly BackgroundType DarkTrellis = new BackgroundType(FillPattern.DarkTrellis);
        public static readonly BackgroundType LightHorizontal = new BackgroundType(FillPattern.LightHorizontal);
        public static readonly BackgroundType LightVertical = new BackgroundType(FillPattern.LightVertical);
        public static readonly BackgroundType LightDown = new BackgroundType(FillPattern.LightDown);
        public static readonly BackgroundType LightUp = new BackgroundType(FillPattern.LightUp);
        public static readonly BackgroundType LightGrid = new BackgroundType(FillPattern.LightGrid);
        public static readonly BackgroundType LightTrellis = new BackgroundType(FillPattern.LightTrellis);

        public static implicit operator FillPattern(BackgroundType value)
        {
            return value._pattern;
        }
    }

    /// <summary>Тип границы в терминах Aspose.Cells (CellBorderType).</summary>
    public enum CellBorderType
    {
        None = 0,
        Thin = 1,
        Medium = 2,
        Dashed = 3,
        Dotted = 4,
        Thick = 5,
        Double = 6,
        Hair = 7,
        MediumDashed = 8,
        DashDot = 9,
        MediumDashDot = 10,
        DashDotDot = 11,
        MediumDashDotDot = 12
    }

    /// <summary>Где искать при поиске по ячейкам.</summary>
    public enum LookInType
    {
        Formulas = 0,
        Values = 1,
        Comments = 2
    }

    /// <summary>Как сравнивать найденное значение.</summary>
    public enum LookAtType
    {
        EntireContent = 0,
        StartWith = 1,
        EndWith = 2,
        Contains = 3
    }

    /// <summary>Параметры поиска по ячейкам (аналог Aspose.Cells.FindOptions).</summary>
    public sealed class FindOptions
    {
        public LookInType LookInType { get; set; }

        public LookAtType LookAtType { get; set; }

        public bool CaseSensitive { get; set; }
    }
}
