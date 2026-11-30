// Аналог Aspose.Cells.AutoFitterOptions: параметры автоподбора размеров.
// Клиент использует его только для вызова AutoFitRows, поэтому набор
// свойств минимальный.

namespace Aspose.Cells_FOSS
{
    public sealed class AutoFitterOptions
    {
        /// <summary>Учитывать объединённые ячейки.</summary>
        public bool AutoFitMergedCells { get; set; }

        /// <summary>Подбирать только для видимых строк.</summary>
        public bool OnlyAuto { get; set; }
    }
}
