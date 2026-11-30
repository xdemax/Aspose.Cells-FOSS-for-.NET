using System.IO;
using System.Collections.Generic;
using System;
namespace Aspose.Cells_FOSS
{
    /// <summary>
    /// Specifies save format.
    /// </summary>
    public enum SaveFormat
    {
        /// <summary>
        /// Office Open XML spreadsheet (.xlsx).
        /// </summary>
        Xlsx,

        /// <summary>
        /// Старый бинарный формат Excel (.xls). Чтение и запись не поддерживаются:
        /// значение оставлено для совместимости исходного кода, сохранение
        /// бросает исключение с объяснением.
        /// </summary>
        Excel97To2003,

        /// <summary>
        /// Portable Document Format (.pdf), produced by the SkiaSharp-based renderer.
        /// </summary>
        Pdf
    }
}
