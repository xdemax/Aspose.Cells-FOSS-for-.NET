// Заглушка вместо Rendering.WorkbookPdfExporter.
//
// Оригинальный экспорт в PDF построен на SkiaSharp и в сборке под .NET 3.5
// недоступен (вся папка Rendering исключена). Клиенту PDF не нужен —
// сохраняем только .xlsx.

using System;
using System.IO;

namespace Aspose.Cells_FOSS.Rendering
{
    internal static class WorkbookPdfExporter
    {
        public static void Export(object model, Stream stream, PdfSaveOptions options)
        {
            throw new NotSupportedException("PDF export is not available in the .NET 3.5 build.");
        }
    }
}
