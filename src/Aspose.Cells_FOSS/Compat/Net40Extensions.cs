// Расширения, которых нет в .NET 3.5 (Stream.CopyTo, StringBuilder.Clear).
//
// Классы объявлены в пространстве имён System, чтобы не требовать
// отдельного using в каждом файле: using System уже есть почти везде.

namespace System
{
    /// <summary>Замена Stream.CopyTo (.NET 4.0).</summary>
    public static class StreamExtensions
    {
        public static void CopyTo(this System.IO.Stream source, System.IO.Stream destination)
        {
            CopyTo(source, destination, 81920);
        }

        public static void CopyTo(this System.IO.Stream source, System.IO.Stream destination, int bufferSize)
        {
            var buffer = new byte[bufferSize];
            int read;
            while ((read = source.Read(buffer, 0, buffer.Length)) > 0)
            {
                destination.Write(buffer, 0, read);
            }
        }
    }

    /// <summary>Замена StringBuilder.Clear (.NET 4.0).</summary>
    public static class StringBuilderExtensions
    {
        public static System.Text.StringBuilder Clear(this System.Text.StringBuilder builder)
        {
            builder.Length = 0;
            return builder;
        }
    }
}
