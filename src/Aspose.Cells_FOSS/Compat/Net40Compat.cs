// Совместимость с API, появившимися в .NET 4.0+, при сборке под .NET 3.5.
//
// Всё это — тонкие обёртки, поведение совпадает с оригиналом.

using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace Aspose.Cells_FOSS.Compat
{
    /// <summary>Замена string.IsNullOrWhiteSpace (.NET 4.0).</summary>
    public static class TextCompat
    {
        public static bool IsNullOrWhiteSpace(string value)
        {
            if (value == null)
            {
                return true;
            }
            for (var i = 0; i < value.Length; i++)
            {
                if (!char.IsWhiteSpace(value[i]))
                {
                    return false;
                }
            }
            return true;
        }
    }

    /// <summary>Замена Array.Empty&lt;T&gt;() (.NET 4.6).</summary>
    public static class ArrayCompat
    {
        public static T[] Empty<T>()
        {
            return new T[0];
        }
    }

    /// <summary>Замена Guid.TryParse (.NET 4.0).</summary>
    public static class GuidCompat
    {
        public static bool TryParse(string value, out Guid result)
        {
            try
            {
                result = new Guid(value);
                return true;
            }
            catch (Exception)
            {
                result = Guid.Empty;
                return false;
            }
        }
    }

}
