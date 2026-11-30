// Минимальная реализация System.IO.Compression.ZipArchive для .NET Framework 3.5.
//
// В 3.5 нет System.IO.Compression.ZipArchive (появился в 4.5), но есть
// DeflateStream в System.dll. Этого достаточно, чтобы читать и писать
// OOXML-пакеты (.xlsx) без внешних зависимостей.
//
// Поддерживается только то, что использует библиотека:
//   Read   — GetEntry(name), entry.Open(), entry.Length;
//   Create — CreateEntry(name[, level]), entry.Open();
//   Update — не поддерживается (не используется).

using System;
using System.Collections.Generic;
using System.IO;

namespace System.IO.Compression
{
    public enum CompressionLevel
    {
        Optimal = 0,
        Fastest = 1,
        NoCompression = 2
    }

    public enum ZipArchiveMode
    {
        Read = 0,
        Create = 1,
        Update = 2
    }

    /// <summary>
    /// Чтение и запись ZIP-архивов в памяти. Формат — классический ZIP
    /// без Zip64: имена в UTF-8, сжатие Deflate или Stored.
    /// </summary>
    public sealed class ZipArchive : IDisposable
    {
        private const uint LocalHeaderSignature = 0x04034b50;
        private const uint CentralHeaderSignature = 0x02014b50;
        private const uint EndOfCentralDirectorySignature = 0x06054b50;
        private const ushort VersionNeeded = 20;
        private const ushort Utf8Flag = 0x0800;

        private readonly Stream _stream;
        private readonly bool _leaveOpen;
        private readonly ZipArchiveMode _mode;
        private readonly List<ZipArchiveEntry> _entries = new List<ZipArchiveEntry>();
        private readonly Dictionary<string, ZipArchiveEntry> _entriesByName =
            new Dictionary<string, ZipArchiveEntry>(StringComparer.OrdinalIgnoreCase);
        private bool _disposed;

        public ZipArchive(Stream stream)
            : this(stream, ZipArchiveMode.Read, false)
        {
        }

        public ZipArchive(Stream stream, ZipArchiveMode mode)
            : this(stream, mode, false)
        {
        }

        public ZipArchive(Stream stream, ZipArchiveMode mode, bool leaveOpen)
        {
            if (stream == null)
            {
                throw new ArgumentNullException("stream");
            }
            _stream = stream;
            _leaveOpen = leaveOpen;
            _mode = mode;

            if (mode == ZipArchiveMode.Read)
            {
                ReadCentralDirectory();
            }
            else if (mode == ZipArchiveMode.Update)
            {
                throw new NotSupportedException("ZipArchiveMode.Update is not supported.");
            }
        }

        public ICollection<ZipArchiveEntry> Entries
        {
            get { return _entries; }
        }

        public ZipArchiveEntry GetEntry(string entryName)
        {
            if (entryName == null)
            {
                return null;
            }
            ZipArchiveEntry entry;
            return _entriesByName.TryGetValue(NormalizeName(entryName), out entry) ? entry : null;
        }

        public ZipArchiveEntry CreateEntry(string entryName)
        {
            return CreateEntry(entryName, CompressionLevel.Optimal);
        }

        public ZipArchiveEntry CreateEntry(string entryName, CompressionLevel compressionLevel)
        {
            if (_mode != ZipArchiveMode.Create)
            {
                throw new InvalidOperationException("The archive was not opened for creation.");
            }
            var entry = new ZipArchiveEntry(this, NormalizeName(entryName), compressionLevel);
            _entries.Add(entry);
            _entriesByName[entry.FullName] = entry;
            return entry;
        }

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }
            _disposed = true;

            if (_mode == ZipArchiveMode.Create)
            {
                WriteArchive();
            }

            if (!_leaveOpen)
            {
                _stream.Dispose();
            }
        }

        private static string NormalizeName(string name)
        {
            return (name ?? string.Empty).Replace('\\', '/').TrimStart('/');
        }

        // ------------------------------------------------------------------
        // Чтение
        // ------------------------------------------------------------------

        private void ReadCentralDirectory()
        {
            if (!_stream.CanSeek)
            {
                throw new NotSupportedException("A seekable stream is required to read a ZIP archive.");
            }

            var length = _stream.Length;
            var tailLength = (int)Math.Min(length, 65557);
            var tail = new byte[tailLength];
            _stream.Seek(length - tailLength, SeekOrigin.Begin);
            ReadExactly(tail, 0, tailLength);

            var eocdOffset = -1;
            for (var i = tailLength - 22; i >= 0; i--)
            {
                if (BitConverter.ToUInt32(tail, i) == EndOfCentralDirectorySignature)
                {
                    eocdOffset = i;
                    break;
                }
            }
            if (eocdOffset < 0)
            {
                throw new InvalidDataException("End of central directory record was not found.");
            }

            var entryCount = BitConverter.ToUInt16(tail, eocdOffset + 10);
            var centralDirectoryOffset = BitConverter.ToUInt32(tail, eocdOffset + 16);
            var centralDirectorySize = BitConverter.ToUInt32(tail, eocdOffset + 12);
            if (centralDirectorySize > int.MaxValue || centralDirectoryOffset > int.MaxValue)
            {
                throw new NotSupportedException("ZIP64 archives are not supported.");
            }

            var directory = new byte[centralDirectorySize];
            _stream.Seek(centralDirectoryOffset, SeekOrigin.Begin);
            ReadExactly(directory, 0, directory.Length);

            var position = 0;
            for (var i = 0; i < entryCount; i++)
            {
                if (position + 46 > directory.Length ||
                    BitConverter.ToUInt32(directory, position) != CentralHeaderSignature)
                {
                    break;
                }

                var flags = BitConverter.ToUInt16(directory, position + 8);
                var method = BitConverter.ToUInt16(directory, position + 10);
                var crc = BitConverter.ToUInt32(directory, position + 16);
                var compressedSize = BitConverter.ToUInt32(directory, position + 20);
                var uncompressedSize = BitConverter.ToUInt32(directory, position + 24);
                var nameLength = BitConverter.ToUInt16(directory, position + 28);
                var extraLength = BitConverter.ToUInt16(directory, position + 30);
                var commentLength = BitConverter.ToUInt16(directory, position + 32);
                var localHeaderOffset = BitConverter.ToUInt32(directory, position + 42);

                var name = DecodeName(directory, position + 46, nameLength, flags);
                var entry = new ZipArchiveEntry(
                    this, name, CompressionLevel.Optimal,
                    method, compressedSize, uncompressedSize, crc, localHeaderOffset);
                _entries.Add(entry);
                _entriesByName[name] = entry;

                position += 46 + nameLength + extraLength + commentLength;
            }
        }

        private static string DecodeName(byte[] buffer, int offset, int length, ushort flags)
        {
            if ((flags & Utf8Flag) != 0)
            {
                return System.Text.Encoding.UTF8.GetString(buffer, offset, length);
            }
            // Имена частей OOXML всегда ASCII; для прочих берём Latin-1.
            var chars = new char[length];
            for (var i = 0; i < length; i++)
            {
                chars[i] = (char)buffer[offset + i];
            }
            return new string(chars);
        }

        internal void ReadEntry(ZipArchiveEntry entry, Stream destination)
        {
            var header = new byte[30];
            _stream.Seek(entry.LocalHeaderOffset, SeekOrigin.Begin);
            ReadExactly(header, 0, 30);

            if (BitConverter.ToUInt32(header, 0) != LocalHeaderSignature)
            {
                throw new InvalidDataException("Local file header is invalid.");
            }

            var nameLength = BitConverter.ToUInt16(header, 26);
            var extraLength = BitConverter.ToUInt16(header, 28);
            var dataOffset = entry.LocalHeaderOffset + 30 + nameLength + extraLength;

            _stream.Seek(dataOffset, SeekOrigin.Begin);
            var compressed = new byte[entry.CompressedSize];
            ReadExactly(compressed, 0, compressed.Length);

            if (entry.CompressionMethod == 0)
            {
                destination.Write(compressed, 0, compressed.Length);
                return;
            }

            using (var deflate = new DeflateStream(new MemoryStream(compressed), CompressionMode.Decompress))
            {
                var buffer = new byte[81920];
                int read;
                while ((read = deflate.Read(buffer, 0, buffer.Length)) > 0)
                {
                    destination.Write(buffer, 0, read);
                }
            }
        }

        private void ReadExactly(byte[] buffer, int offset, int count)
        {
            var total = 0;
            while (total < count)
            {
                var read = _stream.Read(buffer, offset + total, count - total);
                if (read <= 0)
                {
                    throw new EndOfStreamException("Unexpected end of ZIP data.");
                }
                total += read;
            }
        }

        // ------------------------------------------------------------------
        // Запись
        // ------------------------------------------------------------------

        private void WriteArchive()
        {
            var centralRecords = new List<byte[]>(_entries.Count);
            var offset = 0L;

            foreach (var entry in _entries)
            {
                var raw = entry.GetBufferBytes();
                var crc = Crc32.Compute(raw, 0, raw.Length);

                byte method;
                byte[] payload;
                if (entry.CompressionLevel == CompressionLevel.NoCompression || raw.Length == 0)
                {
                    method = 0;
                    payload = raw;
                }
                else
                {
                    method = 8;
                    payload = Deflate(raw);
                }

                var nameBytes = System.Text.Encoding.UTF8.GetBytes(entry.FullName);
                var local = new byte[30 + nameBytes.Length];
                WriteUInt32(local, 0, LocalHeaderSignature);
                WriteUInt16(local, 4, VersionNeeded);
                WriteUInt16(local, 6, Utf8Flag);
                WriteUInt16(local, 8, method);
                WriteUInt16(local, 10, 0);
                WriteUInt16(local, 12, 0);
                WriteUInt32(local, 14, crc);
                WriteUInt32(local, 18, (uint)payload.Length);
                WriteUInt32(local, 22, (uint)raw.Length);
                WriteUInt16(local, 26, (ushort)nameBytes.Length);
                WriteUInt16(local, 28, 0);
                Buffer.BlockCopy(nameBytes, 0, local, 30, nameBytes.Length);

                _stream.Write(local, 0, local.Length);
                _stream.Write(payload, 0, payload.Length);

                var central = new byte[46 + nameBytes.Length];
                WriteUInt32(central, 0, CentralHeaderSignature);
                WriteUInt16(central, 4, VersionNeeded);
                WriteUInt16(central, 6, VersionNeeded);
                WriteUInt16(central, 8, Utf8Flag);
                WriteUInt16(central, 10, method);
                WriteUInt16(central, 12, 0);
                WriteUInt16(central, 14, 0);
                WriteUInt32(central, 16, crc);
                WriteUInt32(central, 20, (uint)payload.Length);
                WriteUInt32(central, 24, (uint)raw.Length);
                WriteUInt16(central, 28, (ushort)nameBytes.Length);
                WriteUInt16(central, 30, 0);
                WriteUInt16(central, 32, 0);
                WriteUInt16(central, 34, 0);
                WriteUInt16(central, 36, 0);
                WriteUInt32(central, 38, 0);
                WriteUInt32(central, 42, (uint)offset);
                Buffer.BlockCopy(nameBytes, 0, central, 46, nameBytes.Length);
                centralRecords.Add(central);

                offset += local.Length + payload.Length;
            }

            var centralDirectoryOffset = offset;
            foreach (var record in centralRecords)
            {
                _stream.Write(record, 0, record.Length);
                offset += record.Length;
            }
            var centralDirectorySize = offset - centralDirectoryOffset;

            var end = new byte[22];
            WriteUInt32(end, 0, EndOfCentralDirectorySignature);
            WriteUInt16(end, 4, 0);
            WriteUInt16(end, 6, 0);
            WriteUInt16(end, 8, (ushort)centralRecords.Count);
            WriteUInt16(end, 10, (ushort)centralRecords.Count);
            WriteUInt32(end, 12, (uint)centralDirectorySize);
            WriteUInt32(end, 16, (uint)centralDirectoryOffset);
            WriteUInt16(end, 20, 0);
            _stream.Write(end, 0, end.Length);
            _stream.Flush();
        }

        private static byte[] Deflate(byte[] raw)
        {
            using (var output = new MemoryStream())
            {
                using (var deflate = new DeflateStream(output, CompressionMode.Compress, true))
                {
                    deflate.Write(raw, 0, raw.Length);
                }
                return output.ToArray();
            }
        }

        private static void WriteUInt16(byte[] buffer, int offset, ushort value)
        {
            buffer[offset] = (byte)value;
            buffer[offset + 1] = (byte)(value >> 8);
        }

        private static void WriteUInt32(byte[] buffer, int offset, uint value)
        {
            buffer[offset] = (byte)value;
            buffer[offset + 1] = (byte)(value >> 8);
            buffer[offset + 2] = (byte)(value >> 16);
            buffer[offset + 3] = (byte)(value >> 24);
        }
    }

    /// <summary>Одна запись архива.</summary>
    public sealed class ZipArchiveEntry
    {
        private readonly ZipArchive _archive;
        private readonly CompressionLevel _compressionLevel;
        private readonly bool _isCreated;
        private MemoryStream _buffer;
        private byte[] _readBytes;

        internal ZipArchiveEntry(ZipArchive archive, string fullName, CompressionLevel compressionLevel)
        {
            _archive = archive;
            FullName = fullName;
            _compressionLevel = compressionLevel;
            _isCreated = true;
            CompressionMethod = 8;
        }

        internal ZipArchiveEntry(
            ZipArchive archive,
            string fullName,
            CompressionLevel compressionLevel,
            ushort compressionMethod,
            uint compressedSize,
            uint uncompressedSize,
            uint crc,
            uint localHeaderOffset)
        {
            _archive = archive;
            FullName = fullName;
            _compressionLevel = compressionLevel;
            CompressionMethod = compressionMethod;
            CompressedSize = compressedSize;
            Length = uncompressedSize;
            Crc32Value = crc;
            LocalHeaderOffset = localHeaderOffset;
        }

        public string FullName { get; private set; }

        public string Name
        {
            get
            {
                var slash = FullName.LastIndexOf('/');
                return slash < 0 ? FullName : FullName.Substring(slash + 1);
            }
        }

        /// <summary>Длина несжатых данных.</summary>
        public long Length { get; private set; }

        /// <summary>Длина сжатых данных.</summary>
        public long CompressedLength
        {
            get { return CompressedSize; }
        }

        internal ushort CompressionMethod { get; private set; }
        internal uint CompressedSize { get; private set; }
        internal uint Crc32Value { get; private set; }
        internal uint LocalHeaderOffset { get; private set; }
        internal CompressionLevel CompressionLevel { get { return _compressionLevel; } }

        /// <summary>
        /// Открывает поток записи (Create) или чтения (Read).
        /// </summary>
        public Stream Open()
        {
            if (_archive == null)
            {
                throw new InvalidOperationException();
            }

            // Режим создания: пишем в буфер, архив сериализуется в Dispose.
            if (_isCreated)
            {
                if (_buffer == null)
                {
                    _buffer = new MemoryStream();
                }
                return _buffer;
            }

            // Каждый вызов Open() отдаёт новый поток: вызывающий код закрывает
            // его через using, повторный вызов должен работать.
            if (_readBytes == null)
            {
                var data = new MemoryStream();
                _archive.ReadEntry(this, data);
                _readBytes = data.ToArray();
            }
            return new MemoryStream(_readBytes, false);
        }

        internal byte[] GetBufferBytes()
        {
            return _buffer == null ? new byte[0] : _buffer.ToArray();
        }

        public override string ToString()
        {
            return FullName;
        }
    }

    internal static class Crc32
    {
        private static readonly uint[] Table = CreateTable();

        private static uint[] CreateTable()
        {
            var table = new uint[256];
            for (uint i = 0; i < 256; i++)
            {
                var crc = i;
                for (var j = 0; j < 8; j++)
                {
                    crc = (crc & 1) != 0 ? (crc >> 1) ^ 0xEDB88320u : crc >> 1;
                }
                table[i] = crc;
            }
            return table;
        }

        public static uint Compute(byte[] data, int offset, int count)
        {
            var crc = 0xFFFFFFFFu;
            for (var i = 0; i < count; i++)
            {
                crc = (crc >> 8) ^ Table[(crc ^ data[offset + i]) & 0xFF];
            }
            return crc ^ 0xFFFFFFFFu;
        }
    }
}
