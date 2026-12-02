using System.Text;

namespace XlsxGrid.IO;

/// <summary>Minimal read-only parser for OLE2 / Compound File Binary containers (used by .xls).</summary>
internal sealed class CompoundFile
{
    private const uint MaxRegularSector = 0xFFFFFFFA;
    private const uint FreeSector = 0xFFFFFFFF;

    private sealed record DirEntry(string Name, byte Type, uint Start, long Size);

    private readonly byte[] _d;
    private readonly int _sectorSize;
    private readonly int _miniSectorSize;
    private readonly int _miniCutoff;
    private readonly uint[] _fat;
    private readonly uint[] _miniFat;
    private readonly byte[] _miniStream;
    private readonly List<DirEntry> _entries = new();

    public static CompoundFile Open(byte[] data) => new(data);

    private CompoundFile(byte[] d)
    {
        _d = d;
        if (d.Length < 512 || BitConverter.ToUInt64(d, 0) != 0xE11AB1A1E011CFD0)
            throw new InvalidDataException("Not an OLE2 compound file.");

        int sectorShift = BitConverter.ToUInt16(d, 0x1E);
        int miniShift = BitConverter.ToUInt16(d, 0x20);
        if (sectorShift is < 7 or > 16 || miniShift is < 1 or > 12)
            throw new InvalidDataException("Corrupt compound file header.");

        _sectorSize = 1 << sectorShift;
        _miniSectorSize = 1 << miniShift;

        int numFat = (int)U32(0x2C);
        uint dirStart = U32(0x30);
        _miniCutoff = (int)U32(0x38);
        uint miniFatStart = U32(0x3C);
        int numMiniFat = (int)U32(0x40);
        uint difatStart = U32(0x44);
        int numDifat = (int)U32(0x48);

        // Collect the sector numbers that make up the FAT.
        var fatSectors = new List<uint>();
        for (int i = 0; i < 109 && fatSectors.Count < numFat; i++)
        {
            uint s = U32(0x4C + i * 4);
            if (s == FreeSector) break;
            fatSectors.Add(s);
        }

        uint difat = difatStart;
        for (int i = 0; i < numDifat && difat < MaxRegularSector && fatSectors.Count < numFat; i++)
        {
            int off = SectorOffset(difat);
            int perSector = _sectorSize / 4 - 1;
            if (off < 0 || off + _sectorSize > d.Length) throw new InvalidDataException("Corrupt DIFAT chain.");
            for (int j = 0; j < perSector && fatSectors.Count < numFat; j++)
            {
                uint s = U32(off + j * 4);
                if (s != FreeSector) fatSectors.Add(s);
            }
            difat = U32(off + perSector * 4);
        }

        int perFat = _sectorSize / 4;
        _fat = new uint[fatSectors.Count * perFat];
        for (int k = 0; k < fatSectors.Count; k++)
        {
            int off = SectorOffset(fatSectors[k]);
            if (off < 0 || off + _sectorSize > d.Length) throw new InvalidDataException("Corrupt FAT.");
            for (int j = 0; j < perFat; j++) _fat[k * perFat + j] = U32(off + j * 4);
        }

        // Directory
        var dir = ReadChain(dirStart);
        for (int o = 0; o + 128 <= dir.Length; o += 128)
        {
            byte type = dir[o + 66];
            if (type == 0) continue;
            int nameLen = BitConverter.ToUInt16(dir, o + 64);
            string name = Encoding.Unicode.GetString(dir, o, Math.Clamp(nameLen - 2, 0, 62));
            uint start = BitConverter.ToUInt32(dir, o + 116);
            long size = BitConverter.ToUInt32(dir, o + 120);
            _entries.Add(new DirEntry(name, type, start, size));
        }

        var root = _entries.FirstOrDefault(e => e.Type == 5);
        _miniStream = root != null && root.Start < MaxRegularSector ? ReadChain(root.Start) : Array.Empty<byte>();

        if (numMiniFat > 0 && miniFatStart < MaxRegularSector)
        {
            var mf = ReadChain(miniFatStart);
            _miniFat = new uint[mf.Length / 4];
            for (int i = 0; i < _miniFat.Length; i++) _miniFat[i] = BitConverter.ToUInt32(mf, i * 4);
        }
        else _miniFat = Array.Empty<uint>();
    }

    public bool HasStream(string name) => Find(name) != null;

    /// <summary>Reads a top-level stream by name, or null if it doesn't exist.</summary>
    public byte[]? ReadStream(string name)
    {
        var entry = Find(name);
        if (entry == null) return null;
        return entry.Size < _miniCutoff
            ? ReadMiniChain(entry.Start, entry.Size)
            : ReadChain(entry.Start, entry.Size);
    }

    private DirEntry? Find(string name) =>
        _entries.FirstOrDefault(e => e.Type == 2 && string.Equals(e.Name, name, StringComparison.OrdinalIgnoreCase));

    private uint U32(int offset) => BitConverter.ToUInt32(_d, offset);

    private int SectorOffset(uint sector)
    {
        long off = (sector + 1L) * _sectorSize;
        return off > int.MaxValue ? -1 : (int)off;
    }

    private byte[] ReadChain(uint start, long size = -1)
    {
        var ms = new MemoryStream();
        uint s = start;
        int guard = 0;
        while (s < MaxRegularSector)
        {
            if (++guard > _fat.Length + 1) throw new InvalidDataException("Corrupt FAT chain (loop).");
            int off = SectorOffset(s);
            if (off < 0 || off >= _d.Length) throw new InvalidDataException("Sector outside file.");
            ms.Write(_d, off, Math.Min(_sectorSize, _d.Length - off)); // tolerate a truncated last sector
            if (s >= _fat.Length) break;
            s = _fat[s];
        }
        var arr = ms.ToArray();
        if (size >= 0 && size < arr.Length) Array.Resize(ref arr, (int)size);
        return arr;
    }

    private byte[] ReadMiniChain(uint start, long size)
    {
        var ms = new MemoryStream();
        uint s = start;
        int guard = 0;
        while (s < MaxRegularSector)
        {
            if (++guard > _miniFat.Length + 1) throw new InvalidDataException("Corrupt mini FAT chain (loop).");
            long off = s * (long)_miniSectorSize;
            if (off >= _miniStream.Length) throw new InvalidDataException("Mini sector outside mini stream.");
            ms.Write(_miniStream, (int)off, (int)Math.Min(_miniSectorSize, _miniStream.Length - off));
            if (s >= _miniFat.Length) break;
            s = _miniFat[s];
        }
        var arr = ms.ToArray();
        if (size < arr.Length) Array.Resize(ref arr, (int)size);
        return arr;
    }
}
