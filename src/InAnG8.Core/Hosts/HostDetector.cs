using System.Runtime.InteropServices;

namespace InAnG8.Core.Hosts;

public enum HostKind { Excel, LibreOffice }

/// <summary>Một máy in nền tìm thấy trên máy (FR-015).</summary>
public sealed record HostInfo(HostKind Kind, bool Available, string? Path, string Note);

/// <summary>Dò Excel / LibreOffice có trên máy. Không khởi động tiến trình nào.</summary>
public static class HostDetector
{
    public static IReadOnlyList<HostInfo> Detect() => new[] { DetectExcel(), DetectLibre() };

    public static HostInfo DetectExcel()
    {
        if (!OperatingSystem.IsWindows())
            return new HostInfo(HostKind.Excel, false, null, "Excel chỉ dùng được trên Windows");
        var t = Type.GetTypeFromProgID("Excel.Application");
        return t is null
            ? new HostInfo(HostKind.Excel, false, null, "Không thấy Microsoft Excel")
            : new HostInfo(HostKind.Excel, true, null, "Microsoft Excel");
    }

    public static HostInfo DetectLibre()
    {
        foreach (var p in LibreCandidates())
            if (File.Exists(p)) return new HostInfo(HostKind.LibreOffice, true, p, "LibreOffice");
        return new HostInfo(HostKind.LibreOffice, false, null, "Không thấy LibreOffice");
    }

    static IEnumerable<string> LibreCandidates()
    {
        if (OperatingSystem.IsWindows())
        {
            foreach (var env in new[] { "ProgramFiles", "ProgramFiles(x86)", "ProgramW6432" })
            {
                var root = Environment.GetEnvironmentVariable(env);
                if (!string.IsNullOrEmpty(root)) yield return System.IO.Path.Combine(root, "LibreOffice", "program", "soffice.exe");
            }
        }
        else if (OperatingSystem.IsMacOS())
        {
            yield return "/Applications/LibreOffice.app/Contents/MacOS/soffice";
        }
        else
        {
            foreach (var p in new[] { "/usr/bin/soffice", "/usr/lib/libreoffice/program/soffice", "/opt/libreoffice/program/soffice", "/snap/bin/libreoffice" })
                yield return p;
        }
    }
}
