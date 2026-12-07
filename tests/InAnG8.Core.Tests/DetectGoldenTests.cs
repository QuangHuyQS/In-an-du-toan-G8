using InAnG8.Core.Detect;

namespace InAnG8.Core.Tests;

/// <summary>
/// T010: so <see cref="DuToanDetector.Detect(string)"/> với đáp án do chính macro 7.1 sinh ra
/// (<c>tmp/golden_out/&lt;bộ&gt;/&lt;tên file&gt;/detect.txt</c> = chuỗi APP_Detect).
/// Không có thư mục tmp (máy khác / CI) → không sinh ca nào (bỏ qua, không fail).
/// </summary>
public class DetectGoldenTests
{
    static string RepoDir => Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", ".."));
    static string GoldenOut => Path.Combine(RepoDir, "tmp", "golden_out");
    static string GoldenIn => Path.Combine(RepoDir, "tmp", "golden_in");

    public static IEnumerable<object[]> Cases()
    {
        if (!Directory.Exists(GoldenOut)) yield break;
        foreach (var f in Directory.GetFiles(GoldenOut, "detect.txt", SearchOption.AllDirectories).OrderBy(x => x, StringComparer.Ordinal))
        {
            var dir = Path.GetDirectoryName(f)!;
            var bo = Path.GetFileName(Path.GetDirectoryName(dir)!);
            yield return new object[] { bo + "/" + Path.GetFileName(dir) };
        }
    }

    static string? SourceFile(string bo, string ten)
    {
        foreach (var ext in new[] { ".xls", ".xlsx" })
        {
            var p = Path.Combine(GoldenIn, bo, ten + ext);
            if (File.Exists(p)) return p;
        }
        return null;
    }

    [Theory]
    [MemberData(nameof(Cases))]
    public void KhopGolden71(string ca)
    {
        var bo = ca[..ca.IndexOf('/')];
        var ten = ca[(ca.IndexOf('/') + 1)..];
        var expect = File.ReadAllText(Path.Combine(GoldenOut, bo, ten, "detect.txt")).TrimEnd('\r', '\n').Split('\t');
        Assert.Equal(8, expect.Length);

        var src = SourceFile(bo, ten);
        Assert.True(src != null, $"Thiếu file nguồn cho {ca}");

        var r = DuToanDetector.Detect(src!);
        Assert.Null(r.Error);
        Assert.Equal(expect[0], r.Kind.ToString());
        Assert.Equal(expect[1], r.NHm.ToString());
        var expHm = expect[2].Length == 0 ? Array.Empty<string>() : expect[2].Split('|');
        Assert.Equal(expHm, r.HangMuc.ToArray());
        Assert.Equal(expect[3], string.Concat(r.Ex1.Select(b => b ? '1' : '0')));
        Assert.Equal(expect[4], string.Concat(r.Ex2.Select(b => b ? '1' : '0')));
        Assert.Equal(expect[6], r.DuAn);
        Assert.Equal(expect[7], r.CongTrinh);
        Assert.Equal(string.Join('\t', expect), r.ToApp71String());
    }

    [Fact]
    public void ChuanHoaTiengViet()
    {
        Assert.Equal("hang muc xay dung", VnText.NormLower("  HẠNG MỤC:  Xây dựng "));
        Assert.Equal("HANG MUC: XAY DUNG", VnText.NormUp("  Hạng mục:  xây dựng "));
        Assert.Equal("TB", DtWorkbook.KindFromName("CẤP ĐIỆN MỚI - TRẠM BIẾN ÁP - LẮP ĐẶT THEO TT36"));
        Assert.Equal("XD", DtWorkbook.KindFromName("Hoàn trả - xây dựng"));
        Assert.Equal("ABC", DtWorkbook.ExtractAfterColon("Tên hạng mục: Hạng mục: ABC"));
    }
}
