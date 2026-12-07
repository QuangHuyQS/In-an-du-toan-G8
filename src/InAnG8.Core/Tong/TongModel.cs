namespace InAnG8.Core.Tong;

/// <summary>Loại mục in (VBA <c>TJ_THKP</c> / <c>TJ_TB</c> / <c>TJ_RAW</c>).</summary>
public enum TongKind
{
    /// <summary>File dự toán: THKP → Giá TH → ĐGCT → Giá tháng (theo cấu hình sheet).</summary>
    Thkp = 0,
    /// <summary>File dự toán, liên kết vào 'TH chi phí TB': chỉ in sheet đó.</summary>
    Tb = 1,
    /// <summary>Sheet không chuẩn (báo giá, bảng tổng hợp…): in nguyên sheet.</summary>
    Raw = 2,
}

/// <summary>
/// Một mục in (VBA <c>Type TongJob</c>). Một dòng file tổng có thể ra nhiều mục (Tag "NN.kk").
/// Lớp có thể sửa (như mảng <c>mTJ</c> của 7.1): bước lập kế hoạch / xuất ghi thêm Hm, DupOf, Done, Note.
/// </summary>
public sealed class TongJob
{
    /// <summary>Thứ tự dòng lá trong file tổng (1..n).</summary>
    public int Seq { get; set; }
    /// <summary>Dòng trên sheet file tổng.</summary>
    public int SumRow { get; set; }
    /// <summary>Nhãn phân cấp, vd "A-I-A-1.1".</summary>
    public string Label { get; set; } = "";
    /// <summary>Tên mục (cột B của dòng đi theo cuối cùng).</summary>
    public string Nm { get; set; } = "";
    /// <summary>File dự toán chi tiết ("" = không có / không xuất).</summary>
    public string DetPath { get; set; } = "";
    /// <summary>Dòng trên sheet THKP (0 = chưa biết / cả file).</summary>
    public int ThkpRow { get; set; }
    /// <summary>Hạng mục (1..n) khi file nhiều HM; 0 = file 1 HM / chưa gán.</summary>
    public int Hm { get; set; }
    /// <summary>Đường dẫn PDF đầy đủ.</summary>
    public string OutPdf { get; set; } = "";
    /// <summary>Chỉ số (0-based trong <see cref="TongScanResult.Jobs"/>) của mục đã xuất chung PDF; -1 = không.</summary>
    public int DupOf { get; set; } = -1;
    public bool Done { get; set; }
    /// <summary>Lý do bỏ qua / cảnh báo.</summary>
    public string Note { get; set; } = "";
    /// <summary>"NN" hoặc "NN.kk".</summary>
    public string Tag { get; set; } = "";
    public TongKind Kind { get; set; }
    /// <summary>Sheet đích (TB, RAW; với THKP là sheet được trỏ tới).</summary>
    public string SheetNm { get; set; } = "";
    /// <summary>Tên hạng mục đọc ở dòng được trỏ tới ('TH chi phí XD') khi không có dòng THKP.</summary>
    public string HmName { get; set; } = "";
    /// <summary>Người dùng bỏ tick (Sel = "0") → không xuất.</summary>
    public bool Skip { get; set; }
    /// <summary>Sheet in riêng cho mục này "1,2,3" (mã HM: 1 THKP,2 GTH,3 DGCT,4 CT,5 GT,6 TB); "" = theo cấu hình chung.</summary>
    public string Sel { get; set; } = "";

    public TongJob Clone() => (TongJob)MemberwiseClone();
}

/// <summary>
/// Một dòng của <c>API_TongItems</c> (mảng n×13) – danh sách mục file tổng cho bảng chọn sheet theo mục.
/// Thông tin nguồn (cột 5..11) lấy từ mục in ĐẦU TIÊN của dòng.
/// </summary>
public sealed record TongItem(
    int Seq,                // 1  TT
    string Nhan,            // 2  nhãn
    string Ten,             // 3  tên
    string GiaTri,          // 4  giá trị (Format "#,##0")
    bool HasJob,            //    false → cột 5..11 rỗng
    string FileNguon,       // 5  tên file nguồn
    string ViTri,           // 6  "THKP dong 19" / "ca file" / "sheet …" / "in nguyen sheet …" / ghi chú
    bool ChonSheetDuoc,     // 7  1 = mục có thể chọn sheet
    string DuongDan,        // 8  đường dẫn đầy đủ
    int DongThkp,           // 9
    TongKind Loai,          // 10 0 THKP / 1 TB / 2 nguyên sheet
    string TenHmTrungGian,  // 11
    int DongBangTong,       // 12 dòng trên sheet file tổng
    string DongCha)         // 13 "dòng␟STT␟nội dung␟giá trị" nối bằng ␞ (Chr 31 / Chr 30)
{
    /// <summary>13 cột dạng chuỗi đúng như mảng VBA (để so golden / trả cho phần mềm ngoài).</summary>
    public string[] ToApi13()
    {
        var v = new string[13];
        v[0] = Seq.ToString(); v[1] = Nhan; v[2] = Ten; v[3] = GiaTri;
        if (HasJob)
        {
            v[4] = FileNguon; v[5] = ViTri; v[6] = ChonSheetDuoc ? "1" : "0"; v[7] = DuongDan;
            v[8] = DongThkp.ToString(); v[9] = ((int)Loai).ToString(); v[10] = TenHmTrungGian;
        }
        else
        {
            for (int k = 4; k <= 10; k++) v[k] = "";
        }
        v[11] = DongBangTong.ToString(); v[12] = DongCha;
        return v;
    }
}

/// <summary>Tùy chọn quét (tương ứng các biến toàn cục gTong… của 7.1).</summary>
public sealed class TongOptions
{
    /// <summary>Sheet file tổng cần dò link; "" = tự chọn sheet nhiều link nhất (<c>gTongSheetName</c>).</summary>
    public string SheetName { get; set; } = "";
    /// <summary>Thư mục lưu PDF; "" = &lt;thư mục file tổng&gt;\PDF. Quét KHÔNG tạo thư mục.</summary>
    public string OutFolder { get; set; } = "";
    /// <summary>Chạy từ mục số (1 = từ đầu).</summary>
    public int FromLeaf { get; set; } = 1;
    /// <summary>Chạy đến mục số (0 = đến hết).</summary>
    public int ToLeaf { get; set; }
    /// <summary>Chỉ xuất mục có đường dẫn file chi tiết chứa chuỗi này (<c>gTongFilter</c>; "" = tất cả).</summary>
    public string Filter { get; set; } = "";
    /// <summary>Chọn sheet riêng theo mục "7=1,2;8=1" (<c>gTongRowSel</c>).</summary>
    public string RowSel { get; set; } = "";
    /// <summary>
    /// Được phép mở file này không (vd cấm ổ mạng). null = mọi file. File không được mở coi như
    /// "Khong mo duoc file" (như 7.1 khi Workbooks.Open lỗi).
    /// </summary>
    public Func<string, bool>? CanOpen { get; set; }
    public TongLocale Locale { get; set; } = TongLocale.Default;
}

/// <summary>Kết quả quét file tổng (phần 1–2 của <c>TongRun</c>): danh sách mục in + danh sách mục.</summary>
public sealed class TongScanResult
{
    public string SumPath { get; init; } = "";
    /// <summary>Thư mục file tổng, có "\" cuối.</summary>
    public string SumFolder { get; init; } = "";
    /// <summary>Thư mục PDF, có "\" cuối.</summary>
    public string OutFolder { get; init; } = "";
    public string SheetName { get; init; } = "";
    /// <summary>Cột liên kết (4..12) – cột có nhiều công thức trỏ ra file khác nhất.</summary>
    public int LinkCol { get; init; }
    /// <summary>Số dòng lá (dòng có liên kết) của file tổng.</summary>
    public int NTop { get; init; }
    public List<TongJob> Jobs { get; init; } = new();
    public List<TongItem> Items { get; init; } = new();
    /// <summary>Các file chi tiết khác nhau theo thứ tự gặp (so sánh không phân biệt hoa thường).</summary>
    public List<string> Files { get; init; } = new();
    /// <summary>Lỗi chặn (thay cho báo cáo của 7.1), null = quét được.</summary>
    public string? Error { get; init; }
    /// <summary>Dòng tiêu đề mục của file tổng: SumRow → (tên cột B, chữ giá trị cột liên kết) – cho báo cáo.</summary>
    public Dictionary<int, (string Name, string ValueText)> RowText { get; init; } = new();
    /// <summary>Số sổ đã mở bằng NPOI trong lúc quét (file tổng + file trung gian).</summary>
    public int OpenedBooks { get; init; }
    public TongOptions Options { get; init; } = new();

    /// <summary>Bản chép với thư mục PDF khác (đặt lại <see cref="TongJob.OutPdf"/>).</summary>
    public TongScanResult WithOutFolder(string outFolder)
    {
        var of = TongScanner.NormOutFolder(outFolder, SumPath);
        var jobs = Jobs.Select(j => j.Clone()).ToList();
        foreach (var j in jobs) j.OutPdf = TongScanner.PdfPath(j, of, SumFolder);
        return new TongScanResult
        {
            SumPath = SumPath, SumFolder = SumFolder, OutFolder = of, SheetName = SheetName, LinkCol = LinkCol,
            NTop = NTop, Jobs = jobs, Items = Items, Files = Files, Error = Error, RowText = RowText,
            OpenedBooks = OpenedBooks, Options = Options,
        };
    }
}
