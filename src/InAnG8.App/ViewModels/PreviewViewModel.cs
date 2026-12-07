using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using Avalonia.Media.Imaging;
using InAnG8.Preview;

namespace InAnG8.App.ViewModels;

/// <summary>Khung xem trước PDF (1 hoặc nhiều PDF, lật trang). Ảnh trang vẽ bằng PDFium trên luồng nền.</summary>
public sealed class PreviewViewModel : VmBase
{
    string _title = "Xem trước";
    string? _banner;
    string? _message = "Chọn một file (hoặc một mục) rồi bấm Xem trước.";
    bool _loading;
    Bitmap? _page;
    int _pageIndex, _pageCount, _pdfIndex;
    int _gen;

    /// <summary>Tiêu đề khung (tên file / mục).</summary>
    public string Title { get => _title; private set => Set(ref _title, value); }
    /// <summary>Dải báo màu vàng phía trên trang (vd "Đã đổi lựa chọn – bấm Xem trước lại"); null = ẩn.</summary>
    public string? Banner { get => _banner; set { if (Set(ref _banner, value)) Raise(nameof(HasBanner)); } }
    public bool HasBanner => !string.IsNullOrEmpty(_banner);
    /// <summary>Chữ giữa khung khi chưa có trang (hướng dẫn / đang tạo / lỗi); null = đang có trang.</summary>
    public string? Message { get => _message; private set { if (Set(ref _message, value)) Raise(nameof(HasMessage)); } }
    public bool HasMessage => !string.IsNullOrEmpty(_message);
    public bool Loading { get => _loading; private set => Set(ref _loading, value); }
    /// <summary>Ảnh trang hiện tại.</summary>
    public Bitmap? Page { get => _page; private set { var old = _page; if (Set(ref _page, value)) old?.Dispose(); } }
    /// <summary>Trang hiện tại (0-based) / số trang của PDF đang xem.</summary>
    public int PageIndex { get => _pageIndex; private set { if (Set(ref _pageIndex, value)) RaiseNav(); } }
    public int PageCount { get => _pageCount; private set { if (Set(ref _pageCount, value)) RaiseNav(); } }
    /// <summary>"Trang 2 / 15".</summary>
    public string PageText => _pageCount == 0 ? "" : $"Trang {_pageIndex + 1} / {_pageCount}";

    string _paperText = "";
    /// <summary>Khổ giấy của trang đang xem, vd "A4 ngang · 297 × 210 mm" (đo từ ảnh trang, render 110 dpi).</summary>
    public string PaperText { get => _paperText; private set => Set(ref _paperText, value); }
    /// <summary>Tên khổ theo kích thước mm (sai số 3 mm).</summary>
    public static string PaperName(double wMm, double hMm)
    {
        double a = Math.Min(wMm, hMm), b = Math.Max(wMm, hMm);
        var kho = new (string Ten, double A, double B)[] { ("A4", 210, 297), ("A3", 297, 420), ("A5", 148, 210), ("Letter", 216, 279), ("Legal", 216, 356) };
        var k = kho.FirstOrDefault(x => Math.Abs(x.A - a) <= 3 && Math.Abs(x.B - b) <= 3);
        var ten = k.Ten ?? "Khổ lạ";
        return $"{ten} {(wMm > hMm ? "ngang" : "dọc")} · {wMm:0} × {hMm:0} mm";
    }
    public bool CanPrev => _pageIndex > 0;
    public bool CanNext => _pageIndex + 1 < _pageCount;

    /// <summary>Các PDF của lần xem trước (vd file nhiều HM tách → mỗi HM 1 PDF). Chọn bằng <see cref="PdfIndex"/>.</summary>
    public ObservableCollection<string> PdfNames { get; } = new();
    public bool HasManyPdfs => PdfNames.Count > 1;
    public int PdfIndex { get => _pdfIndex; set { if (value >= 0 && value < _pdfs.Count && Set(ref _pdfIndex, value)) _ = ShowAsync(value, 0); } }

    List<string> _pdfs = new();

    public void ShowLoading(string title, string text)
    {
        _gen++;
        Title = title; Banner = null; Page = null; PageCount = 0; PageIndex = 0;
        _pdfs = new(); PdfNames.Clear(); Raise(nameof(HasManyPdfs));
        Loading = true; Message = text;
    }

    public void ShowMessage(string title, string text)
    {
        ShowLoading(title, text);
        Loading = false;
    }

    /// <summary>Mở danh sách PDF, hiện trang 1 của PDF đầu.</summary>
    public async Task OpenAsync(IReadOnlyList<string> pdfs, string title)
    {
        _gen++;
        Title = title; Banner = null;
        _pdfs = pdfs.Where(File.Exists).ToList();
        PdfNames.Clear(); foreach (var p in _pdfs) PdfNames.Add(Path.GetFileName(p));
        Raise(nameof(HasManyPdfs));
        if (_pdfs.Count == 0) { Loading = false; Page = null; PageCount = 0; Message = "Không có PDF nào được tạo (xem nhật ký)."; return; }
        _pdfIndex = 0; Raise(nameof(PdfIndex));
        await ShowAsync(0, 0);
    }

    public void NextPage() { if (CanNext) _ = ShowAsync(_pdfIndex, _pageIndex + 1); }
    public void PrevPage() { if (CanPrev) _ = ShowAsync(_pdfIndex, _pageIndex - 1); }

    async Task ShowAsync(int pdf, int page)
    {
        int gen = ++_gen;
        var path = _pdfs[pdf];
        Loading = true;
        try
        {
            var (n, png) = await Task.Run(() => { int c = PdfRender.PageCount(path); return (c, PdfRender.PagePng(path, Math.Clamp(page, 0, Math.Max(0, c - 1)))); });
            if (gen != _gen) return;
            PageCount = n; PageIndex = Math.Clamp(page, 0, Math.Max(0, n - 1));
            using var ms = new MemoryStream(png);
            Page = new Bitmap(ms);
            PaperText = PaperName(Page.PixelSize.Width / 110.0 * 25.4, Page.PixelSize.Height / 110.0 * 25.4);
            Message = null;
        }
        catch (Exception e)
        {
            if (gen != _gen) return;
            Page = null; Message = "Không mở được PDF: " + e.Message;
        }
        finally { if (gen == _gen) Loading = false; }
    }

    void RaiseNav() { Raise(nameof(PageText)); Raise(nameof(CanPrev)); Raise(nameof(CanNext)); }
}
