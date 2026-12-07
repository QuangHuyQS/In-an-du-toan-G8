namespace InAnG8.Preview;

/// <summary>Đọc / vẽ trang PDF (PDFium qua PDFtoImage) cho khung xem trước – không phụ thuộc UI.</summary>
public static class PdfRender
{
    public static int PageCount(string pdf) => PDFtoImage.Conversion.GetPageCount(File.ReadAllBytes(pdf));

    /// <summary>Ảnh PNG của trang <paramref name="page"/> (0-based).</summary>
    public static byte[] PagePng(string pdf, int page, int dpi = 110)
    {
        using var ms = new MemoryStream();
        PDFtoImage.Conversion.SavePng(ms, File.ReadAllBytes(pdf), page, null,
            new PDFtoImage.RenderOptions { Dpi = dpi, WithAnnotations = true });
        return ms.ToArray();
    }
}
