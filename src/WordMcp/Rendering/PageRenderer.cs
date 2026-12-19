using Windows.Data.Pdf;
using Windows.Storage;
using Windows.Storage.Streams;

namespace WordMcp.Rendering;

/// <summary>
/// 把文档的若干页渲染成 PNG：Word 先把这些页导出成临时 PDF（Word 自己的排版，和打印一致），再用 Windows 自带的 PDF 渲染器转图片。
/// 实测导出 2 页约 0.6 秒，渲染约 0.4 秒。
/// </summary>
internal static class PageRenderer
{
    public sealed record Page(int Number, byte[] Png, int Width, int Height);

    /// <summary>在 STA 线程上导出 PDF（COM），返回临时文件路径。</summary>
    public static string Export(Word.Document document, int from, int to)
    {
        var file = Path.Combine(Path.GetTempPath(), $"wordmcp-{Guid.NewGuid():N}.pdf");
        document.ExportAsFixedFormat(file, Word.WdExportFormat.wdExportFormatPDF, OpenAfterExport: false,
            OptimizeFor: Word.WdExportOptimizeFor.wdExportOptimizeForOnScreen, Range: Word.WdExportRange.wdExportFromTo, From: from, To: to,
            Item: Word.WdExportItem.wdExportDocumentContent, IncludeDocProps: false, KeepIRM: true,
            CreateBookmarks: Word.WdExportCreateBookmarks.wdExportCreateNoBookmarks, DocStructureTags: false, BitmapMissingFonts: true, UseISO19005_1: false);
        return file;
    }

    /// <summary>渲染 PDF 的每一页；scale 为每磅的像素数。可在任意线程调用，完成后删除 PDF。</summary>
    public static async Task<List<Page>> Render(string pdf, int firstPage, double scale)
    {
        try
        {
            var file = await StorageFile.GetFileFromPathAsync(pdf);
            var document = await PdfDocument.LoadFromFileAsync(file);
            var pages = new List<Page>();
            for (uint i = 0; i < document.PageCount; i++)
            {
                using var page = document.GetPage(i);
                var width = (uint)Math.Max(1, Math.Round(page.Size.Width * scale));
                var height = (uint)Math.Max(1, Math.Round(page.Size.Height * scale));
                using var stream = new InMemoryRandomAccessStream();
                await page.RenderToStreamAsync(stream, new PdfPageRenderOptions { DestinationWidth = width, DestinationHeight = height });
                var bytes = new byte[stream.Size];
                using var reader = new DataReader(stream.GetInputStreamAt(0));
                await reader.LoadAsync((uint)stream.Size);
                reader.ReadBytes(bytes);
                pages.Add(new Page(firstPage + (int)i, bytes, (int)width, (int)height));
            }

            return pages;
        }
        finally
        {
            try
            {
                File.Delete(pdf);
            }
            catch (IOException)
            {
            }
        }
    }
}
