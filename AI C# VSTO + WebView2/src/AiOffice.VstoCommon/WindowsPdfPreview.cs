using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using Windows.Data.Pdf;
using Windows.Storage;
using Windows.Storage.Streams;

namespace AiOffice.VstoCommon
{
    public static class WindowsPdfPreview
    {
        public static async Task<(string Base64, int Width, int Height)> RenderPageAsync(string path, CancellationToken ct)
        {
            var file = await StorageFile.GetFileFromPathAsync(path).AsTask(ct).ConfigureAwait(false);
            var pdf = await PdfDocument.LoadFromFileAsync(file).AsTask(ct).ConfigureAwait(false);
            if (pdf.PageCount != 1) throw new InvalidOperationException("Expected a one-page PDF preview.");
            return await RenderAsync(pdf, 1, ct).ConfigureAwait(false);
        }

        public static async Task<string> RenderAttachmentPageAsync(byte[] bytes, int pageNumber, CancellationToken ct)
            => (await RenderSmartPageAsync(bytes, pageNumber, ct).ConfigureAwait(false)).Base64;

        public static async Task<(string Base64, int PageCount)> RenderSmartPageAsync(byte[] bytes, int pageNumber, CancellationToken ct)
        {
            using var input = new InMemoryRandomAccessStream();
            using (var writer = new DataWriter(input))
            {
                writer.WriteBytes(bytes);
                await writer.StoreAsync().AsTask(ct).ConfigureAwait(false);
                writer.DetachStream();
            }
            input.Seek(0);
            var pdf = await PdfDocument.LoadFromStreamAsync(input).AsTask(ct).ConfigureAwait(false);
            if (pageNumber < 1 || pageNumber > pdf.PageCount)
                throw new ArgumentOutOfRangeException(nameof(pageNumber), "Trang xem trước nằm ngoài tài liệu.");
            return ((await RenderAsync(pdf, pageNumber, ct).ConfigureAwait(false)).Base64, checked((int)pdf.PageCount));
        }

        private static async Task<(string Base64, int Width, int Height)> RenderAsync(PdfDocument pdf, int pageNumber, CancellationToken ct)
        {
            using var page = pdf.GetPage((uint)(pageNumber - 1));
            using var image = new InMemoryRandomAccessStream();
            await page.RenderToStreamAsync(image, new PdfPageRenderOptions { DestinationWidth = 1200 })
                .AsTask(ct).ConfigureAwait(false);
            using var stream = image.AsStreamForRead();
            stream.Position = 0;
            using var bitmap = Image.FromStream(stream);
            using var png = new MemoryStream();
            bitmap.Save(png, ImageFormat.Png);
            return (Convert.ToBase64String(png.ToArray()), bitmap.Width, bitmap.Height);
        }
    }
}
