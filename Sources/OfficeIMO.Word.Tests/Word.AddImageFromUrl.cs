using System.Net;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public async Task Test_AddImageFromUrl() {
            var filePath = Path.Combine(_directoryWithFiles, "ImageFromUrl.docx");
            string imagePath = Path.Combine(_directoryWithImages, "Kulek.jpg");

            using HttpListener listener = LocalHttpListener.Start("localhost", out int port);
            var serverTask = Task.Run(async () => {
                var context = await listener.GetContextAsync();
                var bytes = File.ReadAllBytes(imagePath);
                context.Response.ContentType = "image/jpeg";
                context.Response.ContentLength64 = bytes.Length;
                await context.Response.OutputStream.WriteAsync(bytes, 0, bytes.Length);
                context.Response.OutputStream.Flush();
                context.Response.Close();
            });

            using (var document = WordDocument.Create(filePath)) {
                var img = await document.AddImageAsync(
                    new Uri($"http://localhost:{port}/"),                    OfficeIMO.OfficeLength.Pixels(40),                    OfficeIMO.OfficeLength.Pixels(40), new WordImageOptions { RemoteImageOptions = new OfficeRemoteLoadOptions { AllowPrivateNetworkAddresses = true } });
                Assert.NotNull(img);
                document.Save();
            }

            await serverTask;
            listener.Stop();

            using (var document = WordDocument.Load(filePath)) {
                Assert.Single(document.Images);
            }
        }
    }
}
