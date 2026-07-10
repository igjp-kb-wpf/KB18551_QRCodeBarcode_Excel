using Infragistics.Controls.Barcodes;
using Infragistics.Documents.Excel;
using System.Drawing;
using System.IO;
using System.Windows;
using System.Windows.Media;
using System.Windows.Media.Imaging;

namespace QRCodeBarcode_Excel
{
    /// <summary>
    /// Interaction logic for MainWindow.xaml
    /// </summary>
    public partial class MainWindow : Window
    {
        public MainWindow()
        {
            InitializeComponent();
        }

        private void Button_Click(object sender, RoutedEventArgs e)
        {
            //Ecelのワークブックを作成する
            var wb = new Workbook(WorkbookFormat.Excel2007);
            var ws = wb.Worksheets.Add("sheet1");

            XamQRCodeBarcode qrCode;

            for (var i = 0; i < 3; i++)
            {
                //XamQRCodeBarcodeを作成する
                qrCode = new XamQRCodeBarcode
                {
                    Data = "my test " + i,
                    Width = 100,
                    Height = 100
                };

                qrCode.Measure(new System.Windows.Size(qrCode.Width, qrCode.Height));
                qrCode.Arrange(new Rect(0, 0, qrCode.Width, qrCode.Height));

                //XamQRCodeBarcodeをRenderTargetBitmapに描画する
                var renderTargetBitmap = new RenderTargetBitmap((int)qrCode.ActualWidth, (int)qrCode.ActualHeight, 96, 96, PixelFormats.Default);
                renderTargetBitmap.Render(qrCode);

                //RenderTargetBitmapをMemoryStreamに保存する
                var stream = new MemoryStream();
                var encoder = new BmpBitmapEncoder();
                encoder.Frames.Add(BitmapFrame.Create(renderTargetBitmap));
                encoder.Save(stream);

                //MemoryStreamからBitmapを作成する
                var bitmap = new Bitmap(stream);

                var gfx = Graphics.FromImage(bitmap);

                //WorksheetImageを作成する
                var wsi = new WorksheetImage(bitmap);
                wsi.SetBoundsInTwips(
                ws,
                new Rect(
                 PixelsToTwips(50 + (i * 200), gfx), // 左 
                 PixelsToTwips(50, gfx), // 上 
                 PixelsToTwips(bitmap.Width, gfx),
                 PixelsToTwips(bitmap.Height + 30, gfx)));

                //QRコードの画像をExcelのワークシートに追加する
                ws.Shapes.Add(wsi);
            }

            //Excelファイルを保存する
            wb.Save(@"..\..\..\Excel\mySampleQRCode.xlsx");
        }

        public double PixelsToTwips(int pixels, Graphics gfx)
        {
            double p = pixels * 72 / gfx.DpiX;
            return p * 20;
        }
    }
}