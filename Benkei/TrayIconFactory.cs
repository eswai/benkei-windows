using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;

namespace Benkei
{
    internal static class TrayIconFactory
    {
        /// <summary>
        /// 変換OFF時（サスペンド中）のトレイアイコンを元アイコンからグレースケール・半透明で生成する。
        /// </summary>
        public static Icon CreateInactiveIcon(Icon activeIcon)
        {
            if (activeIcon == null)
            {
                throw new ArgumentNullException(nameof(activeIcon));
            }

            using (var sourceBitmap = activeIcon.ToBitmap())
            using (var dimmedBitmap = new Bitmap(sourceBitmap.Width, sourceBitmap.Height, PixelFormat.Format32bppArgb))
            using (var graphics = Graphics.FromImage(dimmedBitmap))
            using (var attributes = new ImageAttributes())
            {
                var matrix = new ColorMatrix(new[]
                {
                    new[] { 0.30f, 0.30f, 0.30f, 0f,    0f },
                    new[] { 0.59f, 0.59f, 0.59f, 0f,    0f },
                    new[] { 0.11f, 0.11f, 0.11f, 0f,    0f },
                    new[] { 0f,    0f,    0f,    0.45f, 0f },
                    new[] { 0f,    0f,    0f,    0f,    1f }
                });
                attributes.SetColorMatrix(matrix);

                graphics.DrawImage(
                    sourceBitmap,
                    new Rectangle(0, 0, dimmedBitmap.Width, dimmedBitmap.Height),
                    0,
                    0,
                    sourceBitmap.Width,
                    sourceBitmap.Height,
                    GraphicsUnit.Pixel,
                    attributes);

                var hIcon = dimmedBitmap.GetHicon();
                try
                {
                    using (var tempIcon = Icon.FromHandle(hIcon))
                    {
                        return (Icon)tempIcon.Clone();
                    }
                }
                finally
                {
                    DestroyIcon(hIcon);
                }
            }
        }

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool DestroyIcon(IntPtr hIcon);
    }
}
