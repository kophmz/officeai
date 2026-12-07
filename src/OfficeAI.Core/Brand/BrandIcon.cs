#if NET472
using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Windows.Forms;

namespace OfficeAI.Core.Brand
{
    /// <summary>
    /// 品牌标记（页面左上角那个蓝色圆角方块）的位图版本，给 Ribbon 按钮当图标用。
    ///
    /// <para>
    /// 颜色与圆角**照抄页面**（<c>web/app.css</c> 的 <c>.panel-mark</c>：
    /// 16px、圆角 5px、<c>linear-gradient(135deg, #2f6fed, #7b5cf0)</c>），
    /// 所以这里不存 PNG 资源——两处同时改样式不会漂。
    /// </para>
    /// <para>
    /// 只有 net472（两个加载项）编这段：net10 那份（测试、CLI）不碰 GDI+，
    /// 引用 System.Drawing/Windows.Forms 会把它拖成 Windows-only。
    /// </para>
    /// <para>
    /// <c>Picture</c> 给的是 Ribbon 的 <c>getImage</c> 回调要的 IPictureDisp。
    /// <c>AxHost.GetIPictureDispFromPicture</c> 是 protected，只能从派生类里调——
    /// 这是 OLE 图片转换唯一现成的实现，不要自己手写 IPictureDisp。
    /// </para>
    /// </summary>
    public static class BrandIcon
    {
        private static readonly Color From = Color.FromArgb(0x2F, 0x6F, 0xED);
        private static readonly Color To = Color.FromArgb(0x7B, 0x5C, 0xF0);

        /// <summary>页面上的圆角是 5/16，Ribbon 大按钮用 32px，按比例走。</summary>
        private const float RadiusRatio = 5f / 16f;

        /// <summary>画一张边长为 <paramref name="size"/> 的标记（透明底）。</summary>
        public static Bitmap Render(int size)
        {
            if (size <= 0) throw new ArgumentOutOfRangeException(nameof(size));

            var bitmap = new Bitmap(size, size, PixelFormat.Format32bppArgb);
            using (var g = Graphics.FromImage(bitmap))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;

                // 留 0.5px 内缩：抗锯齿的边压在位图边界上会被裁掉一半，看起来像缺角
                var box = new RectangleF(0.5f, 0.5f, size - 1f, size - 1f);
                using (var path = Rounded(box, size * RadiusRatio))
                using (var brush = new LinearGradientBrush(
                           new PointF(box.Left, box.Top), new PointF(box.Right, box.Bottom), From, To))
                {
                    g.FillPath(brush, path);
                }
            }

            return bitmap;
        }

        /// <summary>Ribbon <c>getImage</c> 回调的返回值（IPictureDisp）。</summary>
        public static object Picture(int size) => PictureHost.FromImage(Render(size));

        private static GraphicsPath Rounded(RectangleF box, float radius)
        {
            var d = radius * 2f;
            var path = new GraphicsPath();
            path.AddArc(box.Left, box.Top, d, d, 180, 90);
            path.AddArc(box.Right - d, box.Top, d, d, 270, 90);
            path.AddArc(box.Right - d, box.Bottom - d, d, d, 0, 90);
            path.AddArc(box.Left, box.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        /// <summary>
        /// 只为拿 <c>GetIPictureDispFromPicture</c>（protected static）而存在的壳：
        /// 不实例化，构造参数随便给个合法 GUID 就行。
        /// </summary>
        private sealed class PictureHost : AxHost
        {
            private PictureHost()
                : base("00000000-0000-0000-0000-000000000000")
            {
            }

            internal static object FromImage(Image image) => GetIPictureDispFromPicture(image);
        }
    }
}
#endif
