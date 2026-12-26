// 実際のフォントで文字幅を測定する (行の高さの見積もり用)。System.Drawing を使うため、Windows PowerShell でのみ読み込む。
using System;
using System.Drawing;
using System.Drawing.Text;

namespace Cwl
{
    public static class FontMetrics
    {
        /// <summary>指定フォントの文字幅を測定し、CellText に設定する。測定できない場合は既定の概算値のまま動作する。</summary>
        public static bool Apply(string fontName, float size)
        {
            try
            {
                float[] w = new float[65536];
                using (Bitmap bmp = new Bitmap(8, 8))
                using (Graphics g = Graphics.FromImage(bmp))
                using (Font f = new Font(fontName, size * 8, FontStyle.Regular, GraphicsUnit.Pixel))
                using (StringFormat sf = new StringFormat(StringFormat.GenericTypographic))
                {
                    if (!string.Equals(f.Name, fontName, StringComparison.OrdinalIgnoreCase)) return false; // 別のフォントで代替された
                    sf.FormatFlags |= StringFormatFlags.MeasureTrailingSpaces;
                    g.TextRenderingHint = TextRenderingHint.AntiAlias;
                    float zero = Measure(g, f, sf, "0000000000") / 10f;
                    if (zero <= 0) return false;
                    Range(w, g, f, sf, zero, 0x20, 0x7E);
                    Range(w, g, f, sf, zero, 0x2010, 0x203F);
                    Range(w, g, f, sf, zero, 0x2190, 0x21FF);
                    Range(w, g, f, sf, zero, 0x3000, 0x30FF);
                    Range(w, g, f, sf, zero, 0xFF01, 0xFF9F);
                    float kanji = Measure(g, f, sf, "漢字日本語分析時刻件数") / 11f / zero; // 漢字は等幅のため代表値を使う
                    for (int c = 0x3400; c <= 0x9FFF; c++) w[c] = kanji;
                    for (int c = 0xF900; c <= 0xFAFF; c++) w[c] = kanji;
                }
                CellText.CharWidths = w;
                return true;
            }
            catch (ArgumentException) { return false; }
            catch (System.Runtime.InteropServices.ExternalException) { return false; }
        }

        private static float Measure(Graphics g, Font f, StringFormat sf, string s) { return g.MeasureString(s, f, 100000, sf).Width; }

        private static void Range(float[] w, Graphics g, Font f, StringFormat sf, float zero, int from, int to)
        {
            for (int c = from; c <= to; c++) w[c] = Measure(g, f, sf, ((char)c).ToString()) / zero;
        }
    }
}
