using System.Drawing;

namespace ExcelConverterTool.Theme
{
    /// <summary>
    /// Color palette styled after Microsoft Excel's UI
    /// (green ribbon accent on a light, white-card background).
    /// </summary>
    public static class ExcelColors
    {
        public static Color RibbonGreen      => Color.FromArgb(33, 115, 70);   // #217346 - Excel brand green
        public static Color RibbonGreenDark  => Color.FromArgb(24, 90, 54);    // hover/pressed
        public static Color RibbonGreenLight => Color.FromArgb(224, 240, 231); // tint for highlights

        public static Color Background => Color.FromArgb(245, 246, 247);  // #F5F6F7 app background
        public static Color CardBg     => Color.FromArgb(255, 255, 255);  // white cards
        public static Color CardBorder => Color.FromArgb(213, 218, 223);  // light grey border (Excel grid line)

        public static Color DropZoneBorder     => RibbonGreen;
        public static Color DropZoneBorderIdle => Color.FromArgb(196, 203, 210);
        public static Color DropZoneHoverBg    => RibbonGreenLight;

        public static Color TextMain  => Color.FromArgb(33, 37, 41);   // near-black
        public static Color TextMuted => Color.FromArgb(107, 114, 128);

        public static Color Success => Color.FromArgb(33, 115, 70);    // reuse ribbon green
        public static Color Danger  => Color.FromArgb(196, 43, 28);    // Excel-red for errors
        public static Color Warning => Color.FromArgb(217, 119, 6);

        public static Color ButtonSecondaryBg      => Color.FromArgb(241, 242, 243);
        public static Color ButtonSecondaryBgHover  => Color.FromArgb(230, 232, 234);
        public static Color ButtonSecondaryBorder   => Color.FromArgb(196, 203, 210);
    }
}
