using System;
using System.Diagnostics;
using System.Text.RegularExpressions;

namespace EZOffice
{
    internal sealed class OfficeHost
    {
        private readonly dynamic application;
        public string Name { get; private set; }
        public string FrameClass { get; private set; }
        public string EditorClass { get; private set; }

        public OfficeHost(object application)
        {
            this.application = application;
            using (Process process = Process.GetCurrentProcess())
            {
                switch (process.ProcessName.ToUpperInvariant())
                {
                    case "WINWORD": Name = "Word"; FrameClass = "OpusApp"; EditorClass = "_WwG"; break;
                    case "EXCEL": Name = "Excel"; FrameClass = "XLMAIN"; EditorClass = "EXCEL7"; break;
                    case "POWERPNT": Name = "PowerPoint"; FrameClass = "PPTFrameClass"; EditorClass = "paneClassDC"; break;
                    default: throw new NotSupportedException("EZOffice supports Word, Excel and PowerPoint.");
                }
            }
        }

        public void FormatSelectedCitations(bool superscript)
        {
            dynamic selection = application.Selection;
            if (selection == null || (int)selection.Type != 2) // wdSelectionNormal
                return;
            dynamic range = selection.Range.Duplicate;
            dynamic fields = range.Fields;
            int end = range.End;

            // Word Find can stop at a field. Work backwards so adding a field
            // switch never invalidates the positions still to be processed.
            for (int i = fields.Count; i > 0; i--)
            {
                dynamic field = fields[i];
                dynamic result = field.Result;
                int after = (int)result.End + 1;
                int before = (int)field.Code.Start - 1;
                FormatPlainCitations(range.Duplicate, after, end, superscript);
                if ((int)field.Type == 3 && before >= (int)range.Start && after <= end &&
                    Regex.IsMatch((string)result.Text ?? "", @"\A\[[0-9]+\]\z"))
                    FormatReference(field, superscript);
                end = before;
            }
            FormatPlainCitations(range.Duplicate, (int)range.Start, end, superscript);
        }

        private static void FormatPlainCitations(dynamic range, int start, int end, bool superscript)
        {
            while (start < end)
            {
                range.SetRange(start, end);
                dynamic find = range.Find;
                find.ClearFormatting();
                // wdFindStop plus explicit bounds keep Word inside the original selection.
                if (!(bool)find.Execute(@"\[[0-9]@\]", false, false, true, false, false, true, 0, false))
                    break;
                int next = range.End;
                if ((int)range.Start < start || next <= start || next > end)
                    break;
                SetScript(range, superscript);
                start = next;
            }
        }

        private static void FormatReference(dynamic field, bool superscript)
        {
            // CHARFORMAT reads the first character of REF on refresh.
            // Otherwise preserve the result's own formatting with MERGEFORMAT.
            dynamic code = field.Code;
            string text = code.Text;
            if (Regex.IsMatch(text, @"\\\*\s*CHARFORMAT\b", RegexOptions.IgnoreCase))
            {
                int first = (int)code.Start + text.Length - text.TrimStart().Length;
                code.SetRange(first, first + 1);
                SetScript(code, superscript);
            }
            else if (!Regex.IsMatch(text, @"\\\*\s*MERGEFORMAT\b", RegexOptions.IgnoreCase))
                code.InsertAfter(@" \* MERGEFORMAT ");
            SetScript(field.Result, superscript);
        }

        private static void SetScript(dynamic range, bool superscript)
        {
            if (superscript)
                range.Font.Superscript = -1;
            else
                range.Font.Subscript = -1;
        }

        public object GetFilesReadyForSaving()
        {
            switch (Name)
            {
                case "Word": return (int)application.BackgroundSavingStatus == 0 ? application.Documents : null;
                case "Excel": return (bool)application.Ready ? application.Workbooks : null;
                default: return application.Presentations;
            }
        }

        public bool TryScroll(IntPtr frame, int lines, double editorX, double editorY)
        {
            dynamic window = application.ActiveWindow;
            if (window == null)
                return false;

            if (Name == "PowerPoint")
            {
                int view = (int)window.ViewType;
                const int normalView = 9;
                if (view == normalView && (editorX < (float)window.SplitHorizontal || editorY > (float)window.SplitVertical))
                    return false;
                if (view != normalView && view != 1 && view != 2 && view != 8)
                    return false;
            }
            else if ((IntPtr)(int)window.Hwnd != frame)
            {
                return false;
            }

            if (lines != 0)
                window.SmallScroll(0, 0, Math.Max(0, lines), Math.Max(0, -lines));
            return true;
        }
    }
}
