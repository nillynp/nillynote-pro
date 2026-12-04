using System;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Windows.Forms;

namespace NillyNotePro
{
    internal static class OfficeSaveProbe
    {
        private static void Check(bool success, string message)
        {
            if (!success) throw new InvalidOperationException(message);
        }

        [STAThread]
        private static int Main(string[] args)
        {
            try
            {
                Native.SetProcessDPIAware();
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                string root = args[0];
                Directory.CreateDirectory(root);
                string first = Path.Combine(root, "first.docx"), second = Path.Combine(root, "second.docx");
                using (RichTextBox src = new RichTextBox { BackColor = Color.White, ForeColor = Color.Black })
                {
                    src.Text = "Πρώτο έγγραφο";
                    src.SelectAll();
                    using (Font style = new Font("Calibri", 12f, FontStyle.Underline | FontStyle.Strikeout))
                        src.SelectionFont = style;
                    src.SelectionColor = Color.DarkOrange;
                    src.SelectionBullet = true;
                    src.SelectionAlignment = HorizontalAlignment.Center;
                    WordEngine.SaveFromRichTextBox(first, src, Color.Black);
                    src.Text = "Δεύτερο έγγραφο";
                    WordEngine.SaveFromRichTextBox(second, src, Color.Black);
                }
                byte[] original = File.ReadAllBytes(first);
                string copy = Path.Combine(root, "review-copy.docx");
                using (MainForm form = new MainForm(null, true))
                {
                    form.OpenOrCreateFilePath(first);
                    Check(form.ActiveTab.Kind == DocKind.Word && form.ActiveTab.ProtectedOfficePath == first, "first document not protected");
                    RichTextBox editor = (RichTextBox)typeof(MainForm).GetField("_rtfEditor",
                        BindingFlags.Instance | BindingFlags.NonPublic).GetValue(form);
                    editor.Select(0, 0);
                    Check(editor.SelectionBullet && editor.SelectionAlignment == HorizontalAlignment.Center,
                        "Word bullet or alignment did not round-trip");
                    editor.AppendText(" — πρόχειρη αλλαγή");
                    form.OpenOrCreateFilePath(second);
                    Check(form.ActiveTab.ProtectedOfficePath == second && editor.Text.Contains("Δεύτερο"), "second document not loaded");
                    form.OpenOrCreateFilePath(first);
                    Check(editor.Text.Contains("πρόχειρη αλλαγή"), "opening a second document lost the first draft");
                    bool blocked = false;
                    try { OfficeFormat.CheckSaveTarget(form.ActiveTab, first); }
                    catch (IOException) { blocked = true; }
                    Check(blocked, "a save could replace the original");
                    OfficeFormat.CheckSaveTarget(form.ActiveTab, copy);
                    WordEngine.SaveFromRichTextBox(copy, editor, Color.Black);
                }
                byte[] after = File.ReadAllBytes(first);
                Check(Convert.ToBase64String(after) == Convert.ToBase64String(original), "import source changed");

                string workbook = Path.Combine(root, "review-book.xlsx");
                WorkbookData wb = WorkbookData.CreateEmpty();
                wb.ActiveSheet.SetRaw(0, 0, "20");
                wb.ActiveSheet.SetRaw(1, 0, "22");
                wb.ActiveSheet.SetRaw(2, 0, "=SUM(A1:A2)");
                SheetEngine.SaveWorkbook(workbook, wb);
                Check(SheetEngine.LoadWorkbook(workbook).ActiveSheet.GetDisplayOrRaw(2, 0) == "42", "sheet formula did not round-trip");
                using (MainForm form = new MainForm(null, true))
                {
                    form.OpenOrCreateFilePath(workbook);
                    Check(form.ActiveTab.Kind == DocKind.Sheet && form.ActiveTab.ProtectedOfficePath == workbook, "workbook not protected");
                }
                string atomic = Path.Combine(root, "atomic.txt");
                File.WriteAllText(atomic, "original");
                try
                {
                    OfficeFormat.SaveAtomically(atomic, delegate(string temp)
                    {
                        File.WriteAllText(temp, "incomplete");
                        throw new IOException("writer was interrupted");
                    });
                    throw new InvalidOperationException("write failure ignored");
                }
                catch (IOException) { }
                Check(File.ReadAllText(atomic) == "original", "failed write changed the previous file");
                OfficeFormat.SaveAtomically(atomic, tmp => File.WriteAllText(tmp, "replacement"));
                Check(File.ReadAllText(atomic) == "replacement", "ordinary atomic replacement failed");
                Console.WriteLine("OFFICE_IMPORT_PROTECTION=PASS MULTI_TAB_DRAFT=PASS ATOMIC_SAVE=PASS OFFICE_ROUNDTRIP=PASS");
                return 0;
            }
            catch (Exception ex) { Console.WriteLine(ex); return 1; }
        }
    }
}
