// ============================================================================
// NillyNote Pro — Zero-DLL Native Office Engines (Word + Excel + Formulas)
// created by Nilly graphics — https://nillygraphics.com/
// Strictly C# 5 compatible (.NET Framework 4.x csc.exe — 0 external DLLs)
// Word : .docx (R/W), .rtf (R/W), .odt (R/W), .doc (OLE2 Read), .html/.htm (R)
// Excel: .xlsx (R/W), .csv/.tsv (R/W), .ods (R/W), .xls (OLE2 BIFF8 Read)
// ============================================================================

using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using System.Xml;

namespace NillyNotePro
{
    internal enum DocKind
    {
        Text = 0,
        Word = 1,
        Sheet = 2
    }

    internal static class OfficeFormat
    {
        private static readonly string[] WordExts = new string[] { ".docx", ".rtf", ".odt", ".doc" };
        private static readonly string[] SheetExts = new string[] { ".xlsx", ".xls", ".ods", ".csv", ".tsv" };
        private const int MaxInput = 32 * 1024 * 1024;
        private const long MaxXml = 8L * 1024 * 1024;
        private const long MaxExpanded = 96L * 1024 * 1024;

        public static byte[] ReadOfficeBytes(string path)
        {
            using (FileStream stream = File.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read))
            using (BinaryReader reader = new BinaryReader(stream))
            {
                if (stream.Length > MaxInput) throw new InvalidDataException("Μέγιστο μέγεθος εγγράφου: 32 MB.");
                return reader.ReadBytes((int)stream.Length);
            }
        }

        public static XmlReader OpenXml(ZipArchiveEntry entry, Stream stream)
        {
            if (entry.Length > MaxXml) throw new InvalidDataException("Το περιεχόμενο του εγγράφου είναι πολύ μεγάλο.");
            return XmlReader.Create(stream, new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = MaxXml
            });
        }

        public static XmlDocument ReadXml(ZipArchiveEntry entry)
        {
            XmlDocument doc = new XmlDocument { XmlResolver = null };
            using (Stream stream = entry.Open())
            using (XmlReader reader = OpenXml(entry, stream)) doc.Load(reader);
            return doc;
        }

        public static void CheckContainer(ZipArchive archive)
        {
            if (archive.Entries.Count > 1500) throw new InvalidDataException("Το έγγραφο έχει πάρα πολλά τμήματα.");
            long total = 0;
            HashSet<string> names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (ZipArchiveEntry entry in archive.Entries)
            {
                string path = entry.FullName.Replace('\\', '/');
                if (!names.Add(path)) throw new InvalidDataException("Το έγγραφο έχει διπλές καταχωρίσεις.");
                if (path.EndsWith("/vbaProject.bin", StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("Αρχεία με μακροεντολές δεν υποστηρίζονται.");
                if (entry.Length < 0 || entry.Length > MaxExpanded - total)
                    throw new InvalidDataException("Το αποσυμπιεσμένο έγγραφο υπερβαίνει το διαθέσιμο όριο.");
                total += entry.Length;
            }
        }

        public static void SaveAtomically(string path, Action<string> write)
        {
            string directory = Path.GetDirectoryName(path);
            Directory.CreateDirectory(directory);
            string tmp = Path.Combine(directory, ".nilly-" + Guid.NewGuid().ToString("N") + ".tmp");
            try
            {
                using (FileStream reserve = new FileStream(tmp, FileMode.CreateNew, FileAccess.Write, FileShare.None)) { }
                write(tmp);
                if (File.Exists(path)) File.Replace(tmp, path, null);
                else File.Move(tmp, path);
            }
            finally { if (File.Exists(tmp)) { try { File.Delete(tmp); } catch { } } }
        }

        public static bool SamePath(string first, string second)
        {
            return !string.IsNullOrEmpty(first) && !string.IsNullOrEmpty(second) &&
                string.Equals(Path.GetFullPath(first), Path.GetFullPath(second), StringComparison.OrdinalIgnoreCase);
        }

        public static void CheckSaveTarget(NoteTab tab, string path)
        {
            if (tab.Kind == DocKind.Text) return;
            if (SamePath(path, tab.ProtectedOfficePath))
                throw new IOException("Το πρωτότυπο προστατεύεται. Διάλεξε διαφορετικό όνομα για το αντίγραφο.");
            if (SamePath(path, tab.FilePath) && tab.LastDiskWriteUtc != DateTime.MinValue &&
                (!File.Exists(path) || File.GetLastWriteTimeUtc(path) != tab.LastDiskWriteUtc))
                throw new IOException("Το αρχείο άλλαξε εκτός NillyNote. Αποθήκευσε αντίγραφο με άλλο όνομα.");
        }

        public static DocKind DetectKind(string path)
        {
            if (string.IsNullOrEmpty(path)) return DocKind.Text;
            string ext = Path.GetExtension(path).ToLowerInvariant();
            for (int i = 0; i < WordExts.Length; i++) if (ext == WordExts[i]) return DocKind.Word;
            for (int i = 0; i < SheetExts.Length; i++) if (ext == SheetExts[i]) return DocKind.Sheet;
            return DocKind.Text;
        }

        public static bool IsWordExt(string path) { return DetectKind(path) == DocKind.Word; }
        public static bool IsSheetExt(string path) { return DetectKind(path) == DocKind.Sheet; }

        public static string ColIndexToName(int col)
        {
            if (col < 0) return "A";
            StringBuilder sb = new StringBuilder(4);
            int c = col + 1;
            while (c > 0)
            {
                int rem = (c - 1) % 26;
                sb.Insert(0, (char)('A' + rem));
                c = (c - 1) / 26;
            }
            return sb.ToString();
        }

        public static int ColNameToIndex(string name)
        {
            if (string.IsNullOrEmpty(name)) return 0;
            int col = 0;
            for (int i = 0; i < name.Length; i++)
            {
                char ch = char.ToUpperInvariant(name[i]);
                if (ch < 'A' || ch > 'Z') break;
                col = col * 26 + (ch - 'A' + 1);
            }
            return Math.Max(0, col - 1);
        }

        public static bool TryParseCellRef(string cellRef, out int row, out int col)
        {
            row = 0; col = 0;
            if (string.IsNullOrEmpty(cellRef)) return false;
            int i = 0;
            if (i < cellRef.Length && cellRef[i] == '$') i++;
            int cStart = i;
            while (i < cellRef.Length && ((cellRef[i] >= 'A' && cellRef[i] <= 'Z') || (cellRef[i] >= 'a' && cellRef[i] <= 'z'))) i++;
            if (i == cStart || i - cStart > 3) return false;
            string colPart = cellRef.Substring(cStart, i - cStart);
            if (i < cellRef.Length && cellRef[i] == '$') i++;
            int rStart = i;
            while (i < cellRef.Length && cellRef[i] >= '0' && cellRef[i] <= '9') i++;
            if (i == rStart || i != cellRef.Length) return false;
            int rVal;
            if (!int.TryParse(cellRef.Substring(rStart), NumberStyles.Integer, CultureInfo.InvariantCulture, out rVal) ||
                rVal <= 0 || rVal > 1048576)
                return false;
            col = ColNameToIndex(colPart);
            if (col >= 16384) return false;
            row = rVal - 1;
            return true;
        }

        public static string CellKey(int row, int col)
        {
            return row.ToString(CultureInfo.InvariantCulture) + ":" + col.ToString(CultureInfo.InvariantCulture);
        }

        public static bool TryParseNumber(string raw, out double val)
        {
            val = 0;
            if (string.IsNullOrWhiteSpace(raw)) return false;
            string s = raw.Trim();
            if (double.TryParse(s, NumberStyles.Float | NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out val))
                return !double.IsNaN(val) && !double.IsInfinity(val);
            // Support Greek/European comma decimal (e.g. "12,50" without spaces/multiple commas)
            if (s.IndexOf('.') < 0 && s.IndexOf(',') >= 0 && s.IndexOf(',') == s.LastIndexOf(','))
            {
                string alt = s.Replace(',', '.');
                if (double.TryParse(alt, NumberStyles.Float | NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out val))
                    return !double.IsNaN(val) && !double.IsInfinity(val);
            }
            return false;
        }

        public static string FormatNumber(double val)
        {
            if (double.IsNaN(val) || double.IsInfinity(val)) return "#NUM!";
            if (Math.Abs(val) < 1e-12) val = 0;
            return val.ToString("0.##########", CultureInfo.InvariantCulture);
        }

        public static DateTime ExcelSerialToDate(double serial)
        {
            // Excel 1900 date system (with Lotus 1-2-3 Feb 29, 1900 bug adjustment)
            double days = serial >= 60.0 ? serial - 1.0 : serial;
            return new DateTime(1899, 12, 31).AddDays(days);
        }
    }

    // ========================================================================
    // SPREADSHEET MODEL (SPARSE MULTI-SHEET — ULTRA-LOW MEMORY)
    // ========================================================================
    internal sealed class SheetData
    {
        public string Name;
        public readonly Dictionary<long, string> RawCells = new Dictionary<long, string>();
        public readonly Dictionary<long, string> EvalCache = new Dictionary<long, string>();
        public int MaxRow = 0;
        public int MaxCol = 0;

        public SheetData(string name)
        {
            Name = string.IsNullOrWhiteSpace(name) ? "Φύλλο 1" : name.Trim();
        }

        public static long PackKey(int row, int col)
        {
            return (((long)row) << 20) | ((long)((uint)col & 0xFFFFFu));
        }

        public static int UnpackRow(long key) { return (int)(key >> 20); }
        public static int UnpackCol(long key) { return (int)(key & 0xFFFFF); }

        public string GetRaw(int row, int col)
        {
            string v;
            return RawCells.TryGetValue(PackKey(row, col), out v) ? v : "";
        }

        public void SetRaw(int row, int col, string val)
        {
            if (row < 0 || col < 0) return;
            long k = PackKey(row, col);
            if (string.IsNullOrEmpty(val))
            {
                RawCells.Remove(k);
                EvalCache.Remove(k);
                return;
            }
            RawCells[k] = val;
            if (row + 1 > MaxRow) MaxRow = row + 1;
            if (col + 1 > MaxCol) MaxCol = col + 1;
        }

        public void RecalculateBounds()
        {
            int mr = 0, mc = 0;
            foreach (KeyValuePair<long, string> kv in RawCells)
            {
                if (string.IsNullOrEmpty(kv.Value)) continue;
                int r = UnpackRow(kv.Key) + 1;
                int c = UnpackCol(kv.Key) + 1;
                if (r > mr) mr = r;
                if (c > mc) mc = c;
            }
            MaxRow = mr;
            MaxCol = mc;
        }

        public void InsertRow(int atRow)
        {
            Dictionary<long, string> next = new Dictionary<long, string>(RawCells.Count);
            foreach (KeyValuePair<long, string> kv in RawCells)
            {
                int r = UnpackRow(kv.Key);
                int c = UnpackCol(kv.Key);
                next[PackKey(r >= atRow ? r + 1 : r, c)] = kv.Value;
            }
            RawCells.Clear();
            foreach (KeyValuePair<long, string> kv in next) RawCells[kv.Key] = kv.Value;
            RecalculateBounds();
        }

        public void DeleteRow(int atRow)
        {
            Dictionary<long, string> next = new Dictionary<long, string>(RawCells.Count);
            foreach (KeyValuePair<long, string> kv in RawCells)
            {
                int r = UnpackRow(kv.Key);
                int c = UnpackCol(kv.Key);
                if (r == atRow) continue;
                next[PackKey(r > atRow ? r - 1 : r, c)] = kv.Value;
            }
            RawCells.Clear();
            foreach (KeyValuePair<long, string> kv in next) RawCells[kv.Key] = kv.Value;
            RecalculateBounds();
        }

        public void InsertCol(int atCol)
        {
            Dictionary<long, string> next = new Dictionary<long, string>(RawCells.Count);
            foreach (KeyValuePair<long, string> kv in RawCells)
            {
                int r = UnpackRow(kv.Key);
                int c = UnpackCol(kv.Key);
                next[PackKey(r, c >= atCol ? c + 1 : c)] = kv.Value;
            }
            RawCells.Clear();
            foreach (KeyValuePair<long, string> kv in next) RawCells[kv.Key] = kv.Value;
            RecalculateBounds();
        }

        public void DeleteCol(int atCol)
        {
            Dictionary<long, string> next = new Dictionary<long, string>(RawCells.Count);
            foreach (KeyValuePair<long, string> kv in RawCells)
            {
                int r = UnpackRow(kv.Key);
                int c = UnpackCol(kv.Key);
                if (c == atCol) continue;
                next[PackKey(r, c > atCol ? c - 1 : c)] = kv.Value;
            }
            RawCells.Clear();
            foreach (KeyValuePair<long, string> kv in next) RawCells[kv.Key] = kv.Value;
            RecalculateBounds();
        }

        public void SortByColumn(int col, bool ascending, bool hasHeaderRow)
        {
            RecalculateBounds();
            if (MaxRow <= (hasHeaderRow ? 1 : 0)) return;
            int startRow = hasHeaderRow ? 1 : 0;
            List<int> rowOrder = new List<int>();
            for (int r = startRow; r < MaxRow; r++) rowOrder.Add(r);

            rowOrder.Sort(delegate(int ra, int rb)
            {
                string sa = GetDisplayOrRaw(ra, col);
                string sb = GetDisplayOrRaw(rb, col);
                bool ea = string.IsNullOrWhiteSpace(sa);
                bool eb = string.IsNullOrWhiteSpace(sb);
                if (ea && eb) return ra.CompareTo(rb);
                if (ea) return 1;
                if (eb) return -1;
                double da, db;
                int cmp;
                if (OfficeFormat.TryParseNumber(sa, out da) && OfficeFormat.TryParseNumber(sb, out db))
                    cmp = da.CompareTo(db);
                else
                    cmp = StringComparer.CurrentCultureIgnoreCase.Compare(sa, sb);
                return ascending ? cmp : -cmp;
            });

            Dictionary<long, string> next = new Dictionary<long, string>(RawCells.Count);
            if (hasHeaderRow)
            {
                for (int c = 0; c < MaxCol; c++)
                {
                    string hv = GetRaw(0, c);
                    if (!string.IsNullOrEmpty(hv)) next[PackKey(0, c)] = hv;
                }
            }
            for (int idx = 0; idx < rowOrder.Count; idx++)
            {
                int oldR = rowOrder[idx];
                int newR = startRow + idx;
                for (int c = 0; c < MaxCol; c++)
                {
                    string v = GetRaw(oldR, c);
                    if (!string.IsNullOrEmpty(v)) next[PackKey(newR, c)] = v;
                }
            }
            RawCells.Clear();
            foreach (KeyValuePair<long, string> kv in next) RawCells[kv.Key] = kv.Value;
        }

        public string GetDisplayOrRaw(int row, int col)
        {
            long k = PackKey(row, col);
            string ev;
            if (EvalCache.TryGetValue(k, out ev)) return ev;
            string rv;
            return RawCells.TryGetValue(k, out rv) ? rv : "";
        }
    }

    internal sealed class WorkbookData
    {
        public readonly List<SheetData> Sheets = new List<SheetData>();
        public int ActiveSheetIndex = 0;
        public char CsvDelimiter = ';';

        public SheetData ActiveSheet
        {
            get
            {
                if (Sheets.Count == 0) Sheets.Add(new SheetData("Φύλλο 1"));
                if (ActiveSheetIndex < 0 || ActiveSheetIndex >= Sheets.Count) ActiveSheetIndex = 0;
                return Sheets[ActiveSheetIndex];
            }
        }

        public SheetData FindSheet(string name)
        {
            if (string.IsNullOrEmpty(name)) return null;
            string clean = name.Trim().Trim('\'');
            for (int i = 0; i < Sheets.Count; i++)
                if (Sheets[i].Name.Equals(clean, StringComparison.OrdinalIgnoreCase)) return Sheets[i];
            return null;
        }

        public static WorkbookData CreateEmpty()
        {
            WorkbookData wb = new WorkbookData();
            wb.Sheets.Add(new SheetData("Φύλλο 1"));
            return wb;
        }
    }

    // ========================================================================
    // LIGHTWEIGHT EXCEL FORMULA ENGINE (SUM, AVG, MIN, MAX, COUNT, IF, ETC.)
    // ========================================================================
    internal static class FormulaEngine
    {
        public static void RecalculateWorkbook(WorkbookData wb)
        {
            if (wb == null) return;
            for (int s = 0; s < wb.Sheets.Count; s++) wb.Sheets[s].EvalCache.Clear();
            for (int s = 0; s < wb.Sheets.Count; s++)
            {
                SheetData sh = wb.Sheets[s];
                List<long> keys = new List<long>(sh.RawCells.Keys);
                for (int i = 0; i < keys.Count; i++)
                {
                    long k = keys[i];
                    string raw = sh.RawCells[k];
                    if (!string.IsNullOrEmpty(raw) && raw[0] == '=')
                    {
                        HashSet<string> visiting = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                        sh.EvalCache[k] = EvaluateCell(wb, sh, SheetData.UnpackRow(k), SheetData.UnpackCol(k), visiting);
                    }
                    else
                    {
                        sh.EvalCache[k] = raw;
                    }
                }
            }
        }

        public static string EvaluateCell(WorkbookData wb, SheetData sh, int row, int col, HashSet<string> visiting)
        {
            long k = SheetData.PackKey(row, col);
            string cached;
            if (sh.EvalCache.TryGetValue(k, out cached)) return cached;

            string raw = sh.GetRaw(row, col);
            if (string.IsNullOrEmpty(raw) || raw[0] != '=') return raw;
            if (raw.Length > 1024) return "#ERR!";
            int complex = 0;
            bool quoted = false;
            for (int i = 1; i < raw.Length; i++)
            {
                char ch = raw[i];
                if (ch == '"') quoted = !quoted;
                else if (!quoted && (ch == '(' || ch == '^' || ch == '+' || ch == '-') && ++complex > 48)
                    return "#ERR!";
            }

            string visitId = sh.Name + "!" + row + ":" + col;
            if (visiting.Count >= 24 || !visiting.Add(visitId)) return "#REF!";

            try
            {
                string expr = raw.Substring(1).Trim();
                if (string.IsNullOrEmpty(expr)) return "";
                Parser p = new Parser(wb, sh, expr, visiting);
                object res = p.ParseComparison();
                string text = ValueToString(res);
                sh.EvalCache[k] = text;
                return text;
            }
            catch (DivideByZeroException)
            {
                return "#DIV/0!";
            }
            catch
            {
                return "#ERR!";
            }
            finally
            {
                visiting.Remove(visitId);
            }
        }

        private static string ValueToString(object v)
        {
            if (v == null) return "";
            if (v is double) return OfficeFormat.FormatNumber((double)v);
            if (v is bool) return ((bool)v) ? "TRUE" : "FALSE";
            return Convert.ToString(v, CultureInfo.InvariantCulture);
        }

        private static double ToDouble(object v)
        {
            if (v == null) return 0;
            if (v is double) return (double)v;
            if (v is bool) return ((bool)v) ? 1.0 : 0.0;
            double d;
            return OfficeFormat.TryParseNumber(Convert.ToString(v, CultureInfo.InvariantCulture), out d) ? d : 0;
        }

        private static bool IsTruthy(object v)
        {
            if (v == null) return false;
            if (v is bool) return (bool)v;
            if (v is double) return Math.Abs((double)v) > 1e-12;
            string s = Convert.ToString(v, CultureInfo.InvariantCulture).Trim();
            if (s.Equals("TRUE", StringComparison.OrdinalIgnoreCase)) return true;
            if (s.Equals("FALSE", StringComparison.OrdinalIgnoreCase) || s.Length == 0) return false;
            double d;
            return OfficeFormat.TryParseNumber(s, out d) ? Math.Abs(d) > 1e-12 : true;
        }

        private sealed class Parser
        {
            private readonly WorkbookData _wb;
            private readonly SheetData _sh;
            private readonly string _s;
            private readonly HashSet<string> _visiting;
            private int _pos;

            public Parser(WorkbookData wb, SheetData sh, string s, HashSet<string> visiting)
            {
                _wb = wb; _sh = sh; _s = s; _visiting = visiting; _pos = 0;
            }

            private void SkipWs() { while (_pos < _s.Length && char.IsWhiteSpace(_s[_pos])) _pos++; }
            private char Peek() { SkipWs(); return _pos < _s.Length ? _s[_pos] : '\0'; }

            public object ParseComparison()
            {
                object left = ParseConcat();
                SkipWs();
                if (_pos >= _s.Length) return left;
                string op = null;
                if (_pos + 1 < _s.Length)
                {
                    string two = _s.Substring(_pos, 2);
                    if (two == "<=" || two == ">=" || two == "<>" || two == "!=") { op = two; _pos += 2; }
                }
                if (op == null && (_s[_pos] == '=' || _s[_pos] == '<' || _s[_pos] == '>'))
                {
                    op = _s[_pos].ToString();
                    _pos++;
                }
                if (op == null) return left;

                object right = ParseConcat();
                double dl = 0, dr = 0;
                bool numBoth = TryAsNumber(left, out dl) && TryAsNumber(right, out dr);
                int cmp = numBoth
                    ? dl.CompareTo(dr)
                    : StringComparer.CurrentCultureIgnoreCase.Compare(ValueToString(left), ValueToString(right));

                if (op == "=") return cmp == 0;
                if (op == "<>" || op == "!=") return cmp != 0;
                if (op == "<") return cmp < 0;
                if (op == "<=") return cmp <= 0;
                if (op == ">") return cmp > 0;
                if (op == ">=") return cmp >= 0;
                return false;
            }

            private static bool TryAsNumber(object o, out double d)
            {
                d = 0;
                if (o is double) { d = (double)o; return true; }
                if (o == null) return false;
                return OfficeFormat.TryParseNumber(Convert.ToString(o, CultureInfo.InvariantCulture), out d);
            }

            private object ParseConcat()
            {
                object left = ParseAddSub();
                while (Peek() == '&')
                {
                    _pos++;
                    object right = ParseAddSub();
                    left = ValueToString(left) + ValueToString(right);
                }
                return left;
            }

            private object ParseAddSub()
            {
                object left = ParseMulDiv();
                while (true)
                {
                    char c = Peek();
                    if (c == '+' || c == '-')
                    {
                        _pos++;
                        object right = ParseMulDiv();
                        double a = ToDouble(left), b = ToDouble(right);
                        left = (c == '+') ? (a + b) : (a - b);
                    }
                    else break;
                }
                return left;
            }

            private object ParseMulDiv()
            {
                object left = ParsePower();
                while (true)
                {
                    char c = Peek();
                    if (c == '*' || c == '/')
                    {
                        _pos++;
                        object right = ParsePower();
                        double a = ToDouble(left), b = ToDouble(right);
                        if (c == '/')
                        {
                            if (Math.Abs(b) < 1e-15) throw new DivideByZeroException();
                            left = a / b;
                        }
                        else left = a * b;
                    }
                    else break;
                }
                return left;
            }

            private object ParsePower()
            {
                object left = ParseUnary();
                if (Peek() == '^')
                {
                    _pos++;
                    object right = ParsePower();
                    return Math.Pow(ToDouble(left), ToDouble(right));
                }
                return left;
            }

            private object ParseUnary()
            {
                char c = Peek();
                if (c == '+') { _pos++; return ToDouble(ParseUnary()); }
                if (c == '-') { _pos++; return -ToDouble(ParseUnary()); }
                return ParsePrimary();
            }

            private object ParsePrimary()
            {
                char c = Peek();
                if (c == '(')
                {
                    _pos++;
                    object v = ParseComparison();
                    if (Peek() == ')') _pos++;
                    return v;
                }
                if (c == '"')
                {
                    _pos++;
                    StringBuilder sb = new StringBuilder();
                    while (_pos < _s.Length)
                    {
                        if (_s[_pos] == '"')
                        {
                            if (_pos + 1 < _s.Length && _s[_pos + 1] == '"') { sb.Append('"'); _pos += 2; }
                            else { _pos++; break; }
                        }
                        else sb.Append(_s[_pos++]);
                    }
                    return sb.ToString();
                }
                if ((c >= '0' && c <= '9') || c == '.')
                {
                    int start = _pos;
                    while (_pos < _s.Length && ((_s[_pos] >= '0' && _s[_pos] <= '9') || _s[_pos] == '.')) _pos++;
                    double num;
                    double.TryParse(_s.Substring(start, _pos - start), NumberStyles.Float, CultureInfo.InvariantCulture, out num);
                    if (Peek() == '%') { _pos++; num /= 100.0; }
                    return num;
                }

                // Quoted sheet name e.g. 'Sheet 2'!A1
                if (c == '\'')
                {
                    _pos++;
                    int st = _pos;
                    while (_pos < _s.Length && _s[_pos] != '\'') _pos++;
                    string shName = _s.Substring(st, _pos - st);
                    if (_pos < _s.Length && _s[_pos] == '\'') _pos++;
                    if (Peek() == '!')
                    {
                        _pos++;
                        string refTok = ReadToken();
                        SheetData target = _wb.FindSheet(shName) ?? _sh;
                        return ReadCellValue(target, refTok);
                    }
                    return shName;
                }

                // Identifier: Function(...) or Sheet!Cell or Cell or TRUE/FALSE
                int idStart = _pos;
                string tok = ReadToken();
                if (string.IsNullOrEmpty(tok)) return 0.0;

                if (Peek() == '!')
                {
                    _pos++;
                    string refTok = ReadToken();
                    SheetData target = _wb.FindSheet(tok) ?? _sh;
                    return ReadCellValue(target, refTok);
                }

                if (Peek() == '(')
                {
                    _pos++;
                    return EvalFunction(tok.ToUpperInvariant());
                }

                if (tok.Equals("TRUE", StringComparison.OrdinalIgnoreCase)) return true;
                if (tok.Equals("FALSE", StringComparison.OrdinalIgnoreCase)) return false;

                int r, col;
                if (OfficeFormat.TryParseCellRef(tok, out r, out col))
                    return ReadCellValue(_sh, tok);

                // Unknown token -> avoid infinite loop
                if (_pos == idStart) _pos++;
                return 0.0;
            }

            private string ReadToken()
            {
                SkipWs();
                int start = _pos;
                while (_pos < _s.Length)
                {
                    char ch = _s[_pos];
                    if (char.IsLetterOrDigit(ch) || ch == '_' || ch == '$' || ch == '.') _pos++;
                    else break;
                }
                return _s.Substring(start, _pos - start);
            }

            private object ReadCellValue(SheetData sh, string cellRef)
            {
                int r, c;
                if (!OfficeFormat.TryParseCellRef(cellRef, out r, out c)) return 0.0;
                string txt = EvaluateCell(_wb, sh, r, c, _visiting);
                double d;
                if (OfficeFormat.TryParseNumber(txt, out d)) return d;
                return txt;
            }

            private List<string> ReadRawArgStrings()
            {
                List<string> args = new List<string>();
                int depth = 0;
                bool inStr = false;
                int argStart = _pos;
                while (_pos < _s.Length)
                {
                    char ch = _s[_pos];
                    if (ch == '"') inStr = !inStr;
                    else if (!inStr)
                    {
                        if (ch == '(') depth++;
                        else if (ch == ')')
                        {
                            if (depth == 0)
                            {
                                string tail = _s.Substring(argStart, _pos - argStart).Trim();
                                if (tail.Length > 0 || args.Count > 0) args.Add(tail);
                                _pos++;
                                return args;
                            }
                            depth--;
                        }
                        else if ((ch == ',' || ch == ';') && depth == 0)
                        {
                            args.Add(_s.Substring(argStart, _pos - argStart).Trim());
                            argStart = _pos + 1;
                        }
                    }
                    _pos++;
                }
                string rem = _s.Substring(argStart).Trim();
                if (rem.Length > 0) args.Add(rem);
                return args;
            }

            private void CollectValues(string arg, List<object> outVals)
            {
                if (string.IsNullOrWhiteSpace(arg)) return;
                // Check for range like A1:B10 or Sheet2!A1:B10
                string trimmed = arg.Trim();
                int colon = trimmed.IndexOf(':');
                if (colon > 0 && trimmed.IndexOf('(') < 0 && trimmed.IndexOf('"') < 0)
                {
                    SheetData target = _sh;
                    string leftPart = trimmed.Substring(0, colon).Trim();
                    string rightPart = trimmed.Substring(colon + 1).Trim();
                    int bang = leftPart.IndexOf('!');
                    if (bang > 0)
                    {
                        target = _wb.FindSheet(leftPart.Substring(0, bang)) ?? _sh;
                        leftPart = leftPart.Substring(bang + 1).Trim();
                    }
                    int r1, c1, r2, c2;
                    if (OfficeFormat.TryParseCellRef(leftPart, out r1, out c1) &&
                        OfficeFormat.TryParseCellRef(rightPart, out r2, out c2))
                    {
                        int rMin = Math.Min(r1, r2), rMax = Math.Max(r1, r2);
                        int cMin = Math.Min(c1, c2), cMax = Math.Max(c1, c2);
                        // Guard against huge full-column references (e.g. A1:A1048576)
                        if (rMax > target.MaxRow + 10) rMax = Math.Max(rMin, target.MaxRow);
                        if (cMax > target.MaxCol + 10) cMax = Math.Max(cMin, target.MaxCol);
                        if ((long)(rMax - rMin + 1) * (cMax - cMin + 1) > 100000)
                            throw new FormatException("Το εύρος του τύπου είναι πολύ μεγάλο.");
                        for (int r = rMin; r <= rMax; r++)
                        {
                            for (int c = cMin; c <= cMax; c++)
                            {
                                string txt = EvaluateCell(_wb, target, r, c, _visiting);
                                if (string.IsNullOrEmpty(txt)) continue;
                                double d;
                                if (OfficeFormat.TryParseNumber(txt, out d)) outVals.Add(d);
                                else outVals.Add(txt);
                            }
                        }
                        return;
                    }
                }
                Parser sub = new Parser(_wb, _sh, trimmed, _visiting);
                outVals.Add(sub.ParseComparison());
            }

            private object EvalSub(string expr)
            {
                if (string.IsNullOrWhiteSpace(expr)) return "";
                Parser sub = new Parser(_wb, _sh, expr, _visiting);
                return sub.ParseComparison();
            }

            private object EvalFunction(string fn)
            {
                List<string> args = ReadRawArgStrings();
                if (fn == "TODAY") return DateTime.Today.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);
                if (fn == "NOW") return DateTime.Now.ToString("dd/MM/yyyy HH:mm", CultureInfo.InvariantCulture);

                if (fn == "IF")
                {
                    if (args.Count < 2) return "";
                    bool cond = IsTruthy(EvalSub(args[0]));
                    if (cond) return EvalSub(args[1]);
                    return args.Count >= 3 ? EvalSub(args[2]) : (object)false;
                }
                if (fn == "ROUND")
                {
                    double x = args.Count > 0 ? ToDouble(EvalSub(args[0])) : 0;
                    int d = args.Count > 1 ? (int)Math.Round(ToDouble(EvalSub(args[1]))) : 0;
                    return Math.Round(x, Math.Max(0, Math.Min(15, d)), MidpointRounding.AwayFromZero);
                }
                if (fn == "ABS") return Math.Abs(args.Count > 0 ? ToDouble(EvalSub(args[0])) : 0);
                if (fn == "INT") return Math.Floor(args.Count > 0 ? ToDouble(EvalSub(args[0])) : 0);
                if (fn == "SQRT") return Math.Sqrt(Math.Max(0, args.Count > 0 ? ToDouble(EvalSub(args[0])) : 0));
                if (fn == "POWER") return Math.Pow(args.Count > 0 ? ToDouble(EvalSub(args[0])) : 0, args.Count > 1 ? ToDouble(EvalSub(args[1])) : 1);
                if (fn == "LEN") return (double)(args.Count > 0 ? ValueToString(EvalSub(args[0])).Length : 0);
                if (fn == "UPPER") return args.Count > 0 ? ValueToString(EvalSub(args[0])).ToUpper() : "";
                if (fn == "LOWER") return args.Count > 0 ? ValueToString(EvalSub(args[0])).ToLower() : "";
                if (fn == "TRIM") return args.Count > 0 ? ValueToString(EvalSub(args[0])).Trim() : "";

                if (fn == "COUNTIF" || fn == "SUMIF")
                {
                    if (args.Count < 2) return 0.0;
                    List<object> vals = new List<object>();
                    CollectValues(args[0], vals);
                    string crit = ValueToString(EvalSub(args[1])).Trim();
                    List<object> sumVals = (fn == "SUMIF" && args.Count >= 3) ? new List<object>() : vals;
                    if (fn == "SUMIF" && args.Count >= 3) CollectValues(args[2], sumVals);
                    double total = 0;
                    int count = 0;
                    for (int i = 0; i < vals.Count; i++)
                    {
                        if (MatchesCriteria(vals[i], crit))
                        {
                            count++;
                            if (i < sumVals.Count && sumVals[i] is double) total += (double)sumVals[i];
                        }
                    }
                    return fn == "COUNTIF" ? (double)count : total;
                }

                List<object> all = new List<object>();
                for (int i = 0; i < args.Count; i++) CollectValues(args[i], all);

                if (fn == "CONCAT" || fn == "CONCATENATE")
                {
                    StringBuilder sb = new StringBuilder();
                    for (int i = 0; i < all.Count; i++) sb.Append(ValueToString(all[i]));
                    return sb.ToString();
                }
                if (fn == "COUNTA")
                {
                    int n = 0;
                    for (int i = 0; i < all.Count; i++) if (!string.IsNullOrEmpty(ValueToString(all[i]))) n++;
                    return (double)n;
                }

                List<double> nums = new List<double>();
                for (int i = 0; i < all.Count; i++)
                {
                    if (all[i] is double) nums.Add((double)all[i]);
                }

                if (fn == "COUNT") return (double)nums.Count;
                if (fn == "SUM")
                {
                    double sum = 0;
                    for (int i = 0; i < nums.Count; i++) sum += nums[i];
                    return sum;
                }
                if (fn == "AVERAGE" || fn == "AVG")
                {
                    if (nums.Count == 0) return 0.0;
                    double sum = 0;
                    for (int i = 0; i < nums.Count; i++) sum += nums[i];
                    return sum / nums.Count;
                }
                if (fn == "MIN")
                {
                    if (nums.Count == 0) return 0.0;
                    double m = nums[0];
                    for (int i = 1; i < nums.Count; i++) if (nums[i] < m) m = nums[i];
                    return m;
                }
                if (fn == "MAX")
                {
                    if (nums.Count == 0) return 0.0;
                    double m = nums[0];
                    for (int i = 1; i < nums.Count; i++) if (nums[i] > m) m = nums[i];
                    return m;
                }
                return "#NAME?";
            }

            private static bool MatchesCriteria(object val, string crit)
            {
                if (string.IsNullOrEmpty(crit)) return false;
                string op = "=";
                string rhs = crit;
                if (crit.StartsWith(">=") || crit.StartsWith("<=") || crit.StartsWith("<>"))
                { op = crit.Substring(0, 2); rhs = crit.Substring(2); }
                else if (crit[0] == '>' || crit[0] == '<' || crit[0] == '=')
                { op = crit.Substring(0, 1); rhs = crit.Substring(1); }

                double dv, dr;
                if (TryAsNumber(val, out dv) && OfficeFormat.TryParseNumber(rhs, out dr))
                {
                    if (op == "=") return Math.Abs(dv - dr) < 1e-9;
                    if (op == "<>") return Math.Abs(dv - dr) >= 1e-9;
                    if (op == ">") return dv > dr;
                    if (op == ">=") return dv >= dr;
                    if (op == "<") return dv < dr;
                    if (op == "<=") return dv <= dr;
                }
                string sv = ValueToString(val);
                if (op == "=") return sv.Equals(rhs, StringComparison.OrdinalIgnoreCase);
                if (op == "<>") return !sv.Equals(rhs, StringComparison.OrdinalIgnoreCase);
                return false;
            }
        }
    }

    // ========================================================================
    // COMPACT OLE2 COMPOUND BINARY FILE READER (Legacy .DOC & .XLS — 0 DLLs)
    // ========================================================================
    internal sealed class Ole2Reader
    {
        private const uint ENDOFCHAIN = 0xFFFFFFFE;
        private const uint FREESECT = 0xFFFFFFFF;
        private readonly byte[] _data;
        private readonly int _secSize;
        private readonly int _miniSecSize;
        private readonly int _miniCutoff;
        private readonly uint[] _fat;
        private readonly uint[] _miniFat;
        private readonly byte[] _miniStream;
        private readonly Dictionary<string, DirEntry> _entries = new Dictionary<string, DirEntry>(StringComparer.OrdinalIgnoreCase);

        private sealed class DirEntry
        {
            public string Name;
            public byte ObjType;
            public uint StartSector;
            public long Size;
        }

        public static bool IsOle2(byte[] data)
        {
            return data != null && data.Length >= 512 &&
                data[0] == 0xD0 && data[1] == 0xCF && data[2] == 0x11 && data[3] == 0xE0 &&
                data[4] == 0xA1 && data[5] == 0xB1 && data[6] == 0x1A && data[7] == 0xE1;
        }

        public Ole2Reader(byte[] data)
        {
            _data = data;
            if (!IsOle2(data)) throw new InvalidDataException("Not an OLE2 file.");
            int secShift = BitConverter.ToUInt16(data, 30);
            int miniShift = BitConverter.ToUInt16(data, 32);
            _secSize = 1 << secShift;
            _miniSecSize = 1 << miniShift;
            uint dirStart = BitConverter.ToUInt32(data, 48);
            _miniCutoff = (int)BitConverter.ToUInt32(data, 56);
            uint miniFatStart = BitConverter.ToUInt32(data, 60);
            uint difatStart = BitConverter.ToUInt32(data, 68);
            uint difatCount = BitConverter.ToUInt32(data, 72);

            // 1. Collect FAT sector indices from header DIFAT (109 entries) + extra DIFAT chain
            List<uint> fatSectors = new List<uint>();
            for (int i = 0; i < 109; i++)
            {
                uint s = BitConverter.ToUInt32(data, 76 + i * 4);
                if (s != FREESECT && s != ENDOFCHAIN) fatSectors.Add(s);
            }
            uint curDifat = difatStart;
            int guard = 0;
            while (curDifat != ENDOFCHAIN && curDifat != FREESECT && guard++ < difatCount + 4)
            {
                int off = SectorOffset(curDifat);
                if (off < 0 || off + _secSize > data.Length) break;
                int perSec = _secSize / 4 - 1;
                for (int i = 0; i < perSec; i++)
                {
                    uint s = BitConverter.ToUInt32(data, off + i * 4);
                    if (s != FREESECT && s != ENDOFCHAIN) fatSectors.Add(s);
                }
                curDifat = BitConverter.ToUInt32(data, off + perSec * 4);
            }

            // 2. Build FAT table
            List<uint> fatList = new List<uint>(fatSectors.Count * (_secSize / 4));
            for (int i = 0; i < fatSectors.Count; i++)
            {
                int off = SectorOffset(fatSectors[i]);
                if (off < 0 || off + _secSize > data.Length) continue;
                for (int j = 0; j < _secSize; j += 4)
                    fatList.Add(BitConverter.ToUInt32(data, off + j));
            }
            _fat = fatList.ToArray();

            // 3. Read MiniFAT
            byte[] miniFatRaw = (miniFatStart != ENDOFCHAIN && miniFatStart != FREESECT) ? ReadChain(miniFatStart, -1) : new byte[0];
            _miniFat = new uint[miniFatRaw.Length / 4];
            for (int i = 0; i < _miniFat.Length; i++)
                _miniFat[i] = BitConverter.ToUInt32(miniFatRaw, i * 4);

            // 4. Read Directory entries
            byte[] dirBytes = ReadChain(dirStart, -1);
            DirEntry rootEntry = null;
            for (int off = 0; off + 128 <= dirBytes.Length; off += 128)
            {
                int nameLen = BitConverter.ToUInt16(dirBytes, off + 64);
                if (nameLen < 2 || nameLen > 64) continue;
                byte objType = dirBytes[off + 66];
                if (objType == 0) continue;
                string name = Encoding.Unicode.GetString(dirBytes, off, nameLen - 2).TrimEnd('\0');
                DirEntry de = new DirEntry();
                de.Name = name;
                de.ObjType = objType;
                de.StartSector = BitConverter.ToUInt32(dirBytes, off + 116);
                uint szLow = BitConverter.ToUInt32(dirBytes, off + 120);
                uint szHigh = (_secSize >= 4096) ? BitConverter.ToUInt32(dirBytes, off + 124) : 0;
                de.Size = ((long)szHigh << 32) | szLow;
                if (objType == 5) rootEntry = de;
                else if (objType == 2 && !_entries.ContainsKey(name)) _entries[name] = de;
            }

            if (rootEntry != null && rootEntry.StartSector != ENDOFCHAIN && rootEntry.StartSector != FREESECT && rootEntry.Size > 0)
                _miniStream = ReadChain(rootEntry.StartSector, rootEntry.Size);
            else
                _miniStream = new byte[0];
        }

        private int SectorOffset(uint sec) { return (int)((sec + 1) * _secSize); }

        private byte[] ReadChain(uint startSec, long expectedLen)
        {
            using (MemoryStream ms = new MemoryStream())
            {
                uint cur = startSec;
                int guard = 0;
                while (cur != ENDOFCHAIN && cur != FREESECT && cur < _fat.Length && guard++ < _fat.Length + 2)
                {
                    int off = SectorOffset(cur);
                    if (off < 0 || off + _secSize > _data.Length) break;
                    ms.Write(_data, off, _secSize);
                    if (expectedLen >= 0 && ms.Length >= expectedLen) break;
                    cur = _fat[cur];
                }
                byte[] buf = ms.ToArray();
                if (expectedLen >= 0 && buf.Length > expectedLen)
                {
                    byte[] trimmed = new byte[expectedLen];
                    Buffer.BlockCopy(buf, 0, trimmed, 0, (int)expectedLen);
                    return trimmed;
                }
                return buf;
            }
        }

        private byte[] ReadMiniChain(uint startSec, long expectedLen)
        {
            using (MemoryStream ms = new MemoryStream())
            {
                uint cur = startSec;
                int guard = 0;
                while (cur != ENDOFCHAIN && cur != FREESECT && cur < _miniFat.Length && guard++ < _miniFat.Length + 2)
                {
                    int off = (int)(cur * _miniSecSize);
                    if (off < 0 || off + _miniSecSize > _miniStream.Length) break;
                    ms.Write(_miniStream, off, _miniSecSize);
                    if (expectedLen >= 0 && ms.Length >= expectedLen) break;
                    cur = _miniFat[cur];
                }
                byte[] buf = ms.ToArray();
                if (expectedLen >= 0 && buf.Length > expectedLen)
                {
                    byte[] trimmed = new byte[expectedLen];
                    Buffer.BlockCopy(buf, 0, trimmed, 0, (int)expectedLen);
                    return trimmed;
                }
                return buf;
            }
        }

        public byte[] GetStream(string name)
        {
            DirEntry de;
            if (!_entries.TryGetValue(name, out de)) return null;
            if (de.Size <= 0 || de.StartSector == ENDOFCHAIN || de.StartSector == FREESECT) return new byte[0];
            if (de.Size < _miniCutoff && _miniStream.Length > 0)
                return ReadMiniChain(de.StartSector, de.Size);
            return ReadChain(de.StartSector, de.Size);
        }
    }

    // ========================================================================
    // WORD ENGINE (.DOCX R/W · .RTF R/W · .ODT R/W · .DOC OLE2 READ)
    // ========================================================================
    internal static class WordEngine
    {
        private const string W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        private sealed class StyledRun
        {
            public string Text;
            public bool Bold;
            public bool Italic;
            public bool Underline;
            public bool Strike;
            public string FontName;
            public float FontSize;
            public Color? ForeColor;
        }

        private sealed class StyledPara
        {
            public HorizontalAlignment Align = HorizontalAlignment.Left;
            public bool IsBullet = false;
            public readonly List<StyledRun> Runs = new List<StyledRun>();
        }

        public static void LoadIntoRichTextBox(string path, RichTextBox rtb, Color defaultFg, string defaultFont, float defaultSize)
        {
            rtb.Clear();
            rtb.ForeColor = defaultFg;
            rtb.Font = new Font(defaultFont, defaultSize);

            if (!File.Exists(path)) return;
            string ext = Path.GetExtension(path).ToLowerInvariant();
            byte[] bytes = OfficeFormat.ReadOfficeBytes(path);

            // Detect real format by magic bytes too (e.g. an RTF file renamed to .doc!)
            if (ext == ".rtf" || (bytes.Length >= 5 && bytes[0] == '{' && bytes[1] == '\\' && bytes[2] == 'r' && bytes[3] == 't' && bytes[4] == 'f'))
            {
                string raw = Encoding.ASCII.GetString(bytes);
                if (raw.IndexOf(@"\object", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    raw.IndexOf(@"\objdata", StringComparison.OrdinalIgnoreCase) >= 0)
                    throw new InvalidDataException("Ενσωματωμένα αντικείμενα RTF δεν υποστηρίζονται.");
                using (MemoryStream ms = new MemoryStream(bytes))
                    rtb.LoadFile(ms, RichTextBoxStreamType.RichText);
                AdaptBlackTextForDarkTheme(rtb, defaultFg);
                rtb.Select(0, 0);
                return;
            }

            if (ext == ".docx" || (bytes.Length >= 4 && bytes[0] == 0x50 && bytes[1] == 0x4B && ext != ".odt"))
            {
                List<StyledPara> paras = ParseDocx(bytes, defaultFont, defaultSize);
                PopulateRichTextBox(rtb, paras, defaultFg, defaultFont, defaultSize);
                return;
            }

            if (ext == ".odt")
            {
                List<StyledPara> paras = ParseOdt(bytes, defaultFont, defaultSize);
                PopulateRichTextBox(rtb, paras, defaultFg, defaultFont, defaultSize);
                return;
            }

            if (ext == ".doc")
            {
                string extracted = ExtractLegacyDocText(bytes);
                rtb.Text = TextUtils.NormalizeToCrlf(extracted);
                rtb.Select(0, 0);
                return;
            }

            // Fallback: plain text
            string enc, eol;
            rtb.Text = TextUtils.DecodeBytes(bytes, out enc, out eol);
            rtb.Select(0, 0);
        }

        public static void AdaptBlackTextForDarkTheme(RichTextBox rtb, Color defaultFg)
        {
            // Remap pure/near-black runs when canvas is dark, or near-white runs when canvas is light
            bool isDarkCanvas = rtb.BackColor.GetBrightness() < 0.5f;
            int len = rtb.TextLength;
            if (len == 0) return;

            int savedStart = rtb.SelectionStart, savedLen = rtb.SelectionLength;
            int i = 0;
            while (i < len)
            {
                int chunk = Math.Min(64, len - i);
                rtb.Select(i, chunk);
                Color c = rtb.SelectionColor;
                if (!c.IsEmpty)
                {
                    bool needsSwap = isDarkCanvas
                        ? (c.R < 35 && c.G < 35 && c.B < 35)
                        : (c.R > 220 && c.G > 220 && c.B > 220);
                    if (needsSwap) rtb.SelectionColor = defaultFg;
                    i += chunk;
                }
                else
                {
                    // Mixed colors inside chunk -> walk char by char in this small span
                    int end = i + chunk;
                    for (int k = i; k < end; k++)
                    {
                        rtb.Select(k, 1);
                        Color ck = rtb.SelectionColor;
                        bool swap = isDarkCanvas
                            ? (ck.R < 35 && ck.G < 35 && ck.B < 35)
                            : (ck.R > 220 && ck.G > 220 && ck.B > 220);
                        if (swap) rtb.SelectionColor = defaultFg;
                    }
                    i = end;
                }
            }
            rtb.Select(savedStart, savedLen);
        }

        private static void PopulateRichTextBox(RichTextBox rtb, List<StyledPara> paras, Color defaultFg, string defaultFont, float defaultSize)
        {
            bool darkCanvas = rtb.BackColor.GetBrightness() < 0.5f;
            rtb.SuspendLayout();
            try
            {
                rtb.Clear();
                for (int p = 0; p < paras.Count; p++)
                {
                    StyledPara para = paras[p];
                    int paraStart = rtb.TextLength;
                    rtb.Select(paraStart, 0);
                    rtb.SelectionAlignment = para.Align;
                    rtb.SelectionBullet = para.IsBullet;

                    for (int r = 0; r < para.Runs.Count; r++)
                    {
                        StyledRun run = para.Runs[r];
                        if (string.IsNullOrEmpty(run.Text)) continue;
                        FontStyle fs = FontStyle.Regular;
                        if (run.Bold) fs |= FontStyle.Bold;
                        if (run.Italic) fs |= FontStyle.Italic;
                        if (run.Underline) fs |= FontStyle.Underline;
                        if (run.Strike) fs |= FontStyle.Strikeout;

                        string fn = string.IsNullOrEmpty(run.FontName) ? defaultFont : run.FontName;
                        float fz = run.FontSize > 4f ? run.FontSize : defaultSize;
                        Color fg = defaultFg;
                        if (run.ForeColor.HasValue)
                        {
                            Color c = run.ForeColor.Value;
                            bool isAutoBlack = (c.R < 30 && c.G < 30 && c.B < 30);
                            if (!(darkCanvas && isAutoBlack)) fg = c;
                        }

                        rtb.Select(rtb.TextLength, 0);
                        try { rtb.SelectionFont = new Font(fn, fz, fs); }
                        catch { rtb.SelectionFont = new Font(defaultFont, fz, fs); }
                        rtb.SelectionColor = fg;
                        rtb.AppendText(run.Text);
                    }

                    if (p < paras.Count - 1)
                    {
                        rtb.Select(rtb.TextLength, 0);
                        rtb.AppendText("\n");
                    }
                }
                rtb.Select(0, 0);
            }
            finally
            {
                rtb.ResumeLayout();
            }
        }

        private static List<StyledPara> ParseDocx(byte[] bytes, string defaultFont, float defaultSize)
        {
            List<StyledPara> paras = new List<StyledPara>();
            using (MemoryStream ms = new MemoryStream(bytes, false))
            using (ZipArchive za = new ZipArchive(ms, ZipArchiveMode.Read))
            {
                OfficeFormat.CheckContainer(za);
                ZipArchiveEntry docEntry = za.GetEntry("word/document.xml");
                if (docEntry == null) throw new InvalidDataException("Μη έγκυρο αρχείο .DOCX (λείπει το word/document.xml).");

                XmlDocument doc = OfficeFormat.ReadXml(docEntry);

                XmlNamespaceManager nsm = new XmlNamespaceManager(doc.NameTable);
                nsm.AddNamespace("w", W_NS);

                XmlNode body = doc.SelectSingleNode("/w:document/w:body", nsm);
                if (body == null) return paras;

                for (int i = 0; i < body.ChildNodes.Count; i++)
                {
                    XmlNode child = body.ChildNodes[i];
                    if (child.LocalName == "p")
                    {
                        paras.Add(ParseDocxParagraph(child, nsm, defaultFont, defaultSize));
                    }
                    else if (child.LocalName == "tbl")
                    {
                        // Render Word table rows cleanly as tab-separated paragraphs
                        XmlNodeList rows = child.SelectNodes("w:tr", nsm);
                        for (int r = 0; r < rows.Count; r++)
                        {
                            StyledPara tp = new StyledPara();
                            XmlNodeList cells = rows[r].SelectNodes("w:tc", nsm);
                            for (int c = 0; c < cells.Count; c++)
                            {
                                if (c > 0) tp.Runs.Add(new StyledRun { Text = "\t│  ", FontName = defaultFont, FontSize = defaultSize });
                                XmlNodeList cParas = cells[c].SelectNodes("w:p", nsm);
                                for (int cp = 0; cp < cParas.Count; cp++)
                                {
                                    if (cp > 0) tp.Runs.Add(new StyledRun { Text = " ", FontName = defaultFont, FontSize = defaultSize });
                                    StyledPara parsed = ParseDocxParagraph(cParas[cp], nsm, defaultFont, defaultSize);
                                    for (int k = 0; k < parsed.Runs.Count; k++) tp.Runs.Add(parsed.Runs[k]);
                                }
                            }
                            paras.Add(tp);
                        }
                    }
                }
            }
            return paras;
        }

        private static StyledPara ParseDocxParagraph(XmlNode pNode, XmlNamespaceManager nsm, string defaultFont, float defaultSize)
        {
            StyledPara sp = new StyledPara();
            bool paraBold = false;
            float paraSize = defaultSize;

            XmlNode pPr = pNode.SelectSingleNode("w:pPr", nsm);
            if (pPr != null)
            {
                XmlNode jc = pPr.SelectSingleNode("w:jc", nsm);
                if (jc != null && jc.Attributes["w:val"] != null)
                {
                    string v = jc.Attributes["w:val"].Value.ToLowerInvariant();
                    if (v == "center") sp.Align = HorizontalAlignment.Center;
                    else if (v == "right") sp.Align = HorizontalAlignment.Right;
                }
                if (pPr.SelectSingleNode("w:numPr", nsm) != null) sp.IsBullet = true;

                XmlNode pStyle = pPr.SelectSingleNode("w:pStyle", nsm);
                if (pStyle != null && pStyle.Attributes["w:val"] != null)
                {
                    string st = pStyle.Attributes["w:val"].Value.ToLowerInvariant();
                    if (st.Contains("heading1") || st == "title" || st == "1") { paraBold = true; paraSize = 18f; }
                    else if (st.Contains("heading2") || st == "subtitle" || st == "2") { paraBold = true; paraSize = 14.5f; }
                    else if (st.Contains("heading3") || st == "3") { paraBold = true; paraSize = 12.5f; }
                    else if (st.Contains("list")) { sp.IsBullet = true; }
                }
            }

            XmlNodeList children = pNode.ChildNodes;
            for (int i = 0; i < children.Count; i++)
            {
                XmlNode n = children[i];
                if (n.LocalName == "r")
                {
                    AppendDocxRun(n, nsm, sp, paraBold, defaultFont, paraSize);
                }
                else if (n.LocalName == "hyperlink")
                {
                    XmlNodeList hRuns = n.SelectNodes("w:r", nsm);
                    for (int h = 0; h < hRuns.Count; h++)
                        AppendDocxRun(hRuns[h], nsm, sp, paraBold, defaultFont, paraSize);
                }
            }
            return sp;
        }

        private static void AppendDocxRun(XmlNode rNode, XmlNamespaceManager nsm, StyledPara sp, bool inheritBold, string defaultFont, float inheritSize)
        {
            StringBuilder txt = new StringBuilder();
            for (int i = 0; i < rNode.ChildNodes.Count; i++)
            {
                XmlNode c = rNode.ChildNodes[i];
                if (c.LocalName == "t") txt.Append(c.InnerText);
                else if (c.LocalName == "tab") txt.Append('\t');
                else if (c.LocalName == "br" || c.LocalName == "cr") txt.Append('\n');
            }
            if (txt.Length == 0) return;

            StyledRun sr = new StyledRun();
            sr.Text = txt.ToString();
            sr.Bold = inheritBold;
            sr.FontName = defaultFont;
            sr.FontSize = inheritSize;

            XmlNode rPr = rNode.SelectSingleNode("w:rPr", nsm);
            if (rPr != null)
            {
                XmlNode b = rPr.SelectSingleNode("w:b", nsm);
                if (b != null) sr.Bold = IsXmlToggleOn(b);
                XmlNode it = rPr.SelectSingleNode("w:i", nsm);
                if (it != null) sr.Italic = IsXmlToggleOn(it);
                XmlNode u = rPr.SelectSingleNode("w:u", nsm);
                if (u != null)
                {
                    string uv = u.Attributes["w:val"] != null ? u.Attributes["w:val"].Value : "single";
                    sr.Underline = !uv.Equals("none", StringComparison.OrdinalIgnoreCase);
                }
                XmlNode st = rPr.SelectSingleNode("w:strike", nsm);
                if (st != null) sr.Strike = IsXmlToggleOn(st);

                XmlNode sz = rPr.SelectSingleNode("w:sz", nsm);
                if (sz != null && sz.Attributes["w:val"] != null)
                {
                    int halfPts;
                    if (int.TryParse(sz.Attributes["w:val"].Value, out halfPts) && halfPts >= 10 && halfPts <= 144)
                        sr.FontSize = halfPts / 2f;
                }

                XmlNode rf = rPr.SelectSingleNode("w:rFonts", nsm);
                if (rf != null)
                {
                    XmlAttribute fa = rf.Attributes["w:ascii"] ?? rf.Attributes["w:hAnsi"];
                    if (fa != null && !string.IsNullOrWhiteSpace(fa.Value)) sr.FontName = fa.Value;
                }

                XmlNode col = rPr.SelectSingleNode("w:color", nsm);
                if (col != null && col.Attributes["w:val"] != null)
                {
                    string hex = col.Attributes["w:val"].Value.Trim();
                    if (hex.Length == 6 && !hex.Equals("auto", StringComparison.OrdinalIgnoreCase))
                    {
                        int rgb;
                        if (int.TryParse(hex, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out rgb))
                            sr.ForeColor = Color.FromArgb((rgb >> 16) & 0xFF, (rgb >> 8) & 0xFF, rgb & 0xFF);
                    }
                }
            }
            sp.Runs.Add(sr);
        }

        private static bool IsXmlToggleOn(XmlNode n)
        {
            XmlAttribute a = n.Attributes["w:val"];
            if (a == null) return true;
            string v = a.Value.Trim().ToLowerInvariant();
            return v != "0" && v != "false";
        }

        private static List<StyledPara> ParseOdt(byte[] bytes, string defaultFont, float defaultSize)
        {
            List<StyledPara> paras = new List<StyledPara>();
            using (MemoryStream ms = new MemoryStream(bytes, false))
            using (ZipArchive za = new ZipArchive(ms, ZipArchiveMode.Read))
            {
                OfficeFormat.CheckContainer(za);
                ZipArchiveEntry content = za.GetEntry("content.xml");
                if (content == null) throw new InvalidDataException("Μη έγκυρο αρχείο .ODT (λείπει το content.xml).");

                XmlDocument doc = OfficeFormat.ReadXml(content);

                // Collect basic bold/italic/underline styles from automatic-styles
                Dictionary<string, FontStyle> styles = new Dictionary<string, FontStyle>(StringComparer.Ordinal);
                XmlNodeList styleNodes = doc.GetElementsByTagName("style", "urn:oasis:names:tc:opendocument:xmlns:style:1.0");
                for (int i = 0; i < styleNodes.Count; i++)
                {
                    XmlAttribute nameAttr = styleNodes[i].Attributes["style:name"];
                    if (nameAttr == null) continue;
                    FontStyle fs = FontStyle.Regular;
                    for (int k = 0; k < styleNodes[i].ChildNodes.Count; k++)
                    {
                        XmlNode prop = styleNodes[i].ChildNodes[k];
                        if (prop.LocalName != "text-properties") continue;
                        if (prop.Attributes["fo:font-weight"] != null && prop.Attributes["fo:font-weight"].Value == "bold") fs |= FontStyle.Bold;
                        if (prop.Attributes["fo:font-style"] != null && prop.Attributes["fo:font-style"].Value == "italic") fs |= FontStyle.Italic;
                        if (prop.Attributes["style:text-underline-style"] != null && prop.Attributes["style:text-underline-style"].Value != "none") fs |= FontStyle.Underline;
                    }
                    styles[nameAttr.Value] = fs;
                }

                XmlNodeList bodies = doc.GetElementsByTagName("text", "urn:oasis:names:tc:opendocument:xmlns:office:1.0");
                if (bodies.Count == 0) return paras;
                WalkOdtNode(bodies[0], paras, styles, defaultFont, defaultSize, false);
            }
            return paras;
        }

        private static void WalkOdtNode(XmlNode node, List<StyledPara> paras, Dictionary<string, FontStyle> styles, string defaultFont, float defaultSize, bool inList)
        {
            for (int i = 0; i < node.ChildNodes.Count; i++)
            {
                XmlNode ch = node.ChildNodes[i];
                if (ch.LocalName == "h" || ch.LocalName == "p")
                {
                    StyledPara sp = new StyledPara();
                    sp.IsBullet = inList;
                    bool isHeading = (ch.LocalName == "h");
                    float sz = isHeading ? 15f : defaultSize;
                    FontStyle baseFs = isHeading ? FontStyle.Bold : FontStyle.Regular;
                    XmlAttribute sa = ch.Attributes["text:style-name"];
                    FontStyle mapped;
                    if (sa != null && styles.TryGetValue(sa.Value, out mapped)) baseFs |= mapped;
                    CollectOdtInline(ch, sp, styles, baseFs, defaultFont, sz);
                    paras.Add(sp);
                }
                else if (ch.LocalName == "list" || ch.LocalName == "list-item")
                {
                    WalkOdtNode(ch, paras, styles, defaultFont, defaultSize, true);
                }
                else if (ch.LocalName == "table" || ch.LocalName == "table-row" || ch.LocalName == "table-cell" || ch.LocalName == "section")
                {
                    WalkOdtNode(ch, paras, styles, defaultFont, defaultSize, inList);
                }
            }
        }

        private static void CollectOdtInline(XmlNode node, StyledPara sp, Dictionary<string, FontStyle> styles, FontStyle curFs, string defaultFont, float sz)
        {
            for (int i = 0; i < node.ChildNodes.Count; i++)
            {
                XmlNode c = node.ChildNodes[i];
                if (c.NodeType == XmlNodeType.Text || c.NodeType == XmlNodeType.SignificantWhitespace)
                {
                    sp.Runs.Add(new StyledRun
                    {
                        Text = c.Value,
                        Bold = (curFs & FontStyle.Bold) != 0,
                        Italic = (curFs & FontStyle.Italic) != 0,
                        Underline = (curFs & FontStyle.Underline) != 0,
                        FontName = defaultFont,
                        FontSize = sz
                    });
                }
                else if (c.LocalName == "s")
                {
                    int cnt = 1;
                    if (c.Attributes["text:c"] != null) int.TryParse(c.Attributes["text:c"].Value, out cnt);
                    sp.Runs.Add(new StyledRun { Text = new string(' ', Math.Max(1, Math.Min(32, cnt))), FontName = defaultFont, FontSize = sz });
                }
                else if (c.LocalName == "tab")
                {
                    sp.Runs.Add(new StyledRun { Text = "\t", FontName = defaultFont, FontSize = sz });
                }
                else if (c.LocalName == "line-break")
                {
                    sp.Runs.Add(new StyledRun { Text = "\n", FontName = defaultFont, FontSize = sz });
                }
                else
                {
                    FontStyle nextFs = curFs;
                    XmlAttribute sa = c.Attributes != null ? c.Attributes["text:style-name"] : null;
                    FontStyle mapped;
                    if (sa != null && styles.TryGetValue(sa.Value, out mapped)) nextFs |= mapped;
                    CollectOdtInline(c, sp, styles, nextFs, defaultFont, sz);
                }
            }
        }

        // Pure C# Legacy Word 97-2003 (.doc) text extraction via OLE2 WordDocument FIB + Piece Table (CLX)
        private static string ExtractLegacyDocText(byte[] bytes)
        {
            if (!Ole2Reader.IsOle2(bytes))
                return Encoding.UTF8.GetString(bytes);

            Ole2Reader ole = new Ole2Reader(bytes);
            byte[] wordDoc = ole.GetStream("WordDocument");
            if (wordDoc == null || wordDoc.Length < 0x200)
                throw new InvalidDataException("Μη υποστηριζόμενο ή κρυπτογραφημένο αρχείο .DOC.");

            ushort flags = BitConverter.ToUInt16(wordDoc, 0x0A);
            bool isEncrypted = (flags & 0x0100) != 0;
            if (isEncrypted)
                throw new InvalidDataException("Το αρχείο .DOC προστατεύεται με κωδικό πρόσβασης.");

            string tableName = ((flags & 0x0200) != 0) ? "1Table" : "0Table";
            byte[] tableStream = ole.GetStream(tableName);

            // Try Piece Table (CLX) for exact clean Greek/Unicode text!
            if (tableStream != null && wordDoc.Length >= 0x1AE)
            {
                uint fcClx = BitConverter.ToUInt32(wordDoc, 0x01A2);
                uint lcbClx = BitConverter.ToUInt32(wordDoc, 0x01A6);
                if (fcClx < (uint)tableStream.Length && lcbClx > 0 && fcClx + lcbClx <= (uint)tableStream.Length)
                {
                    string clxText = ParseDocPieceTable(wordDoc, tableStream, (int)fcClx, (int)lcbClx);
                    if (!string.IsNullOrEmpty(clxText)) return CleanLegacyDocChars(clxText);
                }
            }

            // Fallback: scan WordDocument stream for readable UTF-16LE / CP1253 text runs
            int ccpText = (wordDoc.Length >= 0x50) ? BitConverter.ToInt32(wordDoc, 0x4C) : 0;
            int fcMin = BitConverter.ToInt32(wordDoc, 0x18);
            if (fcMin > 0 && ccpText > 0 && fcMin + ccpText <= wordDoc.Length)
            {
                Encoding enc1253;
                try { enc1253 = Encoding.GetEncoding(1253); } catch { enc1253 = Encoding.Default; }
                return CleanLegacyDocChars(enc1253.GetString(wordDoc, fcMin, Math.Min(ccpText, wordDoc.Length - fcMin)));
            }
            return "";
        }

        private static string ParseDocPieceTable(byte[] wordDoc, byte[] table, int clxOff, int clxLen)
        {
            int pos = clxOff;
            int end = clxOff + clxLen;
            // Skip Prc blocks (clxt == 1) until Pcdt (clxt == 2)
            while (pos < end && table[pos] == 1)
            {
                if (pos + 3 > end) return null;
                short cbGrpprl = BitConverter.ToInt16(table, pos + 1);
                pos += 3 + Math.Max(0, (int)cbGrpprl);
            }
            if (pos + 5 > end || table[pos] != 2) return null;
            int lcb = BitConverter.ToInt32(table, pos + 1);
            pos += 5;
            if (lcb < 12 || pos + lcb > end) return null;

            int nPieces = (lcb - 4) / 12;
            if (nPieces <= 0) return null;

            Encoding encAnsi;
            try { encAnsi = Encoding.GetEncoding(1253); } catch { encAnsi = Encoding.Default; }

            StringBuilder sb = new StringBuilder();
            int pcdBase = pos + (nPieces + 1) * 4;
            for (int i = 0; i < nPieces; i++)
            {
                uint cpStart = BitConverter.ToUInt32(table, pos + i * 4);
                uint cpEnd = BitConverter.ToUInt32(table, pos + (i + 1) * 4);
                if (cpEnd <= cpStart) continue;
                int charCount = (int)(cpEnd - cpStart);
                int pcdOff = pcdBase + i * 8;
                if (pcdOff + 8 > end) break;

                uint fcRaw = BitConverter.ToUInt32(table, pcdOff + 2);
                bool compressed = (fcRaw & 0x40000000) != 0;
                int byteOffset = compressed ? (int)((fcRaw & 0x3FFFFFFF) / 2) : (int)(fcRaw & 0x3FFFFFFF);
                int byteCount = compressed ? charCount : (charCount * 2);
                if (byteOffset < 0 || byteOffset + byteCount > wordDoc.Length) continue;

                if (compressed)
                    sb.Append(encAnsi.GetString(wordDoc, byteOffset, byteCount));
                else
                    sb.Append(Encoding.Unicode.GetString(wordDoc, byteOffset, byteCount));
            }
            return sb.ToString();
        }

        private static string CleanLegacyDocChars(string raw)
        {
            StringBuilder sb = new StringBuilder(raw.Length);
            bool inFieldCode = false;
            for (int i = 0; i < raw.Length; i++)
            {
                char ch = raw[i];
                if (ch == '\u0013') { inFieldCode = true; continue; }
                if (ch == '\u0014') { inFieldCode = false; continue; }
                if (ch == '\u0015') { inFieldCode = false; continue; }
                if (inFieldCode) continue;
                if (ch == '\r' || ch == '\u000B' || ch == '\u000C') sb.Append("\r\n");
                else if (ch == '\u0007') sb.Append('\t');
                else if (ch == '\t' || ch >= ' ') sb.Append(ch);
            }
            return sb.ToString();
        }

        public static void SaveFromRichTextBox(string path, RichTextBox rtb, Color defaultFg)
        {
            string ext = Path.GetExtension(path).ToLowerInvariant();
            string full = Path.GetFullPath(path);
            string dir = Path.GetDirectoryName(full);
            if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);

            if (ext == ".rtf")
            {
                // Save RTF with dark-canvas default text restored to black so MS Word reads it cleanly on white paper
                bool isDark = rtb.BackColor.GetBrightness() < 0.5f;
                if (!isDark)
                {
                    OfficeFormat.SaveAtomically(full, tmp => rtb.SaveFile(tmp, RichTextBoxStreamType.RichText));
                    return;
                }
                using (RichTextBox clone = new RichTextBox())
                {
                    clone.BackColor = Color.White;
                    clone.ForeColor = Color.Black;
                    clone.Rtf = rtb.Rtf;
                    AdaptBlackTextForDarkTheme(clone, Color.Black);
                    OfficeFormat.SaveAtomically(full, tmp => clone.SaveFile(tmp, RichTextBoxStreamType.RichText));
                }
                return;
            }

            if (ext == ".txt" || ext == ".md")
            {
                OfficeFormat.SaveAtomically(full, tmp => File.WriteAllText(tmp, TextUtils.NormalizeToCrlf(rtb.Text), new UTF8Encoding(false)));
                return;
            }

            if (ext != ".odt" && ext != ".docx")
                throw new IOException("Επίλεξε επέκταση .docx, .rtf, .odt ή .txt.");
            List<StyledPara> paras = ExtractStyledParagraphs(rtb, defaultFg);
            OfficeFormat.SaveAtomically(full, delegate(string tmp)
            {
                if (ext == ".odt") WriteOdt(tmp, paras);
                else WriteDocx(tmp, paras);
            });
        }

        private static List<StyledPara> ExtractStyledParagraphs(RichTextBox rtb, Color defaultFg)
        {
            List<StyledPara> paras = new List<StyledPara>();
            string text = rtb.Text ?? "";
            int len = text.Length;
            int savedStart = rtb.SelectionStart, savedLen = rtb.SelectionLength;
            rtb.SuspendLayout();
            try
            {
                int pos = 0;
                while (pos <= len)
                {
                    int nl = text.IndexOf('\n', pos);
                    int lineEnd = nl >= 0 ? nl : len;

                    StyledPara sp = new StyledPara();
                    rtb.Select(pos, 0);
                    sp.Align = rtb.SelectionAlignment;
                    sp.IsBullet = rtb.SelectionBullet;

                    StyledRun cur = null;
                    for (int i = pos; i < lineEnd; i++)
                    {
                        char ch = text[i];
                        if (ch == '\r') continue;
                        rtb.Select(i, 1);
                        Font f = rtb.SelectionFont ?? rtb.Font;
                        Color c = rtb.SelectionColor;
                        Color? savedColor = null;
                        if (!c.IsEmpty && !ColorsClose(c, defaultFg) && !(c.R < 20 && c.G < 20 && c.B < 20))
                            savedColor = c;

                        bool bold = f.Bold, italic = f.Italic, under = f.Underline, strike = f.Strikeout;
                        string fn = f.FontFamily.Name;
                        float fz = (float)Math.Round(f.Size * 2f) / 2f;

                        if (cur != null && cur.Bold == bold && cur.Italic == italic && cur.Underline == under &&
                            cur.Strike == strike && cur.FontName == fn && Math.Abs(cur.FontSize - fz) < 0.1f &&
                            Nullable.Equals(cur.ForeColor, savedColor))
                        {
                            cur.Text += ch;
                        }
                        else
                        {
                            cur = new StyledRun
                            {
                                Text = ch.ToString(),
                                Bold = bold,
                                Italic = italic,
                                Underline = under,
                                Strike = strike,
                                FontName = fn,
                                FontSize = fz,
                                ForeColor = savedColor
                            };
                            sp.Runs.Add(cur);
                        }
                    }
                    paras.Add(sp);
                    if (nl < 0) break;
                    pos = nl + 1;
                }
            }
            finally
            {
                rtb.Select(savedStart, savedLen);
                rtb.ResumeLayout();
            }
            return paras;
        }

        private static bool ColorsClose(Color a, Color b)
        {
            return Math.Abs(a.R - b.R) < 8 && Math.Abs(a.G - b.G) < 8 && Math.Abs(a.B - b.B) < 8;
        }

        private static void WriteZipText(ZipArchive za, string entryName, string content, CompressionLevel level)
        {
            ZipArchiveEntry e = za.CreateEntry(entryName, level);
            using (StreamWriter sw = new StreamWriter(e.Open(), new UTF8Encoding(false)))
                sw.Write(content);
        }

        private static void WriteDocx(string path, List<StyledPara> paras)
        {
            bool bullets = paras.Exists(p => p.IsBullet);
            using (FileStream fs = new FileStream(path, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
            using (ZipArchive za = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                WriteZipText(za, "[Content_Types].xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                    "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                    "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                    "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>" +
                    (bullets ? "<Override PartName=\"/word/numbering.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml\"/>" : "") +
                    "</Types>", CompressionLevel.Optimal);

                WriteZipText(za, "_rels/.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/>" +
                    "</Relationships>", CompressionLevel.Optimal);

                if (bullets)
                {
                    WriteZipText(za, "word/_rels/document.xml.rels",
                        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                        "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                        "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering\" Target=\"numbering.xml\"/>" +
                        "</Relationships>", CompressionLevel.Optimal);
                    WriteZipText(za, "word/numbering.xml",
                        "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                        "<w:numbering xmlns:w=\"" + W_NS + "\"><w:abstractNum w:abstractNumId=\"0\">" +
                        "<w:multiLevelType w:val=\"singleLevel\"/><w:lvl w:ilvl=\"0\"><w:start w:val=\"1\"/>" +
                        "<w:numFmt w:val=\"bullet\"/><w:lvlText w:val=\"•\"/><w:lvlJc w:val=\"left\"/>" +
                        "<w:pPr><w:ind w:left=\"420\" w:hanging=\"240\"/></w:pPr></w:lvl></w:abstractNum>" +
                        "<w:num w:numId=\"1\"><w:abstractNumId w:val=\"0\"/></w:num></w:numbering>", CompressionLevel.Optimal);
                }

                StringBuilder doc = new StringBuilder(4096);
                doc.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
                doc.Append("<w:document xmlns:w=\"").Append(W_NS).Append("\"><w:body>");

                for (int i = 0; i < paras.Count; i++)
                {
                    StyledPara p = paras[i];
                    doc.Append("<w:p>");
                    if (p.Align != HorizontalAlignment.Left || p.IsBullet)
                    {
                        doc.Append("<w:pPr>");
                        if (p.IsBullet) doc.Append("<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>");
                        if (p.Align == HorizontalAlignment.Center) doc.Append("<w:jc w:val=\"center\"/>");
                        else if (p.Align == HorizontalAlignment.Right) doc.Append("<w:jc w:val=\"right\"/>");
                        doc.Append("</w:pPr>");
                    }

                    for (int r = 0; r < p.Runs.Count; r++)
                    {
                        StyledRun run = p.Runs[r];
                        doc.Append("<w:r><w:rPr>");
                        if (!string.IsNullOrEmpty(run.FontName))
                        {
                            string escF = XmlEscape(run.FontName);
                            doc.Append("<w:rFonts w:ascii=\"").Append(escF).Append("\" w:hAnsi=\"").Append(escF).Append("\"/>");
                        }
                        if (run.Bold) doc.Append("<w:b/>");
                        if (run.Italic) doc.Append("<w:i/>");
                        if (run.Strike) doc.Append("<w:strike/>");
                        if (run.ForeColor.HasValue)
                        {
                            Color c = run.ForeColor.Value;
                            doc.Append("<w:color w:val=\"").Append(c.R.ToString("X2")).Append(c.G.ToString("X2")).Append(c.B.ToString("X2")).Append("\"/>");
                        }
                        int halfPts = Math.Max(12, Math.Min(144, (int)Math.Round(run.FontSize * 2f)));
                        doc.Append("<w:sz w:val=\"").Append(halfPts).Append("\"/><w:szCs w:val=\"").Append(halfPts).Append("\"/>");
                        if (run.Underline) doc.Append("<w:u w:val=\"single\"/>");
                        doc.Append("</w:rPr>");

                        string[] parts = run.Text.Split('\t');
                        for (int k = 0; k < parts.Length; k++)
                        {
                            if (k > 0) doc.Append("<w:tab/>");
                            if (parts[k].Length > 0)
                                doc.Append("<w:t xml:space=\"preserve\">").Append(XmlEscape(parts[k])).Append("</w:t>");
                        }
                        doc.Append("</w:r>");
                    }
                    doc.Append("</w:p>");
                }
                doc.Append("<w:sectPr/></w:body></w:document>");
                WriteZipText(za, "word/document.xml", doc.ToString(), CompressionLevel.Optimal);
            }
        }

        private static void WriteOdt(string path, List<StyledPara> paras)
        {
            using (FileStream fs = new FileStream(path, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
            using (ZipArchive za = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                WriteZipText(za, "mimetype", "application/vnd.oasis.opendocument.text", CompressionLevel.NoCompression);
                WriteZipText(za, "META-INF/manifest.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
                    "<manifest:manifest xmlns:manifest=\"urn:oasis:names:tc:opendocument:xmlns:manifest:1.0\">" +
                    "<manifest:file-entry manifest:full-path=\"/\" manifest:media-type=\"application/vnd.oasis.opendocument.text\"/>" +
                    "<manifest:file-entry manifest:full-path=\"content.xml\" manifest:media-type=\"text/xml\"/>" +
                    "</manifest:manifest>", CompressionLevel.Optimal);

                StringBuilder sb = new StringBuilder(4096);
                sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\"?>");
                sb.Append("<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" ");
                sb.Append("xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" ");
                sb.Append("xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" ");
                sb.Append("xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\" office:version=\"1.2\">");
                sb.Append("<office:automatic-styles>");
                sb.Append("<style:style style:name=\"B\" style:family=\"text\"><style:text-properties fo:font-weight=\"bold\"/></style:style>");
                sb.Append("<style:style style:name=\"I\" style:family=\"text\"><style:text-properties fo:font-style=\"italic\"/></style:style>");
                sb.Append("<style:style style:name=\"U\" style:family=\"text\"><style:text-properties style:text-underline-style=\"solid\"/></style:style>");
                sb.Append("<style:style style:name=\"BI\" style:family=\"text\"><style:text-properties fo:font-weight=\"bold\" fo:font-style=\"italic\"/></style:style>");
                sb.Append("</office:automatic-styles><office:body><office:text>");

                for (int i = 0; i < paras.Count; i++)
                {
                    sb.Append("<text:p>");
                    StyledPara p = paras[i];
                    if (p.IsBullet) sb.Append("• ");
                    for (int r = 0; r < p.Runs.Count; r++)
                    {
                        StyledRun run = p.Runs[r];
                        string st = (run.Bold && run.Italic) ? "BI" : (run.Bold ? "B" : (run.Italic ? "I" : (run.Underline ? "U" : null)));
                        if (st != null) sb.Append("<text:span text:style-name=\"").Append(st).Append("\">");
                        sb.Append(XmlEscape(run.Text));
                        if (st != null) sb.Append("</text:span>");
                    }
                    sb.Append("</text:p>");
                }
                sb.Append("</office:text></office:body></office:document-content>");
                WriteZipText(za, "content.xml", sb.ToString(), CompressionLevel.Optimal);
            }
        }

        internal static string XmlEscape(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            StringBuilder sb = new StringBuilder(s.Length + 8);
            for (int i = 0; i < s.Length; i++)
            {
                char c = s[i];
                if (c == '&') sb.Append("&amp;");
                else if (c == '<') sb.Append("&lt;");
                else if (c == '>') sb.Append("&gt;");
                else if (c == '"') sb.Append("&quot;");
                else if (c == '\t' || c == '\n' || c == '\r' || c >= 0x20) sb.Append(c);
            }
            return sb.ToString();
        }
    }

    // ========================================================================
    // EXCEL ENGINE (.XLSX R/W · .CSV/.TSV R/W · .ODS R/W · .XLS BIFF8 READ)
    // ========================================================================
    internal static class SheetEngine
    {
        private const string XL_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        public static WorkbookData LoadWorkbook(string path)
        {
            if (!File.Exists(path)) return WorkbookData.CreateEmpty();
            string ext = Path.GetExtension(path).ToLowerInvariant();
            byte[] bytes = OfficeFormat.ReadOfficeBytes(path);

            WorkbookData wb;
            if (ext == ".csv" || ext == ".tsv")
                wb = ParseCsv(path, bytes, ext == ".tsv");
            else if (ext == ".ods")
                wb = ParseOds(bytes);
            else if (ext == ".xls" && Ole2Reader.IsOle2(bytes))
                wb = ParseLegacyXls(bytes);
            else if (ext == ".xlsx" || (bytes.Length >= 4 && bytes[0] == 0x50 && bytes[1] == 0x4B))
                wb = ParseXlsx(bytes);
            else
                wb = ParseCsv(path, bytes, false);

            if (wb.Sheets.Count == 0) wb.Sheets.Add(new SheetData("Φύλλο 1"));
            FormulaEngine.RecalculateWorkbook(wb);
            return wb;
        }

        private static WorkbookData ParseCsv(string path, byte[] bytes, bool forceTab)
        {
            string enc, eol;
            string text = TextUtils.DecodeBytes(bytes, out enc, out eol);
            char delim = forceTab ? '\t' : DetectCsvDelimiter(text);
            WorkbookData wb = new WorkbookData();
            wb.CsvDelimiter = delim;
            SheetData sh = new SheetData(Path.GetFileNameWithoutExtension(path));

            int row = 0, col = 0;
            StringBuilder cell = new StringBuilder();
            bool inQuotes = false;
            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];
                if (inQuotes)
                {
                    if (ch == '"')
                    {
                        if (i + 1 < text.Length && text[i + 1] == '"') { cell.Append('"'); i++; }
                        else inQuotes = false;
                    }
                    else cell.Append(ch);
                }
                else
                {
                    if (ch == '"' && cell.Length == 0) inQuotes = true;
                    else if (ch == delim)
                    {
                        if (cell.Length > 0) sh.SetRaw(row, col, cell.ToString());
                        cell.Length = 0;
                        col++;
                    }
                    else if (ch == '\r') { }
                    else if (ch == '\n')
                    {
                        if (cell.Length > 0) sh.SetRaw(row, col, cell.ToString());
                        cell.Length = 0;
                        row++; col = 0;
                    }
                    else cell.Append(ch);
                }
            }
            if (cell.Length > 0) sh.SetRaw(row, col, cell.ToString());
            wb.Sheets.Add(sh);
            return wb;
        }

        private static char DetectCsvDelimiter(string text)
        {
            int nl = text.IndexOf('\n');
            string first = nl > 0 ? text.Substring(0, nl) : text;
            int semis = 0, commas = 0, tabs = 0;
            bool inQ = false;
            for (int i = 0; i < first.Length; i++)
            {
                char c = first[i];
                if (c == '"') inQ = !inQ;
                else if (!inQ)
                {
                    if (c == ';') semis++;
                    else if (c == ',') commas++;
                    else if (c == '\t') tabs++;
                }
            }
            if (tabs >= semis && tabs >= commas && tabs > 0) return '\t';
            if (semis >= commas && semis > 0) return ';';
            return ',';
        }

        private static WorkbookData ParseXlsx(byte[] bytes)
        {
            WorkbookData wb = new WorkbookData();
            using (MemoryStream ms = new MemoryStream(bytes, false))
            using (ZipArchive za = new ZipArchive(ms, ZipArchiveMode.Read))
            {
                OfficeFormat.CheckContainer(za);
                // 1. Shared strings
                List<string> sharedStrings = new List<string>();
                ZipArchiveEntry ssEntry = za.GetEntry("xl/sharedStrings.xml");
                if (ssEntry != null)
                {
                    XmlDocument ssDoc = OfficeFormat.ReadXml(ssEntry);
                    XmlNodeList sis = ssDoc.GetElementsByTagName("si");
                    for (int i = 0; i < sis.Count; i++)
                    {
                        StringBuilder sb = new StringBuilder();
                        XmlNodeList ts = ((XmlElement)sis[i]).GetElementsByTagName("t");
                        for (int j = 0; j < ts.Count; j++) sb.Append(ts[j].InnerText);
                        sharedStrings.Add(sb.ToString());
                    }
                }

                // 2. Date style indices from xl/styles.xml
                HashSet<int> dateStyleIndices = ParseXlsxDateStyles(za);

                // 3. Relationships (rId -> target worksheet path)
                Dictionary<string, string> rels = new Dictionary<string, string>(StringComparer.Ordinal);
                ZipArchiveEntry relEntry = za.GetEntry("xl/_rels/workbook.xml.rels");
                if (relEntry != null)
                {
                    XmlDocument rDoc = OfficeFormat.ReadXml(relEntry);
                    XmlNodeList rNodes = rDoc.GetElementsByTagName("Relationship");
                    for (int i = 0; i < rNodes.Count; i++)
                    {
                        XmlAttribute idA = rNodes[i].Attributes["Id"];
                        XmlAttribute tgtA = rNodes[i].Attributes["Target"];
                        if (idA != null && tgtA != null) rels[idA.Value] = tgtA.Value;
                    }
                }

                // 4. Sheets list from xl/workbook.xml
                List<KeyValuePair<string, string>> sheetTargets = new List<KeyValuePair<string, string>>();
                ZipArchiveEntry wbEntry = za.GetEntry("xl/workbook.xml");
                if (wbEntry != null)
                {
                    XmlDocument wDoc = OfficeFormat.ReadXml(wbEntry);
                    XmlNodeList shNodes = wDoc.GetElementsByTagName("sheet");
                    for (int i = 0; i < shNodes.Count; i++)
                    {
                        string name = shNodes[i].Attributes["name"] != null ? shNodes[i].Attributes["name"].Value : ("Φύλλο " + (i + 1));
                        string rId = null;
                        for (int a = 0; a < shNodes[i].Attributes.Count; a++)
                            if (shNodes[i].Attributes[a].LocalName == "id") { rId = shNodes[i].Attributes[a].Value; break; }
                        string tgt = null;
                        if (rId != null) rels.TryGetValue(rId, out tgt);
                        if (string.IsNullOrEmpty(tgt)) tgt = "worksheets/sheet" + (i + 1) + ".xml";
                        tgt = tgt.Replace('\\', '/').TrimStart('/');
                        if (!tgt.StartsWith("xl/", StringComparison.OrdinalIgnoreCase)) tgt = "xl/" + tgt;
                        sheetTargets.Add(new KeyValuePair<string, string>(name, tgt));
                    }
                }

                for (int i = 0; i < sheetTargets.Count; i++)
                {
                    SheetData sh = new SheetData(sheetTargets[i].Key);
                    ZipArchiveEntry shEntry = za.GetEntry(sheetTargets[i].Value);
                    if (shEntry != null)
                        LoadXlsxSheet(shEntry, sh, sharedStrings, dateStyleIndices);
                    wb.Sheets.Add(sh);
                }
            }
            return wb;
        }

        private static HashSet<int> ParseXlsxDateStyles(ZipArchive za)
        {
            HashSet<int> dateIdx = new HashSet<int>();
            ZipArchiveEntry stEntry = za.GetEntry("xl/styles.xml");
            if (stEntry == null) return dateIdx;
            try
            {
                XmlDocument doc = OfficeFormat.ReadXml(stEntry);
                HashSet<int> dateNumFmts = new HashSet<int>(new int[] { 14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 46, 47 });
                XmlNodeList numFmts = doc.GetElementsByTagName("numFmt");
                for (int i = 0; i < numFmts.Count; i++)
                {
                    XmlAttribute idA = numFmts[i].Attributes["numFmtId"];
                    XmlAttribute codeA = numFmts[i].Attributes["formatCode"];
                    int id;
                    if (idA != null && codeA != null && int.TryParse(idA.Value, out id))
                    {
                        string fc = codeA.Value.ToLowerInvariant();
                        if ((fc.Contains("yy") || fc.Contains("dd") || fc.Contains("mm")) && !fc.Contains("#") && !fc.Contains("0.0"))
                            dateNumFmts.Add(id);
                    }
                }
                XmlNodeList cellXfsList = doc.GetElementsByTagName("cellXfs");
                if (cellXfsList.Count > 0)
                {
                    int idx = 0;
                    for (int i = 0; i < cellXfsList[0].ChildNodes.Count; i++)
                    {
                        XmlNode xf = cellXfsList[0].ChildNodes[i];
                        if (xf.LocalName != "xf") continue;
                        XmlAttribute nfA = xf.Attributes["numFmtId"];
                        int nfId;
                        if (nfA != null && int.TryParse(nfA.Value, out nfId) && dateNumFmts.Contains(nfId))
                            dateIdx.Add(idx);
                        idx++;
                    }
                }
            }
            catch { }
            return dateIdx;
        }

        private static void LoadXlsxSheet(ZipArchiveEntry entry, SheetData sh, List<string> sharedStrings, HashSet<int> dateStyles)
        {
            using (Stream s = entry.Open())
            using (XmlReader xr = OfficeFormat.OpenXml(entry, s))
            {
                int curRow = -1, curCol = 0;
                while (xr.Read())
                {
                    if (xr.NodeType != XmlNodeType.Element) continue;
                    if (xr.LocalName == "row")
                    {
                        string rAttr = xr.GetAttribute("r");
                        int rNum;
                        if (!string.IsNullOrEmpty(rAttr) && int.TryParse(rAttr, out rNum) && rNum > 0) curRow = rNum - 1;
                        else curRow++;
                        curCol = 0;
                    }
                    else if (xr.LocalName == "c")
                    {
                        string refAttr = xr.GetAttribute("r");
                        string tAttr = xr.GetAttribute("t") ?? "";
                        string sAttr = xr.GetAttribute("s");
                        int styleId = -1;
                        if (!string.IsNullOrEmpty(sAttr)) int.TryParse(sAttr, out styleId);

                        int r = curRow, c = curCol;
                        if (!string.IsNullOrEmpty(refAttr))
                            OfficeFormat.TryParseCellRef(refAttr, out r, out c);
                        curCol = c + 1;

                        if (xr.IsEmptyElement) continue;

                        string fVal = null, vVal = null;
                        StringBuilder isVal = null;
                        int cDepth = xr.Depth;
                        bool moved = xr.Read();
                        while (moved)
                        {
                            if (xr.NodeType == XmlNodeType.EndElement && xr.Depth == cDepth && xr.LocalName == "c") break;
                            if (xr.NodeType == XmlNodeType.Element)
                            {
                                if (xr.LocalName == "f") { fVal = xr.ReadElementContentAsString(); continue; }
                                if (xr.LocalName == "v") { vVal = xr.ReadElementContentAsString(); continue; }
                                if (xr.LocalName == "t" && tAttr == "inlineStr")
                                {
                                    if (isVal == null) isVal = new StringBuilder();
                                    isVal.Append(xr.ReadElementContentAsString());
                                    continue;
                                }
                            }
                            moved = xr.Read();
                        }

                        if (!string.IsNullOrEmpty(fVal))
                        {
                            sh.SetRaw(r, c, "=" + fVal);
                        }
                        else if (tAttr == "s")
                        {
                            int idx;
                            if (!string.IsNullOrEmpty(vVal) && int.TryParse(vVal, out idx) && idx >= 0 && idx < sharedStrings.Count)
                                sh.SetRaw(r, c, sharedStrings[idx]);
                        }
                        else if (tAttr == "inlineStr")
                        {
                            if (isVal != null) sh.SetRaw(r, c, isVal.ToString());
                        }
                        else if (tAttr == "b")
                        {
                            sh.SetRaw(r, c, vVal == "1" ? "TRUE" : "FALSE");
                        }
                        else if (tAttr == "str" || tAttr == "e")
                        {
                            if (!string.IsNullOrEmpty(vVal)) sh.SetRaw(r, c, vVal);
                        }
                        else if (!string.IsNullOrEmpty(vVal))
                        {
                            double num;
                            if (dateStyles.Contains(styleId) && double.TryParse(vVal, NumberStyles.Float, CultureInfo.InvariantCulture, out num) && num > 1 && num < 2958465)
                                sh.SetRaw(r, c, OfficeFormat.ExcelSerialToDate(num).ToString("dd/MM/yyyy", CultureInfo.InvariantCulture));
                            else
                                sh.SetRaw(r, c, vVal);
                        }
                    }
                }
            }
        }

        private static WorkbookData ParseOds(byte[] bytes)
        {
            WorkbookData wb = new WorkbookData();
            using (MemoryStream ms = new MemoryStream(bytes, false))
            using (ZipArchive za = new ZipArchive(ms, ZipArchiveMode.Read))
            {
                OfficeFormat.CheckContainer(za);
                ZipArchiveEntry content = za.GetEntry("content.xml");
                if (content == null) throw new InvalidDataException("Μη έγκυρο αρχείο .ODS.");
                XmlDocument doc = OfficeFormat.ReadXml(content);

                XmlNodeList tables = doc.GetElementsByTagName("table", "urn:oasis:names:tc:opendocument:xmlns:table:1.0");
                for (int t = 0; t < tables.Count; t++)
                {
                    XmlNode tbl = tables[t];
                    string name = tbl.Attributes["table:name"] != null ? tbl.Attributes["table:name"].Value : ("Φύλλο " + (t + 1));
                    SheetData sh = new SheetData(name);
                    int rIdx = 0;
                    for (int rn = 0; rn < tbl.ChildNodes.Count; rn++)
                    {
                        XmlNode rowNode = tbl.ChildNodes[rn];
                        if (rowNode.LocalName != "table-row") continue;
                        int rowRep = 1;
                        if (rowNode.Attributes["table:number-rows-repeated"] != null)
                            int.TryParse(rowNode.Attributes["table:number-rows-repeated"].Value, out rowRep);
                        if (rowRep > 500) rowRep = 1; // Skip empty trailing spreadsheet padding rows

                        int cIdx = 0;
                        List<KeyValuePair<int, string>> rowVals = new List<KeyValuePair<int, string>>();
                        for (int cn = 0; cn < rowNode.ChildNodes.Count; cn++)
                        {
                            XmlNode cellNode = rowNode.ChildNodes[cn];
                            if (cellNode.LocalName != "table-cell" && cellNode.LocalName != "covered-table-cell") continue;
                            int colRep = 1;
                            if (cellNode.Attributes["table:number-columns-repeated"] != null)
                                int.TryParse(cellNode.Attributes["table:number-columns-repeated"].Value, out colRep);

                            string val = "";
                            XmlAttribute formulaA = cellNode.Attributes["table:formula"];
                            if (formulaA != null && !string.IsNullOrEmpty(formulaA.Value))
                            {
                                string f = formulaA.Value;
                                int eq = f.IndexOf('=');
                                if (eq >= 0) f = f.Substring(eq);
                                val = f.Replace("[.", "").Replace(":.", ":").Replace("]", "");
                            }
                            else if (cellNode.Attributes["office:value-type"] != null && cellNode.Attributes["office:value-type"].Value == "float" && cellNode.Attributes["office:value"] != null)
                            {
                                val = cellNode.Attributes["office:value"].Value;
                            }
                            else if (cellNode.Attributes["office:date-value"] != null)
                            {
                                DateTime dt;
                                val = DateTime.TryParse(cellNode.Attributes["office:date-value"].Value, out dt)
                                    ? dt.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture)
                                    : cellNode.Attributes["office:date-value"].Value;
                            }
                            else
                            {
                                val = cellNode.InnerText;
                            }

                            if (!string.IsNullOrEmpty(val))
                            {
                                int cap = Math.Min(colRep, 64);
                                for (int k = 0; k < cap; k++) rowVals.Add(new KeyValuePair<int, string>(cIdx + k, val));
                            }
                            cIdx += colRep;
                        }
                        if (rowVals.Count > 0)
                        {
                            for (int rr = 0; rr < rowRep; rr++)
                                for (int k = 0; k < rowVals.Count; k++)
                                    sh.SetRaw(rIdx + rr, rowVals[k].Key, rowVals[k].Value);
                        }
                        rIdx += rowRep;
                    }
                    wb.Sheets.Add(sh);
                }
            }
            return wb;
        }

        // Pure C# Legacy Excel 97-2003 (.xls) OLE2 BIFF8 Reader!
        private static WorkbookData ParseLegacyXls(byte[] bytes)
        {
            Ole2Reader ole = new Ole2Reader(bytes);
            byte[] stream = ole.GetStream("Workbook") ?? ole.GetStream("Book");
            if (stream == null || stream.Length < 8)
                throw new InvalidDataException("Μη υποστηριζόμενο αρχείο .XLS.");

            WorkbookData wb = new WorkbookData();
            List<string> sst = new List<string>();
            List<KeyValuePair<string, int>> boundSheets = new List<KeyValuePair<string, int>>();

            int pos = 0;
            while (pos + 4 <= stream.Length)
            {
                ushort recId = BitConverter.ToUInt16(stream, pos);
                ushort recLen = BitConverter.ToUInt16(stream, pos + 2);
                int recStart = pos + 4;
                if (recStart + recLen > stream.Length) break;

                if (recId == 0x002F) // FILEPASS (encrypted)
                    throw new InvalidDataException("Το αρχείο .XLS προστατεύεται με κωδικό πρόσβασης.");

                if (recId == 0x0085 && recLen >= 8) // BOUNDSHEET
                {
                    int bofPos = BitConverter.ToInt32(stream, recStart);
                    int nameLen = stream[recStart + 6];
                    int flags = stream[recStart + 7];
                    bool isUni = (flags & 0x01) != 0;
                    string shName = ReadBiffStringRaw(stream, recStart + 8, nameLen, isUni);
                    boundSheets.Add(new KeyValuePair<string, int>(shName, bofPos));
                }
                else if (recId == 0x00FC) // SST (+ trailing CONTINUE records)
                {
                    ParseBiff8Sst(stream, pos, sst);
                }
                else if (recId == 0x000A) // EOF of workbook globals
                {
                    break;
                }
                pos = recStart + recLen;
            }

            for (int i = 0; i < boundSheets.Count; i++)
            {
                SheetData sh = new SheetData(boundSheets[i].Key);
                int p = boundSheets[i].Value;
                int lastFormulaRow = -1, lastFormulaCol = -1;
                while (p + 4 <= stream.Length)
                {
                    ushort id = BitConverter.ToUInt16(stream, p);
                    ushort len = BitConverter.ToUInt16(stream, p + 2);
                    int d = p + 4;
                    if (d + len > stream.Length) break;

                    if (id == 0x000A) break; // Sheet EOF
                    if (id == 0x00FD && len >= 10) // LABELSST
                    {
                        int r = BitConverter.ToUInt16(stream, d);
                        int c = BitConverter.ToUInt16(stream, d + 2);
                        int idx = BitConverter.ToInt32(stream, d + 6);
                        if (idx >= 0 && idx < sst.Count) sh.SetRaw(r, c, sst[idx]);
                    }
                    else if (id == 0x0204 && len >= 9) // LABEL
                    {
                        int r = BitConverter.ToUInt16(stream, d);
                        int c = BitConverter.ToUInt16(stream, d + 2);
                        int slen = BitConverter.ToUInt16(stream, d + 6);
                        bool isUni = (stream[d + 8] & 0x01) != 0;
                        sh.SetRaw(r, c, ReadBiffStringRaw(stream, d + 9, slen, isUni));
                    }
                    else if (id == 0x0203 && len >= 14) // NUMBER
                    {
                        int r = BitConverter.ToUInt16(stream, d);
                        int c = BitConverter.ToUInt16(stream, d + 2);
                        double num = BitConverter.ToDouble(stream, d + 6);
                        sh.SetRaw(r, c, OfficeFormat.FormatNumber(num));
                    }
                    else if (id == 0x027E && len >= 10) // RK
                    {
                        int r = BitConverter.ToUInt16(stream, d);
                        int c = BitConverter.ToUInt16(stream, d + 2);
                        double num = DecodeRk(BitConverter.ToUInt32(stream, d + 6));
                        sh.SetRaw(r, c, OfficeFormat.FormatNumber(num));
                    }
                    else if (id == 0x00BD && len >= 10) // MULRK
                    {
                        int r = BitConverter.ToUInt16(stream, d);
                        int firstC = BitConverter.ToUInt16(stream, d + 2);
                        int count = (len - 6) / 6;
                        for (int k = 0; k < count; k++)
                        {
                            double num = DecodeRk(BitConverter.ToUInt32(stream, d + 4 + k * 6 + 2));
                            sh.SetRaw(r, firstC + k, OfficeFormat.FormatNumber(num));
                        }
                    }
                    else if (id == 0x0006 && len >= 20) // FORMULA (cached result)
                    {
                        int r = BitConverter.ToUInt16(stream, d);
                        int c = BitConverter.ToUInt16(stream, d + 2);
                        if (stream[d + 12] == 0xFF && stream[d + 13] == 0xFF)
                        {
                            byte kind = stream[d + 6];
                            if (kind == 0) { lastFormulaRow = r; lastFormulaCol = c; } // STRING follows
                            else if (kind == 1) sh.SetRaw(r, c, stream[d + 8] != 0 ? "TRUE" : "FALSE");
                        }
                        else
                        {
                            double num = BitConverter.ToDouble(stream, d + 6);
                            sh.SetRaw(r, c, OfficeFormat.FormatNumber(num));
                        }
                    }
                    else if (id == 0x0207 && len >= 3 && lastFormulaRow >= 0) // STRING (formula result)
                    {
                        int slen = BitConverter.ToUInt16(stream, d);
                        bool isUni = (stream[d + 2] & 0x01) != 0;
                        sh.SetRaw(lastFormulaRow, lastFormulaCol, ReadBiffStringRaw(stream, d + 3, slen, isUni));
                        lastFormulaRow = -1;
                    }
                    p = d + len;
                }
                wb.Sheets.Add(sh);
            }
            return wb;
        }

        private static string ReadBiffStringRaw(byte[] buf, int off, int charCount, bool isUnicode)
        {
            if (charCount <= 0 || off >= buf.Length) return "";
            if (isUnicode)
            {
                int avail = Math.Min(charCount * 2, buf.Length - off);
                return Encoding.Unicode.GetString(buf, off, avail - (avail % 2));
            }
            int av = Math.Min(charCount, buf.Length - off);
            Encoding enc;
            try { enc = Encoding.GetEncoding(1253); } catch { enc = Encoding.Default; }
            return enc.GetString(buf, off, av);
        }

        private static double DecodeRk(uint rk)
        {
            bool div100 = (rk & 0x01) != 0;
            bool isInt = (rk & 0x02) != 0;
            double v;
            if (isInt)
            {
                v = ((int)rk) >> 2;
            }
            else
            {
                long bits = ((long)(rk & 0xFFFFFFFC)) << 32;
                v = BitConverter.Int64BitsToDouble(bits);
            }
            return div100 ? (v / 100.0) : v;
        }

        private static void ParseBiff8Sst(byte[] stream, int sstHeaderPos, List<string> sst)
        {
            // Collect SST payload + any immediately following CONTINUE (0x003C) records
            List<KeyValuePair<int, int>> chunks = new List<KeyValuePair<int, int>>();
            int p = sstHeaderPos;
            ushort firstLen = BitConverter.ToUInt16(stream, p + 2);
            chunks.Add(new KeyValuePair<int, int>(p + 4, firstLen));
            p = p + 4 + firstLen;
            while (p + 4 <= stream.Length && BitConverter.ToUInt16(stream, p) == 0x003C)
            {
                ushort cl = BitConverter.ToUInt16(stream, p + 2);
                chunks.Add(new KeyValuePair<int, int>(p + 4, cl));
                p = p + 4 + cl;
            }

            if (firstLen < 8) return;
            int totalUnique = BitConverter.ToInt32(stream, sstHeaderPos + 8);
            int ci = 0, off = chunks[0].Key + 8, end = chunks[0].Key + chunks[0].Value;

            Encoding encAnsi;
            try { encAnsi = Encoding.GetEncoding(1253); } catch { encAnsi = Encoding.Default; }

            for (int s = 0; s < totalUnique && ci < chunks.Count; s++)
            {
                if (off + 3 > end)
                {
                    ci++;
                    if (ci >= chunks.Count) break;
                    off = chunks[ci].Key; end = off + chunks[ci].Value;
                    if (off + 3 > end) break;
                }
                int cch = BitConverter.ToUInt16(stream, off); off += 2;
                byte flags = stream[off++];
                bool isUni = (flags & 0x01) != 0;
                bool hasExt = (flags & 0x04) != 0;
                bool hasRich = (flags & 0x08) != 0;
                int rtRuns = 0, extSize = 0;
                if (hasRich && off + 2 <= end) { rtRuns = BitConverter.ToUInt16(stream, off); off += 2; }
                if (hasExt && off + 4 <= end) { extSize = BitConverter.ToInt32(stream, off); off += 4; }

                StringBuilder sb = new StringBuilder(cch);
                int rem = cch;
                while (rem > 0 && ci < chunks.Count)
                {
                    if (off >= end)
                    {
                        ci++;
                        if (ci >= chunks.Count) break;
                        off = chunks[ci].Key; end = off + chunks[ci].Value;
                        if (off < end) isUni = (stream[off++] & 0x01) != 0;
                    }
                    int availChars = isUni ? ((end - off) / 2) : (end - off);
                    int take = Math.Min(rem, availChars);
                    if (take <= 0) break;
                    if (isUni)
                    {
                        sb.Append(Encoding.Unicode.GetString(stream, off, take * 2));
                        off += take * 2;
                    }
                    else
                    {
                        sb.Append(encAnsi.GetString(stream, off, take));
                        off += take;
                    }
                    rem -= take;
                }
                sst.Add(sb.ToString());

                // Skip trailing formatting runs + phonetic data (may cross CONTINUE boundary)
                int skip = rtRuns * 4 + extSize;
                while (skip > 0 && ci < chunks.Count)
                {
                    int av = end - off;
                    if (skip <= av) { off += skip; skip = 0; }
                    else
                    {
                        skip -= av;
                        ci++;
                        if (ci < chunks.Count) { off = chunks[ci].Key; end = off + chunks[ci].Value; }
                    }
                }
            }
        }

        public static void SaveWorkbook(string path, WorkbookData wb)
        {
            string full = Path.GetFullPath(path);
            string dir = Path.GetDirectoryName(full);
            if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
            string ext = Path.GetExtension(full).ToLowerInvariant();

            FormulaEngine.RecalculateWorkbook(wb);

            if (ext == ".csv" || ext == ".tsv")
            {
                char sep = ext == ".tsv" ? '\t' : wb.CsvDelimiter;
                OfficeFormat.SaveAtomically(full, tmp => WriteCsv(tmp, wb.ActiveSheet, sep));
                return;
            }

            if (ext != ".ods" && ext != ".xlsx")
                throw new IOException("Επίλεξε επέκταση .xlsx, .ods, .csv ή .tsv.");
            OfficeFormat.SaveAtomically(full, delegate(string tmp)
            {
                if (ext == ".ods") WriteOds(tmp, wb);
                else WriteXlsx(tmp, wb);
            });
        }

        private static void WriteCsv(string path, SheetData sh, char sep)
        {
            sh.RecalculateBounds();
            if ((long)sh.MaxRow * sh.MaxCol > 1000000)
                throw new IOException("Το φύλλο είναι μεγάλο για CSV. Αποθήκευσέ το ως .xlsx.");
            StringBuilder sb = new StringBuilder();
            for (int r = 0; r < sh.MaxRow; r++)
            {
                for (int c = 0; c < sh.MaxCol; c++)
                {
                    if (c > 0) sb.Append(sep);
                    string v = sh.GetDisplayOrRaw(r, c);
                    if (v.IndexOf(sep) >= 0 || v.IndexOf('"') >= 0 || v.IndexOf('\n') >= 0 || v.IndexOf('\r') >= 0)
                        sb.Append('"').Append(v.Replace("\"", "\"\"")).Append('"');
                    else
                        sb.Append(v);
                }
                sb.Append("\r\n");
            }
            // UTF-8 with BOM so Microsoft Excel auto-detects Greek characters cleanly!
            File.WriteAllText(path, sb.ToString(), new UTF8Encoding(true));
        }

        private static void WriteZipText(ZipArchive za, string name, string content, CompressionLevel level)
        {
            ZipArchiveEntry e = za.CreateEntry(name, level);
            using (StreamWriter sw = new StreamWriter(e.Open(), new UTF8Encoding(false)))
                sw.Write(content);
        }

        private static void WriteXlsx(string path, WorkbookData wb)
        {
            using (FileStream fs = new FileStream(path, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
                WriteXlsx(fs, wb);
        }
        internal static byte[] DraftBytes(WorkbookData wb) {
            using(var stream=new MemoryStream()) { WriteXlsx(stream,wb);return stream.ToArray(); }
        }
        internal static WorkbookData DraftWorkbook(byte[] bytes) {
            var wb=ParseXlsx(bytes);
            if(wb.Sheets.Count==0)wb.Sheets.Add(new SheetData("Φύλλο 1"));
            FormulaEngine.RecalculateWorkbook(wb);
            return wb;
        }
        private static void WriteXlsx(Stream fs, WorkbookData wb)
        {
            using (ZipArchive za = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                // Shared string table
                Dictionary<string, int> ssMap = new Dictionary<string, int>(StringComparer.Ordinal);
                List<string> ssList = new List<string>();

                StringBuilder ct = new StringBuilder();
                ct.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
                ct.Append("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">");
                ct.Append("<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>");
                ct.Append("<Default Extension=\"xml\" ContentType=\"application/xml\"/>");
                ct.Append("<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>");
                ct.Append("<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>");
                ct.Append("<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>");

                StringBuilder wbXml = new StringBuilder();
                wbXml.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
                wbXml.Append("<workbook xmlns=\"").Append(XL_NS).Append("\" xmlns:r=\"").Append(REL_NS).Append("\"><sheets>");

                StringBuilder wbRels = new StringBuilder();
                wbRels.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
                wbRels.Append("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
                wbRels.Append("<Relationship Id=\"rIdStyles\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>");
                wbRels.Append("<Relationship Id=\"rIdSS\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\" Target=\"sharedStrings.xml\"/>");

                for (int s = 0; s < wb.Sheets.Count; s++)
                {
                    SheetData sh = wb.Sheets[s];
                    int sNum = s + 1;
                    string rId = "rId" + sNum;
                    string safeName = WordEngine.XmlEscape(sh.Name.Length > 31 ? sh.Name.Substring(0, 31) : sh.Name);
                    ct.Append("<Override PartName=\"/xl/worksheets/sheet").Append(sNum).Append(".xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>");
                    wbXml.Append("<sheet name=\"").Append(safeName).Append("\" sheetId=\"").Append(sNum).Append("\" r:id=\"").Append(rId).Append("\"/>");
                    wbRels.Append("<Relationship Id=\"").Append(rId).Append("\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet").Append(sNum).Append(".xml\"/>");

                    // Group cells by row sorted
                    SortedDictionary<int, SortedDictionary<int, string>> rows = new SortedDictionary<int, SortedDictionary<int, string>>();
                    foreach (KeyValuePair<long, string> kv in sh.RawCells)
                    {
                        if (string.IsNullOrEmpty(kv.Value)) continue;
                        int r = SheetData.UnpackRow(kv.Key);
                        int c = SheetData.UnpackCol(kv.Key);
                        SortedDictionary<int, string> cols;
                        if (!rows.TryGetValue(r, out cols)) { cols = new SortedDictionary<int, string>(); rows[r] = cols; }
                        cols[c] = kv.Value;
                    }

                    StringBuilder shXml = new StringBuilder(4096);
                    shXml.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
                    shXml.Append("<worksheet xmlns=\"").Append(XL_NS).Append("\"><sheetData>");
                    foreach (KeyValuePair<int, SortedDictionary<int, string>> rkv in rows)
                    {
                        int r1 = rkv.Key + 1;
                        shXml.Append("<row r=\"").Append(r1).Append("\">");
                        foreach (KeyValuePair<int, string> ckv in rkv.Value)
                        {
                            string cellRef = OfficeFormat.ColIndexToName(ckv.Key) + r1;
                            string raw = ckv.Value;
                            if (raw.StartsWith("="))
                            {
                                string eval = sh.GetDisplayOrRaw(rkv.Key, ckv.Key);
                                double num;
                                bool isNum = OfficeFormat.TryParseNumber(eval, out num);
                                shXml.Append("<c r=\"").Append(cellRef).Append(isNum ? "\">" : "\" t=\"str\">");
                                shXml.Append("<f>").Append(WordEngine.XmlEscape(raw.Substring(1))).Append("</f>");
                                shXml.Append("<v>").Append(WordEngine.XmlEscape(isNum ? OfficeFormat.FormatNumber(num) : eval)).Append("</v></c>");
                            }
                            else
                            {
                                double num;
                                if (double.TryParse(raw.Trim(), NumberStyles.Float | NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out num) &&
                                    !double.IsNaN(num) && !double.IsInfinity(num))
                                {
                                    shXml.Append("<c r=\"").Append(cellRef).Append("\"><v>").Append(num.ToString("R", CultureInfo.InvariantCulture)).Append("</v></c>");
                                }
                                else
                                {
                                    int idx;
                                    if (!ssMap.TryGetValue(raw, out idx)) { idx = ssList.Count; ssMap[raw] = idx; ssList.Add(raw); }
                                    shXml.Append("<c r=\"").Append(cellRef).Append("\" t=\"s\"><v>").Append(idx).Append("</v></c>");
                                }
                            }
                        }
                        shXml.Append("</row>");
                    }
                    shXml.Append("</sheetData></worksheet>");
                    WriteZipText(za, "xl/worksheets/sheet" + sNum + ".xml", shXml.ToString(), CompressionLevel.Optimal);
                }

                ct.Append("</Types>");
                wbXml.Append("</sheets></workbook>");
                wbRels.Append("</Relationships>");

                StringBuilder ssXml = new StringBuilder(1024);
                ssXml.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
                ssXml.Append("<sst xmlns=\"").Append(XL_NS).Append("\" count=\"").Append(ssList.Count).Append("\" uniqueCount=\"").Append(ssList.Count).Append("\">");
                for (int i = 0; i < ssList.Count; i++)
                    ssXml.Append("<si><t xml:space=\"preserve\">").Append(WordEngine.XmlEscape(ssList[i])).Append("</t></si>");
                ssXml.Append("</sst>");

                WriteZipText(za, "[Content_Types].xml", ct.ToString(), CompressionLevel.Optimal);
                WriteZipText(za, "_rels/.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                    "</Relationships>", CompressionLevel.Optimal);
                WriteZipText(za, "xl/workbook.xml", wbXml.ToString(), CompressionLevel.Optimal);
                WriteZipText(za, "xl/_rels/workbook.xml.rels", wbRels.ToString(), CompressionLevel.Optimal);
                WriteZipText(za, "xl/sharedStrings.xml", ssXml.ToString(), CompressionLevel.Optimal);
                WriteZipText(za, "xl/styles.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<styleSheet xmlns=\"" + XL_NS + "\">" +
                    "<fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>" +
                    "<fills count=\"1\"><fill><patternFill patternType=\"none\"/></fill></fills>" +
                    "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>" +
                    "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
                    "<cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/></cellXfs>" +
                    "</styleSheet>", CompressionLevel.Optimal);
            }
        }

        private static void WriteOds(string path, WorkbookData wb)
        {
            using (FileStream fs = new FileStream(path, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
            using (ZipArchive za = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                WriteZipText(za, "mimetype", "application/vnd.oasis.opendocument.spreadsheet", CompressionLevel.NoCompression);
                WriteZipText(za, "META-INF/manifest.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
                    "<manifest:manifest xmlns:manifest=\"urn:oasis:names:tc:opendocument:xmlns:manifest:1.0\">" +
                    "<manifest:file-entry manifest:full-path=\"/\" manifest:media-type=\"application/vnd.oasis.opendocument.spreadsheet\"/>" +
                    "<manifest:file-entry manifest:full-path=\"content.xml\" manifest:media-type=\"text/xml\"/>" +
                    "</manifest:manifest>", CompressionLevel.Optimal);

                StringBuilder sb = new StringBuilder(4096);
                sb.Append("<?xml version=\"1.0\" encoding=\"UTF-8\"?>");
                sb.Append("<office:document-content xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" ");
                sb.Append("xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" ");
                sb.Append("xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" office:version=\"1.2\">");
                sb.Append("<office:body><office:spreadsheet>");
                for (int s = 0; s < wb.Sheets.Count; s++)
                {
                    SheetData sh = wb.Sheets[s];
                    sh.RecalculateBounds();
                    sb.Append("<table:table table:name=\"").Append(WordEngine.XmlEscape(sh.Name)).Append("\">");
                    for (int r = 0; r < sh.MaxRow; r++)
                    {
                        sb.Append("<table:table-row>");
                        for (int c = 0; c < sh.MaxCol; c++)
                        {
                            string raw = sh.GetRaw(r, c);
                            string disp = sh.GetDisplayOrRaw(r, c);
                            if (string.IsNullOrEmpty(raw))
                            {
                                sb.Append("<table:table-cell/>");
                            }
                            else
                            {
                                double num;
                                bool isNum = OfficeFormat.TryParseNumber(disp, out num);
                                sb.Append("<table:table-cell");
                                if (isNum)
                                    sb.Append(" office:value-type=\"float\" office:value=\"").Append(num.ToString("R", CultureInfo.InvariantCulture)).Append("\"");
                                else
                                    sb.Append(" office:value-type=\"string\"");
                                sb.Append("><text:p>").Append(WordEngine.XmlEscape(disp)).Append("</text:p></table:table-cell>");
                            }
                        }
                        sb.Append("</table:table-row>");
                    }
                    sb.Append("</table:table>");
                }
                sb.Append("</office:spreadsheet></office:body></office:document-content>");
                WriteZipText(za, "content.xml", sb.ToString(), CompressionLevel.Optimal);
            }
        }
    }
}
