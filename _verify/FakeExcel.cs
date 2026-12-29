// Excel の代わりに、受け取った呼び出しをすべて記録する部品 (確認用)。
using System;
using System.Collections.Generic;
using System.Dynamic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;

namespace FakeXl
{
    public sealed class Rec : DynamicObject
    {
        private static StreamWriter _log;
        private static readonly object Gate = new object();
        private readonly string _path;
        private readonly Dictionary<string, object> _set = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, Rec> _child = new Dictionary<string, Rec>(StringComparer.OrdinalIgnoreCase);
        private static int _sheets;

        private Rec(string path) { _path = path; }

        public static Rec Start()
        {
            lock (Gate)
            {
                if (_log == null) _log = new StreamWriter(Environment.GetEnvironmentVariable("FAKEXL_LOG"), true, new UTF8Encoding(false));
                if (Environment.GetEnvironmentVariable("FAKEXL_FAIL") == "start") throw new System.Runtime.InteropServices.COMException("Server execution failed", unchecked((int)0x80080005));
                _sheets = 1;
                Log("START culture=" + System.Threading.Thread.CurrentThread.CurrentCulture.Name + " apt=" + System.Threading.Thread.CurrentThread.GetApartmentState());
                return new Rec("App");
            }
        }

        private static void Log(string s) { lock (Gate) { _log.WriteLine(s.Replace("\r", "\\r").Replace("\n", "\\n")); _log.Flush(); } }

        private static string Show(object o)
        {
            if (o == null) return "null";
            System.Management.Automation.PSObject ps = o as System.Management.Automation.PSObject;
            if (ps != null) o = ps.BaseObject;
            Rec r = o as Rec;
            if (r != null) return "<" + r._path + ">";
            if (o == Type.Missing) return "missing";
            object[,] m = o as object[,];
            if (m != null)
            {
                StringBuilder sb = new StringBuilder();
                sb.Append("[" + m.GetLength(0) + "x" + m.GetLength(1) + ":");
                for (int i = 0; i < m.GetLength(0); i++) { sb.Append("|"); for (int j = 0; j < m.GetLength(1); j++) { if (j > 0) sb.Append('\u241F'); sb.Append(Show(m[i, j])); } }
                return sb.Append("]").ToString();
            }
            IFormattable f = o as IFormattable;
            string t = o is double ? ((double)o).ToString("R", CultureInfo.InvariantCulture) : (f != null ? f.ToString(null, CultureInfo.InvariantCulture) : o.ToString());
            return o.GetType().Name + ":" + t;
        }

        private Rec Child(string key)
        {
            Rec c;
            if (!_child.TryGetValue(key, out c)) { c = new Rec(_path + "." + key); _child[key] = c; }
            return c;
        }

        private static int Number(string path)
        {
            int e = path.LastIndexOf(')'), s = path.LastIndexOf(':');
            int n;
            return s >= 0 && e > s && int.TryParse(path.Substring(s + 1, e - s - 1), out n) ? n : 1;
        }

        public override bool TryGetMember(GetMemberBinder binder, out object result)
        {
            string n = binder.Name;
            object v;
            if (_set.TryGetValue(n, out v)) result = v;
            else if (n == "Hwnd") result = 0;
            else if (n == "Version") result = "16.0";
            else if (n == "Count") result = _path.EndsWith("Worksheets", StringComparison.Ordinal) ? _sheets : 0;
            else if (n == "Left") result = 50.0 * Number(_path);
            else if (n == "Top") result = 15.5 * Number(_path);
            else if (n == "Width" || n == "Height") result = 640.0;
            else result = Child(n);
            Log("GET " + _path + "." + n + " -> " + Show(result));
            return true;
        }

        public override bool TrySetMember(SetMemberBinder binder, object value) { FakeSet(binder.Name, value); return true; }

        public void FakeSet(string name, object value)
        {
            Log("SET " + _path + "." + name + " = " + Show(value));
            System.Management.Automation.PSObject ps = value as System.Management.Automation.PSObject;
            if (value is object[,]) return;
            _set[name] = ps != null ? ps.BaseObject : value;
        }

        public override bool TryInvokeMember(InvokeMemberBinder binder, object[] args, out object result)
        {
            StringBuilder sb = new StringBuilder(binder.Name + "(");
            for (int i = 0; i < args.Length; i++) { if (i > 0) sb.Append(", "); sb.Append(Show(args[i])); }
            sb.Append(")");
            string call = sb.ToString();
            string log = call;
            if (binder.Name == "SaveAs")
            {
                string p = args[0].ToString();
                if (Environment.GetEnvironmentVariable("FAKEXL_FAIL") == "save") { Log("CALL " + _path + "." + log); throw new System.Runtime.InteropServices.COMException("disk full", unchecked((int)0x800A03EC)); }
                using (FileStream fs = new FileStream(p, FileMode.CreateNew))
                using (ZipArchive z = new ZipArchive(fs, ZipArchiveMode.Create))
                {
                    using (StreamWriter w = new StreamWriter(z.CreateEntry("xl/workbook.xml").Open(), new UTF8Encoding(false))) w.Write("<workbook><mc:AlternateContent><x15ac:absPath url=\"C:\\secret\\\"/></mc:AlternateContent><sheets/></workbook>");
                    using (StreamWriter w = new StreamWriter(z.CreateEntry("docProps/core.xml").Open(), new UTF8Encoding(false))) w.Write("<cp:coreProperties><dc:creator>a</dc:creator><cp:lastModifiedBy>runner secret</cp:lastModifiedBy></cp:coreProperties>");
                }
            }
            if (binder.Name == "Copy") _sheets++;
            if (binder.Name == "Delete") _sheets--;
            if (_path.EndsWith("Workbooks", StringComparison.Ordinal) && binder.Name == "Add") { _sheets = 1; _child.Clear(); }
            Log("CALL " + _path + "." + log);
            // Excel の型定義で戻り値がないメソッドは、何も返さない。
            if (binder.Name == "SaveAs" || binder.Name == "Close" || binder.Name == "Quit" || binder.Name == "Activate") { result = System.Management.Automation.Internal.AutomationNull.Value; return true; }
            result = call.Length > 200 ? Child(call.Substring(0, 200)) : Child(call);
            return true;
        }
    }
}
