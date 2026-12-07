using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Web.Script.Serialization;

namespace TeamTask
{
    /// <summary>Small JSON helpers over the framework's JavaScriptSerializer (no extra DLL to ship).</summary>
    public static class Json
    {
        private static JavaScriptSerializer New() => new JavaScriptSerializer { MaxJsonLength = 16 * 1024 * 1024 };

        public static string Serialize(object value) => New().Serialize(value);

        /// <summary>Parses a JSON object. Returns null when the text is not a JSON object.</summary>
        public static Dictionary<string, object> ParseObject(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return null;
            try
            {
                return New().DeserializeObject(text) as Dictionary<string, object>;
            }
            catch (ArgumentException)
            {
                return null;
            }
            catch (InvalidOperationException)
            {
                return null;
            }
        }

        public static string Str(Dictionary<string, object> o, string key)
        {
            if (o == null || !o.TryGetValue(key, out var v) || v == null) return null;
            return v as string ?? Convert.ToString(v, CultureInfo.InvariantCulture);
        }

        public static int? Int(Dictionary<string, object> o, string key)
        {
            if (o == null || !o.TryGetValue(key, out var v) || v == null) return null;
            try { return Convert.ToInt32(v, CultureInfo.InvariantCulture); }
            catch (FormatException) { return null; }
            catch (InvalidCastException) { return null; }
            catch (OverflowException) { return null; }
        }

        public static bool? Bool(Dictionary<string, object> o, string key)
        {
            if (o == null || !o.TryGetValue(key, out var v) || v == null) return null;
            return v as bool?;
        }

        public static Dictionary<string, object> Obj(Dictionary<string, object> o, string key)
        {
            if (o == null || !o.TryGetValue(key, out var v)) return null;
            return v as Dictionary<string, object>;
        }

        public static List<string> StrList(Dictionary<string, object> o, string key)
        {
            var list = new List<string>();
            if (o == null || !o.TryGetValue(key, out var v) || !(v is IEnumerable items) || v is string) return list;
            foreach (var item in items)
            {
                if (item is string s && s.Length > 0) list.Add(s);
            }
            return list;
        }
    }
}
