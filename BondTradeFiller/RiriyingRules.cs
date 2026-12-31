using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Web.Script.Serialization;

namespace BondTradeFiller
{
    public class DispatchRule
    {
        public string name { get; set; }
        public List<string> keywords { get; set; }
        public string target_sheet { get; set; }
        public bool has_yield { get; set; }

        public DispatchRule()
        {
            name = "";
            keywords = new List<string>();
            target_sheet = "";
            has_yield = true;
        }

        public DispatchRule Clone()
        {
            return new DispatchRule
            {
                name = name ?? "",
                keywords = new List<string>(keywords ?? new List<string>()),
                target_sheet = target_sheet ?? "",
                has_yield = has_yield
            };
        }
    }

    public static class RiriyingRules
    {
        public static List<DispatchRule> CreateDefaultRules()
        {
            return new List<DispatchRule>
            {
                new DispatchRule { name = "稳裕系列", keywords = new List<string> { "稳裕" }, target_sheet = "稳裕汇总表", has_yield = false },
                new DispatchRule { name = "稳安系列", keywords = new List<string> { "稳安" }, target_sheet = "稳安汇总表", has_yield = false },
                new DispatchRule { name = "稳瑞系列", keywords = new List<string> { "稳瑞" }, target_sheet = "稳瑞汇总表", has_yield = false },
                new DispatchRule { name = "稳泰系列", keywords = new List<string> { "稳泰" }, target_sheet = "稳泰汇总表", has_yield = false },
                new DispatchRule { name = "安盈系列", keywords = new List<string> { "安盈" }, target_sheet = "安盈汇总表", has_yield = false },
                new DispatchRule { name = "多元策略系列", keywords = new List<string> { "多元策略" }, target_sheet = "多元策略汇总表", has_yield = false },
                new DispatchRule { name = "日日盈111", keywords = new List<string> { "日日盈111" }, target_sheet = "日日盈111汇总表", has_yield = true },
                new DispatchRule { name = "日日盈107", keywords = new List<string> { "日日盈107" }, target_sheet = "日日盈107汇总表", has_yield = true },
                new DispatchRule { name = "尊A326（特例归入日日盈示例）", keywords = new List<string> { "尊A326" }, target_sheet = "日日盈示例汇总表", has_yield = true },
                new DispatchRule
                {
                    name = "日日盈105/106/108/109/113、尊A、信盈策略1号",
                    keywords = new List<string> { "日日盈105", "日日盈106", "日日盈108", "日日盈109", "日日盈113", "尊A", "信盈策略1号" },
                    target_sheet = "日日盈108、109、信盈1、尊A汇总表",
                    has_yield = true
                },
                new DispatchRule { name = "日日盈示例（含“盈”兜底）", keywords = new List<string> { "盈" }, target_sheet = "日日盈示例汇总表", has_yield = true }
            };
        }

        public static string GetRulesPath()
        {
            return Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "rules.json");
        }

        public static List<DispatchRule> LoadRules(string customPath = null)
        {
            string path = string.IsNullOrEmpty(customPath) ? GetRulesPath() : customPath;
            if (!File.Exists(path))
            {
                return CreateDefaultRules();
            }

            try
            {
                string json = File.ReadAllText(path, Encoding.UTF8);
                JavaScriptSerializer ser = new JavaScriptSerializer();
                List<DispatchRule> parsed = ser.Deserialize<List<DispatchRule>>(json);
                if (parsed == null || parsed.Count == 0) return CreateDefaultRules();

                List<DispatchRule> clean = new List<DispatchRule>();
                foreach (DispatchRule item in parsed)
                {
                    if (item == null) continue;
                    List<string> kws = new List<string>();
                    if (item.keywords != null)
                    {
                        foreach (string k in item.keywords)
                        {
                            string tk = (k ?? "").Trim();
                            if (tk.Length > 0) kws.Add(tk);
                        }
                    }
                    clean.Add(new DispatchRule
                    {
                        name = (item.name ?? "").Trim(),
                        keywords = kws,
                        target_sheet = (item.target_sheet ?? "").Trim(),
                        has_yield = item.has_yield
                    });
                }
                return clean.Count > 0 ? clean : CreateDefaultRules();
            }
            catch
            {
                return CreateDefaultRules();
            }
        }

        public static string SaveRules(List<DispatchRule> rules, string customPath = null)
        {
            string path = string.IsNullOrEmpty(customPath) ? GetRulesPath() : customPath;
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("[");
            for (int i = 0; i < rules.Count; i++)
            {
                DispatchRule r = rules[i];
                sb.AppendLine("  {");
                sb.AppendFormat("    \"name\": {0},\r\n", JsonString(r.name ?? ""));
                sb.AppendLine("    \"keywords\": [");
                List<string> kws = r.keywords ?? new List<string>();
                for (int k = 0; k < kws.Count; k++)
                {
                    sb.AppendFormat("      {0}{1}\r\n", JsonString(kws[k]), k + 1 < kws.Count ? "," : "");
                }
                sb.AppendLine("    ],");
                sb.AppendFormat("    \"target_sheet\": {0},\r\n", JsonString(r.target_sheet ?? ""));
                sb.AppendFormat("    \"has_yield\": {0}\r\n", r.has_yield ? "true" : "false");
                sb.AppendFormat("  }}{0}\r\n", i + 1 < rules.Count ? "," : "");
            }
            sb.Append("]");
            File.WriteAllText(path, sb.ToString(), new UTF8Encoding(false));
            return path;
        }

        private static string JsonString(string s)
        {
            if (s == null) return "\"\"";
            StringBuilder sb = new StringBuilder("\"");
            foreach (char ch in s)
            {
                switch (ch)
                {
                    case '\\': sb.Append("\\\\"); break;
                    case '"': sb.Append("\\\""); break;
                    case '\r': sb.Append("\\r"); break;
                    case '\n': sb.Append("\\n"); break;
                    case '\t': sb.Append("\\t"); break;
                    default: sb.Append(ch); break;
                }
            }
            sb.Append('"');
            return sb.ToString();
        }

        public static bool MatchProduct(string productName, List<DispatchRule> rules, out string targetSheet, out bool hasYield)
        {
            targetSheet = "";
            hasYield = true;
            string text = (productName ?? "").Trim();
            if (string.IsNullOrEmpty(text) || rules == null) return false;

            foreach (DispatchRule rule in rules)
            {
                if (rule.keywords == null) continue;
                foreach (string kw in rule.keywords)
                {
                    if (!string.IsNullOrEmpty(kw) && text.IndexOf(kw, StringComparison.Ordinal) >= 0)
                    {
                        targetSheet = rule.target_sheet;
                        hasYield = rule.has_yield;
                        return true;
                    }
                }
            }
            return false;
        }
    }
}
