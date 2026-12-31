using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

namespace BondTradeFiller
{
    public class CounterpartyLookup
    {
        private readonly Dictionary<string, string> _traderCodeMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, string> _newDealerCodeMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, string> _oldDealerCodeMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, string> _fullNameToShortMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<string> _knownInstitutions = new HashSet<string>();

        public int InstitutionCount { get { return _knownInstitutions.Count; } }
        public int TraderCodeCount { get { return _traderCodeMap.Count; } }
        public int DealerCodeCount { get { return _newDealerCodeMap.Count; } }
        public string LoadedSource { get; private set; }

        public IEnumerable<string> KnownInstitutionsByLengthDesc
        {
            get { return _knownInstitutions.OrderByDescending(x => x.Length); }
        }

        public void Clear()
        {
            _traderCodeMap.Clear();
            _newDealerCodeMap.Clear();
            _oldDealerCodeMap.Clear();
            _fullNameToShortMap.Clear();
            _knownInstitutions.Clear();
            LoadedSource = "";
        }

        public string MapFullNameToShort(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return name;
            string shortName;
            if (_fullNameToShortMap.TryGetValue(name.Trim(), out shortName))
                return shortName;
            return name;
        }

        public void LoadFrom2DArray(object[,] values, string sourceLabel)
        {
            Clear();
            LoadedSource = sourceLabel;
            if (values == null) return;

            int rowMin = values.GetLowerBound(0);
            int rowMax = values.GetUpperBound(0);
            int colMin = values.GetLowerBound(1);
            int colMax = values.GetUpperBound(1);

            string hA = CleanCell(GetCell(values, rowMin, colMin, colMax));
            string hB = CleanCell(GetCell(values, rowMin, colMin + 1, colMax));
            bool isNew3ColFormat = hA.Contains("交易商") || hB.Contains("交易商代码");

            if (isNew3ColFormat)
            {
                // New format: Row 1 = 交易商 | 交易商代码 | 交易商全称; data starts Row 2
                for (int r = rowMin + 1; r <= rowMax; r++)
                {
                    string shortName = CleanCell(GetCell(values, r, colMin, colMax));     // Col A: 交易商
                    string dealerCode = CleanCell(GetCell(values, r, colMin + 1, colMax)); // Col B: 交易商代码 (5 digits)
                    string fullName = CleanCell(GetCell(values, r, colMin + 2, colMax));   // Col C: 交易商全称

                    if (string.IsNullOrEmpty(shortName) || shortName == "交易商" || shortName == "-") continue;

                    _knownInstitutions.Add(shortName);
                    RegisterNewDealer(dealerCode, shortName);
                    if (!string.IsNullOrEmpty(fullName) && !_fullNameToShortMap.ContainsKey(fullName))
                    {
                        _fullNameToShortMap[fullName] = shortName;
                    }
                }
            }
            else
            {
                // Legacy format: Row 1-2 header; Col B=证券公司, Col C=旧代码, Col D=新代码, Col E..N=交易员代码
                for (int r = rowMin + 2; r <= rowMax; r++)
                {
                    string inst = CleanCell(GetCell(values, r, colMin + 1, colMax)); // Col B
                    if (string.IsNullOrEmpty(inst) || inst == "证券公司" || inst == "-") continue;

                    _knownInstitutions.Add(inst);

                    string oldDealer = CleanCell(GetCell(values, r, colMin + 2, colMax)); // Col C
                    string newDealer = CleanCell(GetCell(values, r, colMin + 3, colMax)); // Col D

                    RegisterOldDealer(oldDealer, inst);
                    RegisterNewDealer(newDealer, inst);

                    for (int c = colMin + 4; c <= Math.Min(colMin + 13, colMax); c++)
                    {
                        string traderCode = CleanCell(GetCell(values, r, c, colMax));
                        RegisterTraderCode(traderCode, inst);
                    }
                }
            }
        }

        public bool LoadFromWorkbookFile(string filePath)
        {
            Clear();
            if (string.IsNullOrEmpty(filePath) || !File.Exists(filePath)) return false;

            try
            {
                using (FileStream fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Read))
                {
                    List<string> sharedStrings = ReadSharedStrings(zip);
                    string sheetPath = FindSheetPath(zip, SheetNames.FixedIncomePlatform);
                    if (string.IsNullOrEmpty(sheetPath)) return false;

                    ZipArchiveEntry entry = zip.GetEntry(sheetPath);
                    if (entry == null) return false;

                    bool? isNew3ColFormat = null;

                    using (Stream s = entry.Open())
                    using (XmlReader reader = XmlReader.Create(s))
                    {
                        int curRow = 0;
                        Dictionary<int, string> rowMap = new Dictionary<int, string>();

                        while (reader.Read())
                        {
                            if (reader.NodeType == XmlNodeType.Element && reader.Name == "row")
                            {
                                string rAttr = reader.GetAttribute("r");
                                int.TryParse(rAttr, out curRow);
                                rowMap.Clear();
                            }
                            else if (reader.NodeType == XmlNodeType.Element && reader.Name == "c")
                            {
                                string cellRef = reader.GetAttribute("r");
                                string tAttr = reader.GetAttribute("t");
                                int colIdx = ColumnNameToIndex(cellRef);

                                string rawVal = null;
                                using (XmlReader sub = reader.ReadSubtree())
                                {
                                    while (sub.Read())
                                    {
                                        if (sub.NodeType == XmlNodeType.Element && sub.Name == "v")
                                        {
                                            rawVal = sub.ReadElementContentAsString();
                                        }
                                        else if (sub.NodeType == XmlNodeType.Element && sub.Name == "t")
                                        {
                                            rawVal = sub.ReadElementContentAsString();
                                        }
                                    }
                                }

                                if (rawVal != null)
                                {
                                    string val = rawVal;
                                    if (tAttr == "s")
                                    {
                                        int ssIdx;
                                        if (int.TryParse(rawVal, out ssIdx) && ssIdx >= 0 && ssIdx < sharedStrings.Count)
                                        {
                                            val = sharedStrings[ssIdx];
                                        }
                                    }
                                    rowMap[colIdx] = val;
                                }
                            }
                            else if (reader.NodeType == XmlNodeType.EndElement && reader.Name == "row")
                            {
                                if (curRow == 1)
                                {
                                    string h1 = rowMap.ContainsKey(1) ? CleanCell(rowMap[1]) : "";
                                    string h2 = rowMap.ContainsKey(2) ? CleanCell(rowMap[2]) : "";
                                    isNew3ColFormat = h1.Contains("交易商") || h2.Contains("交易商代码");
                                    continue;
                                }

                                if (isNew3ColFormat == true)
                                {
                                    if (curRow >= 2)
                                    {
                                        string shortName = rowMap.ContainsKey(1) ? CleanCell(rowMap[1]) : "";
                                        string dealerCode = rowMap.ContainsKey(2) ? CleanCell(rowMap[2]) : "";
                                        string fullName = rowMap.ContainsKey(3) ? CleanCell(rowMap[3]) : "";

                                        if (!string.IsNullOrEmpty(shortName) && shortName != "交易商" && shortName != "-")
                                        {
                                            _knownInstitutions.Add(shortName);
                                            RegisterNewDealer(dealerCode, shortName);
                                            if (!string.IsNullOrEmpty(fullName) && !_fullNameToShortMap.ContainsKey(fullName))
                                            {
                                                _fullNameToShortMap[fullName] = shortName;
                                            }
                                        }
                                    }
                                }
                                else if (curRow >= 3)
                                {
                                    string inst;
                                    if (rowMap.TryGetValue(2, out inst))
                                    {
                                        inst = CleanCell(inst);
                                        if (!string.IsNullOrEmpty(inst) && inst != "证券公司" && inst != "-")
                                        {
                                            _knownInstitutions.Add(inst);
                                            string oldDealer, newDealer;
                                            if (rowMap.TryGetValue(3, out oldDealer)) RegisterOldDealer(CleanCell(oldDealer), inst);
                                            if (rowMap.TryGetValue(4, out newDealer)) RegisterNewDealer(CleanCell(newDealer), inst);

                                            for (int c = 5; c <= 14; c++)
                                            {
                                                string tc;
                                                if (rowMap.TryGetValue(c, out tc)) RegisterTraderCode(CleanCell(tc), inst);
                                            }
                                        }
                                    }
                                }
                            }
                        }
                    }
                }

                LoadedSource = Path.GetFileName(filePath) + " (文件直读)";
                return true;
            }
            catch
            {
                return false;
            }
        }

        public LookupResult LookupByCode(string rawCode)
        {
            if (string.IsNullOrWhiteSpace(rawCode))
                return new LookupResult { Found = false };

            string code = rawCode.Trim().Replace("\u00A0", "").Replace("\u3000", "");
            string inst;

            // 1. Primary standard: "i02" followed by 5-digit dealer code (e.g. i020067506 -> 00675, i029906502 -> 99065)
            Match mI02 = Regex.Match(code, @"^[iI]02(\d{5})");
            if (mI02.Success)
            {
                string dealer5 = mI02.Groups[1].Value;
                if (_newDealerCodeMap.TryGetValue(dealer5, out inst))
                {
                    return new LookupResult
                    {
                        Found = true,
                        InstitutionName = inst,
                        MatchDetail = string.Format("固收平台匹配(i02+{0}->{1})", dealer5, inst)
                    };
                }
            }

            // 2. Exact trader code match (legacy format support)
            if (_traderCodeMap.TryGetValue(code, out inst))
            {
                return new LookupResult
                {
                    Found = true,
                    InstitutionName = inst,
                    MatchDetail = string.Format("固收平台精确匹配({0}->{1})", code, inst)
                };
            }

            // 3. General 10-char iXX + 5-digit dealer code + 2-digit seq
            Match mNew = Regex.Match(code, @"^[iI]\d{2}(\d{5})\d{2}$");
            if (mNew.Success)
            {
                string dealer5 = mNew.Groups[1].Value;
                if (_newDealerCodeMap.TryGetValue(dealer5, out inst))
                {
                    return new LookupResult
                    {
                        Found = true,
                        InstitutionName = inst,
                        MatchDetail = string.Format("固收平台交易商匹配({0}->{1})", dealer5, inst)
                    };
                }
            }

            // 4. Old trader code: Z + 3-digit dealer code + 2-digit seq
            Match mOld = Regex.Match(code, @"^[zZ](\d{3})\d{2}$");
            if (mOld.Success)
            {
                string dealer3 = mOld.Groups[1].Value;
                if (_oldDealerCodeMap.TryGetValue(dealer3, out inst))
                {
                    return new LookupResult
                    {
                        Found = true,
                        InstitutionName = inst,
                        MatchDetail = string.Format("固收平台旧代码匹配({0}->{1})", dealer3, inst)
                    };
                }
            }

            // 5. Direct 5-digit dealer code
            if (Regex.IsMatch(code, @"^\d{5}$") && _newDealerCodeMap.TryGetValue(code, out inst))
            {
                return new LookupResult
                {
                    Found = true,
                    InstitutionName = inst,
                    MatchDetail = string.Format("固收平台交易商匹配({0}->{1})", code, inst)
                };
            }

            return new LookupResult { Found = false };
        }

        private void RegisterOldDealer(string code, string inst)
        {
            if (string.IsNullOrEmpty(code) || code == "-") return;
            if (Regex.IsMatch(code, @"^\d+$") && code.Length < 3)
                code = code.PadLeft(3, '0');
            if (!_oldDealerCodeMap.ContainsKey(code))
                _oldDealerCodeMap[code] = inst;
        }

        private void RegisterNewDealer(string code, string inst)
        {
            if (string.IsNullOrEmpty(code) || code == "-") return;
            if (Regex.IsMatch(code, @"^\d+$") && code.Length < 5)
                code = code.PadLeft(5, '0');
            if (!_newDealerCodeMap.ContainsKey(code))
                _newDealerCodeMap[code] = inst;
        }

        private void RegisterTraderCode(string code, string inst)
        {
            if (string.IsNullOrEmpty(code) || code == "-") return;
            if (!_traderCodeMap.ContainsKey(code))
                _traderCodeMap[code] = inst;
        }

        private static object GetCell(object[,] values, int r, int c, int colMax)
        {
            if (c > colMax) return null;
            return values[r, c];
        }

        private static string CleanCell(object val)
        {
            if (val == null) return "";
            string s;
            if (val is double)
            {
                double d = (double)val;
                if (Math.Abs(d - Math.Round(d)) < 1e-9)
                    s = ((long)Math.Round(d)).ToString();
                else
                    s = d.ToString();
            }
            else
            {
                s = val.ToString();
            }
            return s.Replace("\u00A0", " ").Replace("\u3000", " ").Trim();
        }

        private static List<string> ReadSharedStrings(ZipArchive zip)
        {
            List<string> list = new List<string>();
            ZipArchiveEntry entry = zip.GetEntry("xl/sharedStrings.xml");
            if (entry == null) return list;

            XmlDocument doc = new XmlDocument();
            using (Stream s = entry.Open())
            {
                doc.Load(s);
            }

            XmlNamespaceManager ns = new XmlNamespaceManager(doc.NameTable);
            ns.AddNamespace("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main");
            XmlNodeList siNodes = doc.SelectNodes("//x:si", ns);
            if (siNodes == null) return list;

            foreach (XmlNode si in siNodes)
            {
                StringBuilder sb = new StringBuilder();
                XmlNodeList tNodes = si.SelectNodes(".//x:t", ns);
                if (tNodes != null)
                {
                    foreach (XmlNode t in tNodes) sb.Append(t.InnerText);
                }
                list.Add(sb.ToString());
            }
            return list;
        }

        private static string FindSheetPath(ZipArchive zip, string targetSheetName)
        {
            ZipArchiveEntry wbEntry = zip.GetEntry("xl/workbook.xml");
            ZipArchiveEntry relsEntry = zip.GetEntry("xl/_rels/workbook.xml.rels");
            if (wbEntry == null || relsEntry == null) return null;

            XmlDocument wbDoc = new XmlDocument();
            using (Stream s = wbEntry.Open()) wbDoc.Load(s);

            XmlDocument relsDoc = new XmlDocument();
            using (Stream s = relsEntry.Open()) relsDoc.Load(s);

            Dictionary<string, string> relMap = new Dictionary<string, string>();
            foreach (XmlNode rel in relsDoc.DocumentElement.ChildNodes)
            {
                if (rel.Attributes != null && rel.Attributes["Id"] != null && rel.Attributes["Target"] != null)
                {
                    relMap[rel.Attributes["Id"].Value] = rel.Attributes["Target"].Value;
                }
            }

            XmlNamespaceManager ns = new XmlNamespaceManager(wbDoc.NameTable);
            ns.AddNamespace("x", "http://schemas.openxmlformats.org/spreadsheetml/2006/main");
            ns.AddNamespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");

            XmlNodeList sheets = wbDoc.SelectNodes("//x:sheets/x:sheet", ns);
            if (sheets == null) return null;

            foreach (XmlNode sheet in sheets)
            {
                if (sheet.Attributes["name"] != null && sheet.Attributes["name"].Value == targetSheetName)
                {
                    XmlAttribute rId = sheet.Attributes["r:id"];
                    if (rId != null && relMap.ContainsKey(rId.Value))
                    {
                        string target = relMap[rId.Value].TrimStart('/');
                        if (!target.StartsWith("xl/", StringComparison.OrdinalIgnoreCase))
                            target = "xl/" + target;
                        return target;
                    }
                }
            }
            return null;
        }

        private static int ColumnNameToIndex(string cellRef)
        {
            if (string.IsNullOrEmpty(cellRef)) return 0;
            int col = 0;
            for (int i = 0; i < cellRef.Length; i++)
            {
                char ch = cellRef[i];
                if (ch >= 'A' && ch <= 'Z')
                    col = col * 26 + (ch - 'A' + 1);
                else if (ch >= 'a' && ch <= 'z')
                    col = col * 26 + (ch - 'a' + 1);
                else
                    break;
            }
            return col;
        }
    }
}
