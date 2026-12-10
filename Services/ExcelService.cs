using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using ExcelDataReader;
using SalaryMail.Models;

namespace SalaryMail.Services
{
    public sealed class ExcelSheetInfo
    {
        public int Index { get; set; }
        public string Name { get; set; }
        public override string ToString() { return Name; }
    }

    public sealed class ExcelReadResult
    {
        public CacheData Data { get; set; }
        public List<string> Warnings { get; } = new List<string>();
    }

    public static class ExcelService
    {
        /// <summary>
        /// 读取工作簿中所有工作表名称（用于让用户选择从哪个 sheet 取数）。
        /// 原版固定读第一个 sheet，遇到"封面页/说明页"在前的工作簿就会读不到数据。
        /// </summary>
        public static List<ExcelSheetInfo> ListSheets(string filePath)
        {
            var list = new List<ExcelSheetInfo>();
            using (var stream = OpenRead(filePath))
            using (var reader = ExcelReaderFactory.CreateReader(stream, BuildConfig()))
            {
                int i = 0;
                do
                {
                    list.Add(new ExcelSheetInfo { Index = i, Name = string.IsNullOrWhiteSpace(reader.Name) ? ("Sheet" + (i + 1)) : reader.Name });
                    i++;
                }
                while (reader.NextResult() && i < 200);
            }
            return list;
        }

        private static FileStream OpenRead(string filePath)
        {
            // 允许在 Excel/WPS 打开文件时也能只读加载
            return File.Open(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        }

        private static ExcelReaderConfiguration BuildConfig()
        {
            return new ExcelReaderConfiguration
            {
                // 老式 .xls 的中文乱码兜底
                FallbackEncoding = System.Text.Encoding.GetEncoding(936),
                LeaveOpen = false
            };
        }

        /// <summary>
        /// 读取指定工作表。sheetIndex &lt; 0 表示自动挑选第一个"有数据"的工作表。
        /// </summary>
        public static ExcelReadResult ReadExcel(string filePath, int sheetIndex)
        {
            var result = new ExcelReadResult();

            using (var stream = OpenRead(filePath))
            using (var reader = ExcelReaderFactory.CreateReader(stream, BuildConfig()))
            {
                int idx = 0;
                bool positioned = false;

                do
                {
                    if (sheetIndex < 0)
                    {
                        // 自动模式：取第一个能读出数据的 sheet
                        var probe = TryReadCurrentSheet(reader, result.Warnings);
                        if (probe != null && probe.Employees.Count > 0)
                        {
                            probe.SheetName = string.IsNullOrWhiteSpace(reader.Name) ? ("Sheet" + (idx + 1)) : reader.Name;
                            probe.SourceFile = filePath;
                            probe.CreatedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
                            result.Data = probe;
                            positioned = true;
                            break;
                        }
                    }
                    else if (idx == sheetIndex)
                    {
                        var data = TryReadCurrentSheet(reader, result.Warnings) ?? new CacheData();
                        data.SheetName = string.IsNullOrWhiteSpace(reader.Name) ? ("Sheet" + (idx + 1)) : reader.Name;
                        data.SourceFile = filePath;
                        data.CreatedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss");
                        result.Data = data;
                        positioned = true;
                        break;
                    }

                    idx++;
                }
                while (reader.NextResult() && idx < 200);

                if (!positioned)
                {
                    result.Warnings.Add("未找到指定的工作表，已按空表处理。");
                    result.Data = new CacheData { SourceFile = filePath };
                }
            }

            return result;
        }

        /// <summary>读取当前 sheet 的全部内容；空表返回 null。</summary>
        private static CacheData TryReadCurrentSheet(IExcelDataReader reader, List<string> warnings)
        {
            // 1) 先整体读入内存，便于自动识别表头行
            var rawRows = new List<object[]>();
            var numFmts = new List<string[]>();
            const int MaxRows = 200000;

            while (reader.Read())
            {
                int fc = reader.FieldCount;
                var row = new object[fc];
                var fmts = new string[fc];
                for (int c = 0; c < fc; c++)
                {
                    row[c] = reader.GetValue(c);
                    fmts[c] = reader.GetNumberFormatString(c);
                }
                rawRows.Add(row);
                numFmts.Add(fmts);
                if (rawRows.Count >= MaxRows)
                {
                    warnings.Add("数据行超过 " + MaxRows + " 行，已截断。");
                    break;
                }
            }

            if (rawRows.Count == 0) return null;

            // 2) 识别表头行：跳过开头的空行/标题行
            int headerRow = DetectHeaderRow(rawRows);
            if (headerRow > 0)
            {
                warnings.Add("已自动跳过前 " + headerRow + " 行（标题/空行），从第 " + (headerRow + 1) + " 行作为表头。");
            }

            // 3) 生成列名
            var headers = new List<string>();
            var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            int colCount = rawRows[headerRow].Length;

            for (int c = 0; c < colCount; c++)
            {
                string header = (rawRows[headerRow][c]?.ToString() ?? string.Empty).Trim();
                if (string.IsNullOrEmpty(header)) header = "列" + (c + 1);

                string uniqueName = header;
                int suffix = 2;
                while (usedNames.Contains(uniqueName)) uniqueName = header + "_" + suffix++;
                usedNames.Add(uniqueName);
                headers.Add(uniqueName);
            }

            // 去掉尾部完全空白的列
            var keep = new List<int>();
            for (int c = 0; c < headers.Count; c++)
            {
                bool anyValue = rawRows.Skip(headerRow + 1).Take(500)
                    .Any(r => c < r.Length && !IsBlank(r[c]));
                if (anyValue || !headers[c].StartsWith("列")) keep.Add(c);
            }
            if (keep.Count == 0) keep = Enumerable.Range(0, headers.Count).ToList();

            var columns = keep.Select(i => headers[i]).ToList();

            // 4) 生成数据行
            var data = new CacheData { Columns = columns };
            int rowIndex = 0;

            for (int r = headerRow + 1; r < rawRows.Count; r++)
            {
                var emp = new EmployeeRecord { Index = rowIndex };
                bool hasAnyValue = false;

                foreach (int c in keep)
                {
                    string text = FormatCellValue(c < rawRows[r].Length ? rawRows[r][c] : null,
                                                  c < numFmts[r].Length ? numFmts[r][c] : null);
                    if (!string.IsNullOrWhiteSpace(text)) hasAnyValue = true;
                    emp.Fields[headers[c]] = text;
                }

                if (hasAnyValue)
                {
                    data.Employees.Add(emp);
                    rowIndex++;
                }
            }

            return data;
        }

        /// <summary>
        /// 表头行识别：第一行至少有 2 个非空单元格即认为是表头；
        /// 否则向下找，最多找 20 行。
        /// </summary>
        private static int DetectHeaderRow(List<object[]> rows)
        {
            int limit = Math.Min(rows.Count, 20);
            for (int r = 0; r < limit; r++)
            {
                int nonEmpty = rows[r].Count(v => !IsBlank(v));
                if (nonEmpty >= 2) return r;
            }
            return 0;
        }

        private static bool IsBlank(object v)
        {
            if (v == null || v == DBNull.Value) return true;
            string s = v as string;
            return s != null && s.Trim().Length == 0;
        }

        /// <summary>把单元格值格式化为展示文本（尽量贴近 Excel 里的显示效果）。</summary>
        public static string FormatCellValue(object val, string numFmt)
        {
            if (val == null || val == DBNull.Value) return string.Empty;

            // 文本格式：原样返回，避免 "0001" 变成 1
            if (val is string s0)
            {
                return s0.Trim();
            }

            if (val is DateTime dt)
            {
                if (dt.Year == 1899 && dt.Month == 12 && dt.Day == 31)
                    return dt.ToString("HH:mm:ss", CultureInfo.InvariantCulture);
                if (dt.Hour == 0 && dt.Minute == 0 && dt.Second == 0)
                    return dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
                return dt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
            }

            if (val is double d)
            {
                if (double.IsNaN(d) || double.IsInfinity(d)) return string.Empty;
                if (Math.Abs(d) >= 1e28) return d.ToString(CultureInfo.InvariantCulture);

                // 转为 decimal 可消除 3121.0000000000005 这类二进制浮点误差
                decimal dec;
                try { dec = Convert.ToDecimal(d); }
                catch { return d.ToString(CultureInfo.InvariantCulture); }

                string fmt = (numFmt ?? string.Empty).Split(';')[0];
                fmt = Regex.Replace(fmt, "\"[^\"]*\"|\\[[^\\]]*\\]", string.Empty);

                if (fmt.Contains("%"))
                {
                    return (dec * 100m).ToString(BuildDecimalPattern(fmt), CultureInfo.InvariantCulture) + "%";
                }

                if (fmt.Contains("."))
                {
                    string decPattern = BuildDecimalPattern(fmt);
                    if (fmt.Contains(",")) decPattern = "#,##" + decPattern;
                    return dec.ToString(decPattern, CultureInfo.InvariantCulture);
                }

                // 整数型数字（工号、序号）不要带小数点
                return dec == decimal.Truncate(dec)
                    ? dec.ToString("0", CultureInfo.InvariantCulture)
                    : dec.ToString("0.############################", CultureInfo.InvariantCulture);
            }

            if (val is bool b) return b ? "是" : "否";
            if (val is decimal m)
            {
                return m == decimal.Truncate(m)
                    ? m.ToString("0", CultureInfo.InvariantCulture)
                    : m.ToString("0.############################", CultureInfo.InvariantCulture);
            }

            return (val.ToString() ?? string.Empty).Trim();
        }

        private static string BuildDecimalPattern(string fmtPart)
        {
            int dotIdx = fmtPart.IndexOf('.');
            if (dotIdx < 0) return "0.############################";

            string afterDot = fmtPart.Substring(dotIdx + 1);
            int zeros = 0, hashes = 0;
            foreach (char ch in afterDot)
            {
                if (ch == '0') zeros++;
                else if (ch == '#') hashes++;
                else if (ch != '_' && ch != ' ') break;
            }

            zeros = Math.Min(zeros, 6);
            hashes = Math.Min(hashes, 6);
            if (zeros == 0 && hashes == 0) return "0.############################";
            return "0." + new string('0', zeros) + new string('#', hashes);
        }
    }
}
