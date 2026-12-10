using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Security;
using System.Text;
using System.Text.RegularExpressions;
using ExcelDataReader;
using SalaryMail.Models;

namespace SalaryMail.Services
{
    public static class ExcelService
    {
        public static CacheData ReadExcel(string filePath)
        {
            var result = new CacheData();

            // 允许在 Excel/WPS 打开文件时也能只读加载
            using (var stream = File.Open(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var reader = ExcelReaderFactory.CreateReader(stream))
            {
                if (!reader.Read())
                {
                    return result;
                }

                // 读取第一行作为表头
                var rawHeaders = new List<string>();
                var usedNames = new HashSet<string>();
                int colCount = reader.FieldCount;

                for (int c = 0; c < colCount; c++)
                {
                    string header = (reader.GetValue(c)?.ToString() ?? string.Empty).Trim();
                    if (string.IsNullOrEmpty(header))
                    {
                        header = "列" + (c + 1);
                    }
                    // 防止重复列名
                    string uniqueName = header;
                    int suffix = 2;
                    while (usedNames.Contains(uniqueName))
                    {
                        uniqueName = header + "_" + suffix++;
                    }
                    usedNames.Add(uniqueName);
                    rawHeaders.Add(uniqueName);
                }

                // 去除末尾空生成的占位列（如果原始表头后面是全空列）
                while (rawHeaders.Count > 0 && rawHeaders[rawHeaders.Count - 1].StartsWith("列") &&
                       reader.GetValue(rawHeaders.Count - 1) == null)
                {
                    rawHeaders.RemoveAt(rawHeaders.Count - 1);
                }

                result.Columns = rawHeaders;

                int rowIndex = 0;
                while (reader.Read())
                {
                    var emp = new EmployeeRecord { Index = rowIndex };
                    bool hasAnyValue = false;

                    for (int c = 0; c < rawHeaders.Count; c++)
                    {
                        object val = c < reader.FieldCount ? reader.GetValue(c) : null;
                        string fmt = c < reader.FieldCount ? reader.GetNumberFormatString(c) : null;
                        string text = FormatCellValue(val, fmt);
                        if (!string.IsNullOrWhiteSpace(text))
                        {
                            hasAnyValue = true;
                        }
                        emp.Fields[rawHeaders[c]] = text;
                    }

                    if (hasAnyValue)
                    {
                        result.Employees.Add(emp);
                        rowIndex++;
                    }
                }
            }

            return result;
        }

        private static string FormatCellValue(object val, string numFmt)
        {
            if (val == null || val == DBNull.Value)
            {
                return string.Empty;
            }

            if (val is DateTime dt)
            {
                if (dt.Year == 1899 && dt.Month == 12 && dt.Day == 31)
                {
                    return dt.ToString("HH:mm:ss", CultureInfo.InvariantCulture);
                }
                if (dt.Hour == 0 && dt.Minute == 0 && dt.Second == 0)
                {
                    return dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
                }
                return dt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
            }

            if (val is double d)
            {
                if (double.IsNaN(d) || double.IsInfinity(d))
                {
                    return string.Empty;
                }

                if (Math.Abs(d) < 1e28)
                {
                    // 转为 decimal 可消除 3121.0000000000005 这类二进制浮点误差
                    decimal dec = Convert.ToDecimal(d);
                    string fmt = (numFmt ?? string.Empty).Split(';')[0];
                    fmt = Regex.Replace(fmt, "\"[^\"]*\"|\\[[^\\]]*\\]", "");

                    if (fmt.Contains("%"))
                    {
                        string decPattern = BuildDecimalPattern(fmt);
                        return (dec * 100m).ToString(decPattern, CultureInfo.InvariantCulture) + "%";
                    }

                    if (fmt.Contains("."))
                    {
                        string decPattern = BuildDecimalPattern(fmt);
                        if (fmt.Contains(","))
                        {
                            decPattern = "#,##" + decPattern;
                        }
                        return dec.ToString(decPattern, CultureInfo.InvariantCulture);
                    }

                    return dec.ToString("0.############################", CultureInfo.InvariantCulture);
                }

                return d.ToString(CultureInfo.InvariantCulture);
            }

            if (val is bool b)
            {
                return b ? "是" : "否";
            }

            return val.ToString().Trim();
        }

        private static string BuildDecimalPattern(string fmtPart)
        {
            int dotIdx = fmtPart.IndexOf('.');
            if (dotIdx < 0) return "0.############################";

            string afterDot = fmtPart.Substring(dotIdx + 1);
            int zeros = 0;
            int hashes = 0;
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

        /// <summary>
        /// 内置生成标准薪资模板 .xlsx（无需外带静态模板文件）
        /// </summary>
        public static void CreateTemplateXlsx(string savePath)
        {
            string[] headers = { "序号", "姓名", "部门", "基本工资", "岗位工资", "绩效奖金", "个人社保扣款", "实发合计", "邮箱" };
            string[][] rows =
            {
                new[] { "1", "张三", "技术部", "8000.00", "2000.00", "1500.00", "850.00", "10650.00", "zhangsan@example.com" },
                new[] { "2", "李四", "市场部", "7000.00", "1800.00", "1200.00", "750.00", "9250.00", "lisi@example.com" }
            };

            var sbSheet = new StringBuilder();
            sbSheet.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            sbSheet.Append("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
            sbSheet.Append("<sheetData>");
            AppendXmlRow(sbSheet, 1, headers);
            for (int r = 0; r < rows.Length; r++)
            {
                AppendXmlRow(sbSheet, r + 2, rows[r]);
            }
            sbSheet.Append("</sheetData></worksheet>");

            if (File.Exists(savePath)) File.Delete(savePath);

            using (var zip = ZipFile.Open(savePath, ZipArchiveMode.Create))
            {
                WriteZipEntry(zip, "[Content_Types].xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                    "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                    "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                    "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
                    "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" +
                    "</Types>");

                WriteZipEntry(zip, "_rels/.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                    "</Relationships>");

                WriteZipEntry(zip, "xl/workbook.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                    "<sheets><sheet name=\"工资表\" sheetId=\"1\" r:id=\"rId1\"/></sheets>" +
                    "</workbook>");

                WriteZipEntry(zip, "xl/_rels/workbook.xml.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                    "</Relationships>");

                WriteZipEntry(zip, "xl/worksheets/sheet1.xml", sbSheet.ToString());
            }
        }

        private static void AppendXmlRow(StringBuilder sb, int rowNum, string[] cells)
        {
            sb.Append($"<row r=\"{rowNum}\">");
            for (int c = 0; c < cells.Length; c++)
            {
                string colName = GetExcelColumnName(c);
                string escaped = SecurityElement.Escape(cells[c] ?? string.Empty);
                sb.Append($"<c r=\"{colName}{rowNum}\" t=\"inlineStr\"><is><t>{escaped}</t></is></c>");
            }
            sb.Append("</row>");
        }

        private static string GetExcelColumnName(int index)
        {
            string name = string.Empty;
            int n = index;
            while (n >= 0)
            {
                name = (char)('A' + (n % 26)) + name;
                n = (n / 26) - 1;
            }
            return name;
        }

        private static void WriteZipEntry(ZipArchive zip, string entryName, string content)
        {
            var entry = zip.CreateEntry(entryName);
            using (var writer = new StreamWriter(entry.Open(), new UTF8Encoding(false)))
            {
                writer.Write(content);
            }
        }
    }
}
