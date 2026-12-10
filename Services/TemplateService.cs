using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Security;
using System.Text;
using SalaryMail.Models;

namespace SalaryMail.Services
{
    /// <summary>
    /// 内置生成标准薪资模板 .xlsx（不依赖外部模板文件，也不依赖 Office）。
    /// </summary>
    public static class TemplateService
    {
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

            // 列宽：让打开后肉眼可读
            sbSheet.Append("<cols>");
            for (int i = 0; i < headers.Length; i++)
            {
                int width = i == 8 ? 26 : (i == 1 || i == 2 ? 12 : 11);
                sbSheet.Append("<col min=\"" + (i + 1) + "\" max=\"" + (i + 1) + "\" width=\"" + width + "\" customWidth=\"1\"/>");
            }
            sbSheet.Append("</cols>");

            sbSheet.Append("<sheetData>");
            AppendXmlRow(sbSheet, 1, headers, true);
            for (int r = 0; r < rows.Length; r++)
            {
                AppendXmlRow(sbSheet, r + 2, rows[r], false);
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
                    "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>" +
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
                    "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>" +
                    "</Relationships>");

                // 最小可用样式表：样式 0 = 默认，样式 1 = 表头加粗
                WriteZipEntry(zip, "xl/styles.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                    "<fonts count=\"2\">" +
                    "<font><sz val=\"11\"/><name val=\"宋体\"/></font>" +
                    "<font><b/><sz val=\"11\"/><name val=\"宋体\"/></font>" +
                    "</fonts>" +
                    "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>" +
                    "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>" +
                    "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
                    "<cellXfs count=\"2\">" +
                    "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>" +
                    "<xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/>" +
                    "</cellXfs>" +
                    "</styleSheet>");

                WriteZipEntry(zip, "xl/worksheets/sheet1.xml", sbSheet.ToString());
            }
        }

        private static void AppendXmlRow(StringBuilder sb, int rowNum, string[] cells, bool bold)
        {
            sb.Append("<row r=\"").Append(rowNum).Append("\">");
            for (int c = 0; c < cells.Length; c++)
            {
                string colName = GetExcelColumnName(c);
                string escaped = SecurityElement.Escape(cells[c] ?? string.Empty);
                sb.Append("<c r=\"").Append(colName).Append(rowNum).Append("\" t=\"inlineStr\"");
                if (bold) sb.Append(" s=\"1\"");
                sb.Append("><is><t>").Append(escaped).Append("</t></is></c>");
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
