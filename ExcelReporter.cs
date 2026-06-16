using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;

namespace SmartDocOrganizer
{
    /// <summary>
    /// Generates a proper .xlsx file (Open XML) with no third-party libraries.
    /// Sheet 1 – Detail Log  (one row per attachment, colour-coded by status)
    /// Sheet 2 – Summary     (counts per status + run timestamp)
    /// </summary>
    public static class ExcelReporter
    {
        private const string S_OK       = "Copied Successfully";
        private const string S_DUPE     = "Already Copied — Skipped";
        private const string S_MISSING  = "In DB — File Not Found";
        private const string S_ORPHAN   = "In Folder — Not in DB";
        private const string S_DRYRUN   = "Dry Run";
        private const string S_ERR_DB   = "Error — DB Failure";
        private const string S_ERR_COPY = "Error — Copy Failed";

        // fill indices in styles.xml (0-based, after the two mandatory fills)
        //  2=header(navy)  3=green  4=cyan  5=orange  6=yellow  7=red  8=gray
        private static int StyleOf(string status) => status switch
        {
            S_OK       => 3,
            S_DUPE     => 4,
            S_MISSING  => 5,
            S_ORPHAN   => 6,
            S_ERR_DB   => 7,
            S_ERR_COPY => 7,
            S_DRYRUN   => 8,
            _           => 0
        };

        public static void Generate(List<ReportRow> rows, string filePath)
        {
            string dir = Path.GetDirectoryName(filePath);
            if (!string.IsNullOrWhiteSpace(dir) && !Directory.Exists(dir))
                Directory.CreateDirectory(dir);

            using var fs  = new FileStream(filePath, FileMode.Create, FileAccess.Write);
            using var zip = new ZipArchive(fs, ZipArchiveMode.Create, leaveOpen: true);

            Add(zip, "[Content_Types].xml",            ContentTypes());
            Add(zip, "_rels/.rels",                    RootRels());
            Add(zip, "xl/workbook.xml",                Workbook());
            Add(zip, "xl/_rels/workbook.xml.rels",     WorkbookRels());
            Add(zip, "xl/styles.xml",                  Styles());
            Add(zip, "xl/worksheets/sheet1.xml",       DetailSheet(rows));
            Add(zip, "xl/worksheets/sheet2.xml",       SummarySheet(rows));
        }

        // ── Zip helper ────────────────────────────────────────────────────────
        private static void Add(ZipArchive zip, string name, string xml)
        {
            var entry = zip.CreateEntry(name, CompressionLevel.Optimal);
            using var w = new StreamWriter(entry.Open(), new UTF8Encoding(false));
            w.Write(xml);
        }

        // ── Package parts ─────────────────────────────────────────────────────
        private static string ContentTypes() => @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types"">
  <Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/>
  <Default Extension=""xml""  ContentType=""application/xml""/>
  <Override PartName=""/xl/workbook.xml""          ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml""/>
  <Override PartName=""/xl/worksheets/sheet1.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml""/>
  <Override PartName=""/xl/worksheets/sheet2.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml""/>
  <Override PartName=""/xl/styles.xml""            ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml""/>
</Types>";

        private static string RootRels() => @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">
  <Relationship Id=""rId1""
    Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument""
    Target=""xl/workbook.xml""/>
</Relationships>";

        private static string Workbook() => @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<workbook xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main""
          xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships"">
  <sheets>
    <sheet name=""Detail Log"" sheetId=""1"" r:id=""rId1""/>
    <sheet name=""Summary""    sheetId=""2"" r:id=""rId2""/>
  </sheets>
</workbook>";

        private static string WorkbookRels() => @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">
  <Relationship Id=""rId1""
    Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet""
    Target=""worksheets/sheet1.xml""/>
  <Relationship Id=""rId2""
    Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet""
    Target=""worksheets/sheet2.xml""/>
  <Relationship Id=""rId3""
    Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles""
    Target=""styles.xml""/>
</Relationships>";

        private static string Styles() => @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<styleSheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"">
  <fonts count=""3"">
    <font><sz val=""10""/><name val=""Calibri""/></font>
    <font><b/><sz val=""10""/><color rgb=""FFFFFFFF""/><name val=""Calibri""/></font>
    <font><b/><sz val=""10""/><name val=""Calibri""/></font>
  </fonts>
  <fills count=""9"">
    <fill><patternFill patternType=""none""/></fill>
    <fill><patternFill patternType=""gray125""/></fill>
    <fill><patternFill patternType=""solid""><fgColor rgb=""FF1E3C72""/></patternFill></fill>
    <fill><patternFill patternType=""solid""><fgColor rgb=""FFC6EFCE""/></patternFill></fill>
    <fill><patternFill patternType=""solid""><fgColor rgb=""FFB8E4E8""/></patternFill></fill>
    <fill><patternFill patternType=""solid""><fgColor rgb=""FFFCE4C8""/></patternFill></fill>
    <fill><patternFill patternType=""solid""><fgColor rgb=""FFFFF2CC""/></patternFill></fill>
    <fill><patternFill patternType=""solid""><fgColor rgb=""FFFFC7CE""/></patternFill></fill>
    <fill><patternFill patternType=""solid""><fgColor rgb=""FFE0E0E0""/></patternFill></fill>
  </fills>
  <borders count=""2"">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left   style=""thin""><color rgb=""FFA0A0A0""/></left>
      <right  style=""thin""><color rgb=""FFA0A0A0""/></right>
      <top    style=""thin""><color rgb=""FFA0A0A0""/></top>
      <bottom style=""thin""><color rgb=""FFA0A0A0""/></bottom>
    </border>
  </borders>
  <cellStyleXfs count=""1""><xf numFmtId=""0"" fontId=""0"" fillId=""0"" borderId=""0""/></cellStyleXfs>
  <cellXfs count=""10"">
    <xf numFmtId=""0""  fontId=""0"" fillId=""0"" borderId=""1"" xfId=""0""/>
    <xf numFmtId=""0""  fontId=""1"" fillId=""2"" borderId=""1"" xfId=""0"" applyFont=""1"" applyFill=""1""><alignment horizontal=""center""/></xf>
    <xf numFmtId=""14"" fontId=""0"" fillId=""0"" borderId=""1"" xfId=""0"" applyNumberFormat=""1""/>
    <xf numFmtId=""0""  fontId=""0"" fillId=""3"" borderId=""1"" xfId=""0"" applyFill=""1""/>
    <xf numFmtId=""0""  fontId=""0"" fillId=""4"" borderId=""1"" xfId=""0"" applyFill=""1""/>
    <xf numFmtId=""0""  fontId=""0"" fillId=""5"" borderId=""1"" xfId=""0"" applyFill=""1""/>
    <xf numFmtId=""0""  fontId=""0"" fillId=""6"" borderId=""1"" xfId=""0"" applyFill=""1""/>
    <xf numFmtId=""0""  fontId=""0"" fillId=""7"" borderId=""1"" xfId=""0"" applyFill=""1""/>
    <xf numFmtId=""0""  fontId=""0"" fillId=""8"" borderId=""1"" xfId=""0"" applyFill=""1""/>
    <xf numFmtId=""0""  fontId=""2"" fillId=""0"" borderId=""1"" xfId=""0"" applyFont=""1""/>
  </cellXfs>
</styleSheet>";

        // ── Detail sheet ──────────────────────────────────────────────────────
        private static string DetailSheet(List<ReportRow> rows)
        {
            var sb = new StringBuilder();
            sb.Append(@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<worksheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"">
<sheetView workbookViewId=""0""><selection activeCell=""A1""/></sheetView>
<cols>
  <col min=""1"" max=""1"" width=""30"" customWidth=""1""/>
  <col min=""2"" max=""2"" width=""11"" customWidth=""1""/>
  <col min=""3"" max=""3"" width=""11"" customWidth=""1""/>
  <col min=""4"" max=""4"" width=""14"" customWidth=""1""/>
  <col min=""5"" max=""5"" width=""22"" customWidth=""1""/>
  <col min=""6"" max=""6"" width=""28"" customWidth=""1""/>
  <col min=""7"" max=""7"" width=""55"" customWidth=""1""/>
  <col min=""8"" max=""8"" width=""55"" customWidth=""1""/>
  <col min=""9"" max=""9"" width=""50"" customWidth=""1""/>
</cols>
<sheetData>");

            // Header
            sb.Append(R(1, H("Status"), H("AttachID"), H("DocKey"), H("DocDate"),
                          H("DocType"), H("FileName"), H("Old Path"), H("New Path"), H("Remark")));

            int r = 2;
            foreach (var row in rows)
            {
                int s = StyleOf(row.Status);
                string dt = row.DocDate == DateTime.MinValue ? "" : row.DocDate.ToString("yyyy-MM-dd");
                sb.Append(R(r++,
                    T(row.Status,    s),
                    T(row.AttachID == 0 ? "" : row.AttachID.ToString(), s),
                    T(row.DocKey   == 0 ? "" : row.DocKey.ToString(),   s),
                    T(dt,            s),
                    T(row.DocType  ?? "", s),
                    T(row.FileName ?? "", s),
                    T(row.OldPath  ?? "", s),
                    T(row.NewPath  ?? "", s),
                    T(row.Remark   ?? "", s)));
            }

            sb.Append(@"</sheetData>
<autoFilter ref=""A1:I1""/>
</worksheet>");
            return sb.ToString();
        }

        // ── Summary sheet ─────────────────────────────────────────────────────
        private static string SummarySheet(List<ReportRow> rows)
        {
            int ok      = rows.Count(r => r.Status == S_OK);
            int dupe    = rows.Count(r => r.Status == S_DUPE);
            int missing = rows.Count(r => r.Status == S_MISSING);
            int orphan  = rows.Count(r => r.Status == S_ORPHAN);
            int errDb   = rows.Count(r => r.Status == S_ERR_DB);
            int errCp   = rows.Count(r => r.Status == S_ERR_COPY);
            int dry     = rows.Count(r => r.Status == S_DRYRUN);
            int total   = rows.Count;

            var sb = new StringBuilder();
            sb.Append(@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<worksheet xmlns=""http://schemas.openxmlformats.org/spreadsheetml/2006/main"">
<cols>
  <col min=""1"" max=""1"" width=""36"" customWidth=""1""/>
  <col min=""2"" max=""2"" width=""14"" customWidth=""1""/>
</cols>
<sheetData>");

            int r = 1;
            sb.Append(R(r++, H("SmartDoc File Organizer — Run Summary"), H("")));
            sb.Append(R(r++, T($"Generated : {DateTime.Now:yyyy-MM-dd  HH:mm:ss}", 9), T("", 0)));
            sb.Append(R(r++, T("", 0), T("", 0)));
            sb.Append(R(r++, H("Status Category"), H("Count")));
            sb.Append(R(r++, T(S_OK,       3), T(ok.ToString(),      3)));
            sb.Append(R(r++, T(S_DUPE,     4), T(dupe.ToString(),    4)));
            sb.Append(R(r++, T(S_MISSING,  5), T(missing.ToString(), 5)));
            sb.Append(R(r++, T(S_ORPHAN,   6), T(orphan.ToString(),  6)));
            sb.Append(R(r++, T(S_ERR_DB,   7), T(errDb.ToString(),   7)));
            sb.Append(R(r++, T(S_ERR_COPY, 7), T(errCp.ToString(),   7)));
            sb.Append(R(r++, T(S_DRYRUN,   8), T(dry.ToString(),     8)));
            sb.Append(R(r++, T("", 0),         T("", 0)));
            sb.Append(R(r++, T("TOTAL", 9),    T(total.ToString(), 9)));

            sb.Append("</sheetData></worksheet>");
            return sb.ToString();
        }

        // ── Cell / row helpers ────────────────────────────────────────────────
        private static string H(string v) => T(v, 1);
        private static string T(string v, int s) =>
            $@"<c t=""inlineStr"" s=""{s}""><is><t>{X(v)}</t></is></c>";
        private static string R(int r, params string[] cells) =>
            $"<row r=\"{r}\">{string.Concat(cells)}</row>";
        private static string X(string s) =>
            string.IsNullOrEmpty(s) ? "" :
            s.Replace("&","&amp;").Replace("<","&lt;").Replace(">","&gt;")
             .Replace("\"","&quot;").Replace("'","&apos;");
    }
}
