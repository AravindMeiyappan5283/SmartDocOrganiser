using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace SmartDocOrganizer
{
    public partial class MainForm : Form
    {
        private CancellationTokenSource _cts;
        private AppSettings _settings;

        public MainForm()
        {
            InitializeComponent();
            LoadSettings();
        }

        private void LoadSettings()
        {
            string cfgPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "appsettings.json");
            if (!File.Exists(cfgPath))
            {
                MessageBox.Show($"appsettings.json not found at:\n{cfgPath}\n\nPlace it next to the EXE and restart.",
                    "Configuration Missing", MessageBoxButtons.OK, MessageBoxIcon.Error);
                Environment.Exit(1);
            }
            try
            {
                string json = File.ReadAllText(cfgPath);
                _settings = JsonSerializer.Deserialize<AppSettings>(json,
                    new JsonSerializerOptions { PropertyNameCaseInsensitive = true });

                lblServer.Text   = $"Server       :  {_settings.Database.Server}";
                lblDatabase.Text = $"Database     :  {_settings.Database.DatabaseName}";
                lblAuth.Text     = _settings.Database.UseWindowsAuth
                    ? "Auth         :  Windows Authentication"
                    : $"Auth         :  SQL Login ({_settings.Database.UserId})";
                lblOutput.Text   = $"Output Folder:  {_settings.Options.OutputBaseFolder}";
                lblFlags.Text    =
                    $"Dry Run: {_settings.Options.DryRun}     " +
                    $"Create Empty Folders: {_settings.Options.CreateEmptyFolders}";
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Failed to parse appsettings.json:\n{ex.Message}",
                    "Configuration Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                Environment.Exit(1);
            }
        }

        private string BuildConnectionString()
        {
            var sb = new SqlConnectionStringBuilder
            {
                DataSource     = _settings.Database.Server,
                InitialCatalog = _settings.Database.DatabaseName,
                ConnectTimeout = 30
            };
            if (_settings.Database.UseWindowsAuth)
                sb.IntegratedSecurity = true;
            else
            {
                sb.IntegratedSecurity = false;
                sb.UserID             = _settings.Database.UserId;
                sb.Password           = _settings.Database.Password;
            }
            return sb.ConnectionString;
        }

        private void btnTest_Click(object sender, EventArgs e)
        {
            try
            {
                using var con = new SqlConnection(BuildConnectionString());
                con.Open();
                MessageBox.Show("Connection successful!", "SmartDoc Organizer",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Connection failed:\n{ex.Message}", "SmartDoc Organizer",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void btnOpenConfig_Click(object sender, EventArgs e)
        {
            string cfgPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "appsettings.json");
            try { System.Diagnostics.Process.Start("notepad.exe", cfgPath); }
            catch (Exception ex) { MessageBox.Show(ex.Message); }
        }

        private void btnCancel_Click(object sender, EventArgs e) => _cts?.Cancel();

        private async void btnStart_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(_settings?.Options?.OutputBaseFolder))
            {
                MessageBox.Show("OutputBaseFolder is not set in appsettings.json.",
                    "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            var confirm = MessageBox.Show(
                "This will:\n\n" +
                "  1. Create organised folder structure (FY › DocType › Month)\n" +
                "  2. COPY each file to its new organised location\n" +
                "  3. Skip files already copied (duplicate check)\n" +
                "  4. Record OldPath / NewPath in OrganizeDocAttachment table\n" +
                "  5. Update DocPath in DocAttachment table\n" +
                "  6. Generate an Excel summary report\n\n" +
                (_settings.Options.DryRun ? "⚠ DRY RUN — nothing will be written.\n\n" : "") +
                "Continue?",
                "SmartDoc Organizer", MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (confirm != DialogResult.Yes) return;

            txtLog.Clear();
            _cts = new CancellationTokenSource();
            SetUI(true);
            await Task.Run(() => Organise(_cts.Token));
            SetUI(false);
        }

        // ─────────────────────────────────────────────────────────────────────
        //  CORE LOGIC
        // ─────────────────────────────────────────────────────────────────────
        private void Organise(CancellationToken ct)
        {
            bool createEmpty = _settings.Options.CreateEmptyFolders;
            bool dryRun      = _settings.Options.DryRun;
            string outBase   = _settings.Options.OutputBaseFolder;
            string connStr   = BuildConnectionString();

            int copyThreads = _settings.Options.CopyThreads > 0
                ? _settings.Options.CopyThreads : Math.Min(8, Environment.ProcessorCount);
            int batchSize   = _settings.Options.DbBatchSize > 0
                ? _settings.Options.DbBatchSize : 1000;

            // Only exceptions (missing / errors) are kept in memory for the xlsx.
            // Every processed row is streamed to a .csv instead (no row-count limit, no OOM).
            var errorRows = new List<ReportRow>();
            var errLock   = new object();

            try
            {
                Log("═══════════════════════════════════════════════════");
                Log("  SmartDoc File Organizer  —  Starting");
                Log("═══════════════════════════════════════════════════");
                if (dryRun) Log("  *** DRY RUN MODE — no changes will be made ***", Color.DarkOrange);
                Log($"  Output base  : {outBase}");
                Log($"  Copy threads : {copyThreads}     DB batch size : {batchSize}");
                Log("───────────────────────────────────────────────────");

                // ── STEP 1: DocType lookup ────────────────────────────────────
                Log("STEP 1 › Loading DocType table …");
                var docTypes = new Dictionary<int, string>();
                using (var con = new SqlConnection(connStr))
                {
                    con.Open();
                    using var cmd = new SqlCommand("SELECT DocTypeID, DocType FROM dbo.DocType", con);
                    using var rdr = cmd.ExecuteReader();
                    while (rdr.Read())
                        docTypes[(int)rdr["DocTypeID"]] = rdr["DocType"].ToString().Trim();
                }
                Log($"         {docTypes.Count} DocType(s) loaded.  ✓");

                // ── STEP 2: Optional skeleton folders ─────────────────────────
                if (createEmpty && !dryRun)
                {
                    Log("STEP 2 › Creating empty folder skeleton …");
                    int skelCount = 0;
                    const string skelSql = "SELECT DISTINCT DocDate, DocTypeID FROM dbo.DocTrans";
                    using var con = new SqlConnection(connStr);
                    con.Open();
                    using var cmd = new SqlCommand(skelSql, con) { CommandTimeout = 0 };
                    using var rdr = cmd.ExecuteReader();
                    while (rdr.Read())
                    {
                        if (ct.IsCancellationRequested) break;
                        var d   = (DateTime)rdr["DocDate"];
                        int tid = (int)rdr["DocTypeID"];
                        string dtName = docTypes.ContainsKey(tid)
                            ? SanitizeName(docTypes[tid]) : $"DocType_{tid}";
                        string dir = Path.Combine(outBase, GetFY(d), dtName, GetMonth(d));
                        if (!Directory.Exists(dir)) { Directory.CreateDirectory(dir); skelCount++; }
                    }
                    Log($"         {skelCount} skeleton folder(s) created.  ✓");
                }

                // ── STEP 3: Load ONLY attachments not yet organised ───────────
                //  The NOT EXISTS anti-join lets SQL Server skip the millions of
                //  already-done rows, so we no longer pull the whole table into a
                //  HashSet on the client (old Steps 2 & 4 are gone).
                Log("STEP 3 › Loading attachments not yet organised …");
                const string sql = @"
SELECT dt.DocKey, dt.DocDate, dt.DocTypeID,
       da.DocAttachmentID, da.DocPath, da.UniqueKey, da.FileName
FROM   dbo.DocTrans dt
JOIN   dbo.DocAttachment da ON da.DocKey = dt.DocKey
WHERE  da.DocPath IS NOT NULL
AND    NOT EXISTS (SELECT 1 FROM dbo.OrganizeDocAttachment o
                   WHERE  o.DocAttachementId = da.DocAttachmentID)
ORDER  BY dt.DocDate, dt.DocTypeID, da.DocAttachmentID";

                var rows = new List<AttachRow>();
                using (var con = new SqlConnection(connStr))
                {
                    con.Open();
                    using var cmd = new SqlCommand(sql, con) { CommandTimeout = 0 };
                    using var rdr = cmd.ExecuteReader();
                    while (rdr.Read())
                    {
                        Guid? uk = rdr["UniqueKey"] == DBNull.Value
                            ? (Guid?)null : (Guid)rdr["UniqueKey"];
                        rows.Add(new AttachRow
                        {
                            DocKey    = (int)rdr["DocKey"],
                            DocDate   = (DateTime)rdr["DocDate"],
                            DocTypeID = (int)rdr["DocTypeID"],
                            AttachID  = (int)rdr["DocAttachmentID"],
                            DocPath   = rdr["DocPath"].ToString().Trim(),
                            UniqueKey = uk,
                            FileName  = rdr["FileName"] == DBNull.Value
                                        ? "" : rdr["FileName"].ToString().Trim()
                        });
                    }
                }
                Log($"         {rows.Count:N0} new attachment(s) to organise.  ✓");

                if (rows.Count == 0) { Log("Nothing to process.", Color.DarkOrange); return; }

                // ── STEP 4: Open the streaming CSV detail report ──────────────
                if (!Directory.Exists(outBase)) Directory.CreateDirectory(outBase);
                string csvPath = Path.Combine(outBase,
                    $"SmartDoc_CopyReport_{DateTime.Now:yyyyMMdd_HHmmss}.csv");
                using var csv = new StreamWriter(csvPath, false, new UTF8Encoding(true));
                csv.WriteLine("Status,AttachID,DocKey,DocDate,DocType,FileName,OldPath,NewPath,Remark");
                var csvLock = new object();

                // ── STEP 5: Start the single batched DB-writer (consumer) ─────
                //  Copy threads PRODUCE successful copies into this queue; one
                //  background consumer FLUSHES them in batches via SqlBulkCopy +
                //  set-based INSERT/UPDATE — turning millions of round-trips into
                //  a few hundred.
                Log("STEP 5 › Copying files (parallel) + batched DB writes …");
                var queue = new BlockingCollection<DbRow>(batchSize * 4);
                Exception writerError = null;
                int committed = 0;
                var writerTask = Task.Run(() =>
                {
                    try { DbWriterLoop(connStr, queue, batchSize, n => Interlocked.Add(ref committed, n)); }
                    catch (Exception ex) { writerError = ex; _cts.Cancel(); }
                });

                int copied = 0, missingFile = 0, errors = 0, processed = 0;
                SetProgress(0, rows.Count, "Processing …");

                void Bump()
                {
                    int p = Interlocked.Increment(ref processed);
                    if (p % 500 == 0 || p == rows.Count)
                        SetProgress(p, rows.Count, $"Processing {p:N0} / {rows.Count:N0} …");
                }

                var po = new ParallelOptions { MaxDegreeOfParallelism = copyThreads, CancellationToken = ct };
                try
                {
                    Parallel.ForEach(rows, po, row =>
                    {
                        string dtName = docTypes.ContainsKey(row.DocTypeID)
                            ? SanitizeName(docTypes[row.DocTypeID]) : $"DocType_{row.DocTypeID}";
                        string fy      = GetFY(row.DocDate);
                        string month   = GetMonth(row.DocDate);
                        string destDir = Path.Combine(outBase, fy, dtName, month);

                        // Resolve source file
                        string srcFile = ResolveSourceFile(row.DocPath, row.UniqueKey, row.FileName);
                        if (string.IsNullOrWhiteSpace(srcFile) || !File.Exists(srcFile))
                        {
                            Interlocked.Increment(ref missingFile);
                            var rr = new ReportRow
                            {
                                Status = "In DB — File Not Found", AttachID = row.AttachID,
                                DocKey = row.DocKey, DocDate = row.DocDate, DocType = dtName,
                                FileName = row.FileName, OldPath = row.DocPath, NewPath = "",
                                Remark = "Source file could not be located on disk"
                            };
                            WriteCsv(csv, csvLock, rr);
                            lock (errLock) errorRows.Add(rr);
                            Bump();
                            return;
                        }

                        string destFileName = string.IsNullOrWhiteSpace(row.FileName)
                            ? Path.GetFileName(srcFile) : row.FileName;
                        string destFile = MakeUnique(Path.Combine(destDir, destFileName));

                        if (dryRun)
                        {
                            WriteCsv(csv, csvLock, new ReportRow
                            {
                                Status = "Dry Run", AttachID = row.AttachID, DocKey = row.DocKey,
                                DocDate = row.DocDate, DocType = dtName, FileName = destFileName,
                                OldPath = srcFile, NewPath = destFile,
                                Remark = "Dry run — no file copied, no DB changes"
                            });
                            Bump();
                            return;
                        }

                        try
                        {
                            Directory.CreateDirectory(destDir);
                            File.Copy(srcFile, destFile, overwrite: false);

                            // Hand the DB write to the batch writer (does not block on SQL)
                            queue.Add(new DbRow
                            {
                                AttachID = row.AttachID, OldPath = srcFile,
                                NewPath  = destFile,    FileName = destFileName
                            });
                            Interlocked.Increment(ref copied);

                            WriteCsv(csv, csvLock, new ReportRow
                            {
                                Status = "Copied Successfully", AttachID = row.AttachID,
                                DocKey = row.DocKey, DocDate = row.DocDate, DocType = dtName,
                                FileName = destFileName, OldPath = srcFile, NewPath = destFile,
                                Remark = $"FY: {fy}  Month: {month}"
                            });
                        }
                        catch (Exception ex)
                        {
                            Interlocked.Increment(ref errors);
                            var rr = new ReportRow
                            {
                                Status = "Error — Copy Failed", AttachID = row.AttachID,
                                DocKey = row.DocKey, DocDate = row.DocDate, DocType = dtName,
                                FileName = destFileName, OldPath = srcFile, NewPath = destFile,
                                Remark = $"File copy error: {ex.Message}"
                            };
                            WriteCsv(csv, csvLock, rr);
                            lock (errLock) errorRows.Add(rr);
                        }
                        Bump();
                    });
                }
                catch (OperationCanceledException) { Log("Cancelled.", Color.DarkOrange); }
                finally
                {
                    queue.CompleteAdding();   // tell the writer no more rows are coming
                    writerTask.Wait();        // wait for the final batch to flush
                    csv.Flush();
                }

                if (writerError != null)
                    Log($"  DB WRITER ERROR: {writerError.Message}\n" +
                        $"  The last in-flight batch (≤ {batchSize} files) may be copied on disk " +
                        $"but NOT recorded in the DB. Re-run to retry, then use Compare to find orphans.",
                        Color.Red);

                // ── STEP 6: xlsx summary (+ exception rows only) ──────────────
                Log("───────────────────────────────────────────────────");
                Log("STEP 6 › Writing xlsx summary + CSV detail …");
                string xlsxPath = Path.Combine(outBase,
                    $"SmartDoc_CopySummary_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx");
                ExcelReporter.Generate(errorRows, xlsxPath);
                Log($"         CSV detail   : {csvPath}  ✓", Color.LightGreen);
                Log($"         xlsx summary : {xlsxPath}  ✓", Color.LightGreen);

                // ── Summary ───────────────────────────────────────────────────
                Log("═══════════════════════════════════════════════════");
                Log($"  COMPLETED");
                Log($"  Copied successfully   : {copied:N0}");
                Log($"  Recorded in DB        : {committed:N0}");
                Log($"  In DB — file missing  : {missingFile:N0}");
                Log($"  Errors                : {errors:N0}");
                Log("═══════════════════════════════════════════════════", Color.LightGreen);
                SetProgress(rows.Count, rows.Count, "Completed.");

                if (!ct.IsCancellationRequested)
                {
                    int copiedF = copied, committedF = committed, missingF = missingFile, errorsF = errors;
                    Invoke(new Action(() =>
                    {
                        var result = MessageBox.Show(
                            $"Organisation complete!\n\n" +
                            $"Copied successfully   : {copiedF:N0}\n" +
                            $"Recorded in DB        : {committedF:N0}\n" +
                            $"In DB — file missing  : {missingF:N0}\n" +
                            $"Errors                : {errorsF:N0}\n\n" +
                            $"CSV detail saved at:\n{csvPath}\n\n" +
                            "Open the xlsx summary now?",
                            "SmartDoc Organizer",
                            MessageBoxButtons.YesNo,
                            errorsF > 0 || missingF > 0 ? MessageBoxIcon.Warning : MessageBoxIcon.Information);

                        if (result == DialogResult.Yes)
                            try { System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(xlsxPath) { UseShellExecute = true }); } catch { }
                    }));
                }
            }
            catch (OperationCanceledException) { Log("Operation cancelled.", Color.DarkOrange); }
            catch (Exception ex)
            {
                Log($"FATAL: {ex.Message}", Color.Red);
                Invoke(new Action(() => MessageBox.Show($"Fatal error:\n{ex.Message}",
                    "SmartDoc Organizer", MessageBoxButtons.OK, MessageBoxIcon.Error)));
            }
        }

        // ─────────────────────────────────────────────────────────────────────
        //  BATCHED DB WRITER  (single consumer; one open connection for the run)
        // ─────────────────────────────────────────────────────────────────────
        //  Bulk-loads each batch into a #staging temp table, then does ONE
        //  set-based INSERT into OrganizeDocAttachment and ONE UPDATE...JOIN on
        //  DocAttachment, all inside a single transaction per batch. Each commit
        //  is durable, so the run stays resumable (the NOT EXISTS query skips it
        //  next time).
        private static void DbWriterLoop(string connStr, BlockingCollection<DbRow> queue,
                                         int batchSize, Action<int> onCommitted)
        {
            using var con = new SqlConnection(connStr);
            con.Open();

            using (var create = new SqlCommand(
                @"CREATE TABLE #stg (
                      DocAttachementId int           NOT NULL,
                      OldPath          nvarchar(4000) NULL,
                      NewPath          nvarchar(4000) NULL,
                      FileName         nvarchar(400)  NULL)", con))
                create.ExecuteNonQuery();

            var buffer = new List<DbRow>(batchSize);
            foreach (var item in queue.GetConsumingEnumerable())
            {
                buffer.Add(item);
                if (buffer.Count >= batchSize)
                {
                    FlushBatch(con, buffer);
                    onCommitted(buffer.Count);
                    buffer.Clear();
                }
            }
            if (buffer.Count > 0)
            {
                FlushBatch(con, buffer);
                onCommitted(buffer.Count);
            }
        }

        private static void FlushBatch(SqlConnection con, List<DbRow> buffer)
        {
            using var tx = con.BeginTransaction();
            try
            {
                using (var trunc = new SqlCommand("TRUNCATE TABLE #stg", con, tx))
                    trunc.ExecuteNonQuery();

                using (var bulk = new SqlBulkCopy(con, SqlBulkCopyOptions.Default, tx)
                {
                    DestinationTableName = "#stg",
                    BatchSize = buffer.Count
                })
                {
                    bulk.ColumnMappings.Add("DocAttachementId", "DocAttachementId");
                    bulk.ColumnMappings.Add("OldPath",  "OldPath");
                    bulk.ColumnMappings.Add("NewPath",  "NewPath");
                    bulk.ColumnMappings.Add("FileName", "FileName");
                    bulk.WriteToServer(ToDataTable(buffer));
                }

                using (var ins = new SqlCommand(
                    @"INSERT INTO dbo.OrganizeDocAttachment (DocAttachementId, OldPath, NewPath)
                      SELECT DocAttachementId, OldPath, NewPath FROM #stg", con, tx))
                    ins.ExecuteNonQuery();

                using (var upd = new SqlCommand(
                    @"UPDATE da
                      SET    da.DocPath  = s.NewPath,
                             da.FileName = s.FileName
                      FROM   dbo.DocAttachment da
                      JOIN   #stg s ON da.DocAttachmentID = s.DocAttachementId", con, tx))
                    upd.ExecuteNonQuery();

                tx.Commit();
            }
            catch
            {
                try { tx.Rollback(); } catch { }
                throw;
            }
        }

        private static DataTable ToDataTable(List<DbRow> buffer)
        {
            var dt = new DataTable();
            dt.Columns.Add("DocAttachementId", typeof(int));
            dt.Columns.Add("OldPath",  typeof(string));
            dt.Columns.Add("NewPath",  typeof(string));
            dt.Columns.Add("FileName", typeof(string));
            foreach (var r in buffer)
                dt.Rows.Add(r.AttachID, r.OldPath, r.NewPath, r.FileName);
            return dt;
        }

        // Thread-safe CSV line writer (one lock; cheap next to the file copy)
        private static void WriteCsv(StreamWriter w, object gate, ReportRow r)
        {
            string dt = r.DocDate == DateTime.MinValue ? "" : r.DocDate.ToString("yyyy-MM-dd");
            string line = string.Join(",",
                Csv(r.Status), Csv(r.AttachID == 0 ? "" : r.AttachID.ToString()),
                Csv(r.DocKey == 0 ? "" : r.DocKey.ToString()), Csv(dt),
                Csv(r.DocType), Csv(r.FileName), Csv(r.OldPath), Csv(r.NewPath), Csv(r.Remark));
            lock (gate) w.WriteLine(line);
        }

        private static string Csv(string s) =>
            "\"" + (s ?? "").Replace("\"", "\"\"") + "\"";

        // ─────────────────────────────────────────────────────────────────────
        //  HELPERS
        // ─────────────────────────────────────────────────────────────────────
        private static string GetFY(DateTime d)
        {
            int s = d.Month >= 4 ? d.Year : d.Year - 1;
            return $"FY{s % 100:D2}-{(s + 1) % 100:D2}";
        }

        private static string GetMonth(DateTime d)
        {
            int s = d.Month >= 4 ? d.Year : d.Year - 1;
            return $"{d.ToString("MMM").ToUpper()}-{s % 100:D2}{(s + 1) % 100:D2}";
        }

        private static string ResolveSourceFile(string docPath, Guid? uk, string fileName)
        {
            if (string.IsNullOrWhiteSpace(docPath)) return null;
            if (File.Exists(docPath)) return docPath;
            if (!string.IsNullOrWhiteSpace(fileName))
            {
                string c = Path.Combine(docPath, fileName);
                if (File.Exists(c)) return c;
            }
            if (uk.HasValue)
            {
                string byGuid = Path.Combine(docPath, uk.Value.ToString());
                if (File.Exists(byGuid)) return byGuid;
            }
            return null;
        }

        private static string SanitizeName(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars()) name = name.Replace(c, '_');
            return name.Trim();
        }

        private static string MakeUnique(string path)
        {
            if (!File.Exists(path)) return path;
            string dir  = Path.GetDirectoryName(path);
            string name = Path.GetFileNameWithoutExtension(path);
            string ext  = Path.GetExtension(path);
            int n = 1; string p;
            do { p = Path.Combine(dir, $"{name}_{n++}{ext}"); } while (File.Exists(p));
            return p;
        }

        private void Log(string msg, Color? color = null)
        {
            if (InvokeRequired) { Invoke(new Action<string, Color?>(Log), msg, color); return; }
            txtLog.SelectionStart  = txtLog.TextLength;
            txtLog.SelectionLength = 0;
            txtLog.SelectionColor  = color ?? Color.LightGreen;
            txtLog.AppendText($"[{DateTime.Now:HH:mm:ss}]  {msg}{Environment.NewLine}");
            txtLog.ScrollToCaret();
        }

        private void SetProgress(int value, int max, string status)
        {
            if (InvokeRequired) { Invoke(new Action<int, int, string>(SetProgress), value, max, status); return; }
            progressBar.Maximum = Math.Max(max, 1);
            progressBar.Value   = Math.Min(value, progressBar.Maximum);
            lblStatus.Text      = status;
        }

        private void SetUI(bool running)
        {
            if (InvokeRequired) { Invoke(new Action<bool>(SetUI), running); return; }
            btnStart.Enabled   = !running; btnCancel.Enabled  = running;
            btnTest.Enabled    = !running; btnOpenConfig.Enabled = !running;
            btnCompare.Enabled = !running;
        }

        // ─────────────────────────────────────────────────────────────────────
        //  COMPARE FOLDERS
        // ─────────────────────────────────────────────────────────────────────
        private List<CompareRow> _compareRows = new();

        private async void btnCompare_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(_settings?.Options?.OutputBaseFolder))
            {
                MessageBox.Show("OutputBaseFolder is not set in appsettings.json.",
                    "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            dgvCompare.Rows.Clear();
            _compareRows.Clear();
            lblCompareStatus.Text = "Scanning …";
            SetUI(true);

            await Task.Run(() => RunCompare(_cts?.Token ?? CancellationToken.None));

            // Bind results to grid
            foreach (var r in _compareRows)
            {
                int idx = dgvCompare.Rows.Add();
                var row = dgvCompare.Rows[idx];
                row.Cells["colStatus"].Value   = r.Status;
                row.Cells["colAttachID"].Value = r.AttachID == 0 ? "" : r.AttachID.ToString();
                row.Cells["colDocKey"].Value   = r.DocKey   == 0 ? "" : r.DocKey.ToString();
                row.Cells["colDocDate"].Value  = r.DocDate  == DateTime.MinValue ? "" : r.DocDate.ToString("yyyy-MM-dd");
                row.Cells["colDocType"].Value  = r.DocType;
                row.Cells["colFileName"].Value = r.FileName;
                row.Cells["colDocPath"].Value  = r.DbPath;
                row.Cells["colExpected"].Value = r.ExpectedPath;
            }

            int missing  = _compareRows.Count(r => r.Status == "Missing in Target");
            int orphan   = _compareRows.Count(r => r.Status == "In Target — Not in DB");
            int matched  = _compareRows.Count(r => r.Status == "Matched");

            lblCompareStatus.Text =
                $"Total: {_compareRows.Count}   |   " +
                $"Matched: {matched}   |   " +
                $"Missing in Target: {missing}   |   " +
                $"In Target — Not in DB: {orphan}";

            SetUI(false);
        }

        private void RunCompare(CancellationToken ct)
        {
            string outBase  = _settings.Options.OutputBaseFolder;
            string connStr  = BuildConnectionString();
            var result      = new List<CompareRow>();

            try
            {
                // ── 1. Load DocType lookup ────────────────────────────────────
                var docTypes = new Dictionary<int, string>();
                using (var con = new SqlConnection(connStr))
                {
                    con.Open();
                    using var cmd = new SqlCommand("SELECT DocTypeID, DocType FROM dbo.DocType", con);
                    using var rdr = cmd.ExecuteReader();
                    while (rdr.Read())
                        docTypes[(int)rdr["DocTypeID"]] = rdr["DocType"].ToString().Trim();
                }

                // ── 2. Load all DB attachment records ─────────────────────────
                const string sql = @"
SELECT dt.DocKey, dt.DocDate, dt.DocTypeID,
       da.DocAttachmentID, da.DocPath, da.UniqueKey, da.FileName
FROM   dbo.DocTrans dt
JOIN   dbo.DocAttachment da ON da.DocKey = dt.DocKey
WHERE  da.DocPath IS NOT NULL
ORDER  BY dt.DocDate, dt.DocTypeID, da.DocAttachmentID";

                var dbRows = new List<AttachRow>();
                using (var con = new SqlConnection(connStr))
                {
                    con.Open();
                    using var cmd = new SqlCommand(sql, con) { CommandTimeout = 120 };
                    using var rdr = cmd.ExecuteReader();
                    while (rdr.Read())
                    {
                        Guid? uk = rdr["UniqueKey"] == DBNull.Value
                            ? (Guid?)null : (Guid)rdr["UniqueKey"];
                        dbRows.Add(new AttachRow
                        {
                            DocKey    = (int)rdr["DocKey"],
                            DocDate   = (DateTime)rdr["DocDate"],
                            DocTypeID = (int)rdr["DocTypeID"],
                            AttachID  = (int)rdr["DocAttachmentID"],
                            DocPath   = rdr["DocPath"].ToString().Trim(),
                            UniqueKey = uk,
                            FileName  = rdr["FileName"] == DBNull.Value
                                        ? "" : rdr["FileName"].ToString().Trim()
                        });
                    }
                }

                // ── 3. Build set of all files physically in target folder ─────
                var targetFiles = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                if (Directory.Exists(outBase))
                    foreach (var f in Directory.EnumerateFiles(outBase, "*", SearchOption.AllDirectories))
                        targetFiles.Add(f);

                // ── 4. For every DB record — check whether file exists in target
                var matchedTargetFiles = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                foreach (var row in dbRows)
                {
                    if (ct.IsCancellationRequested) break;

                    string dtName = docTypes.ContainsKey(row.DocTypeID)
                        ? SanitizeName(docTypes[row.DocTypeID]) : $"DocType_{row.DocTypeID}";
                    string fy    = GetFY(row.DocDate);
                    string month = GetMonth(row.DocDate);

                    // Expected organised path
                    string expectedFile = string.IsNullOrWhiteSpace(row.FileName)
                        ? Path.Combine(outBase, fy, dtName, month, row.UniqueKey?.ToString() ?? "", "")
                        : Path.Combine(outBase, fy, dtName, month,
                            row.UniqueKey?.ToString() ?? "", row.FileName);

                    bool existsInTarget = !string.IsNullOrWhiteSpace(row.FileName)
                        && targetFiles.Contains(expectedFile);

                    // Also check if the DB DocPath already points to the file
                    string resolvedSrc = ResolveSourceFile(row.DocPath, row.UniqueKey, row.FileName);
                    bool existsAtDbPath = !string.IsNullOrWhiteSpace(resolvedSrc)
                        && File.Exists(resolvedSrc);

                    string status;
                    if (existsInTarget)
                    {
                        status = "Matched";
                        matchedTargetFiles.Add(expectedFile);
                    }
                    else if (existsAtDbPath && targetFiles.Contains(resolvedSrc))
                    {
                        status = "Matched";
                        matchedTargetFiles.Add(resolvedSrc);
                    }
                    else
                    {
                        status = "Missing in Target";
                    }

                    result.Add(new CompareRow
                    {
                        Status       = status,
                        AttachID     = row.AttachID,
                        DocKey       = row.DocKey,
                        DocDate      = row.DocDate,
                        DocType      = dtName,
                        FileName     = row.FileName,
                        DbPath       = row.DocPath,
                        ExpectedPath = expectedFile
                    });
                }

                // ── 5. Files in target folder NOT matched to any DB record ────
                foreach (var f in targetFiles)
                {
                    if (ct.IsCancellationRequested) break;
                    if (!matchedTargetFiles.Contains(f))
                    {
                        result.Add(new CompareRow
                        {
                            Status       = "In Target — Not in DB",
                            AttachID     = 0,
                            DocKey       = 0,
                            DocDate      = DateTime.MinValue,
                            DocType      = "",
                            FileName     = Path.GetFileName(f),
                            DbPath       = "",
                            ExpectedPath = f
                        });
                    }
                }

                _compareRows = result;
            }
            catch (Exception ex)
            {
                Invoke(new Action(() =>
                    MessageBox.Show($"Compare error:\n{ex.Message}", "SmartDoc Organizer",
                        MessageBoxButtons.OK, MessageBoxIcon.Error)));
            }
        }

        // ─────────────────────────────────────────────────────────────────────
        //  EXPORT COMPARE RESULTS TO EXCEL
        // ─────────────────────────────────────────────────────────────────────
        private void btnExportCompare_Click(object sender, EventArgs e)
        {
            if (_compareRows == null || _compareRows.Count == 0)
            {
                MessageBox.Show("No compare results to export. Run 'Compare Folders' first.",
                    "Nothing to Export", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            using var dlg = new SaveFileDialog
            {
                Title            = "Save Compare Report",
                Filter           = "Excel files (*.xlsx)|*.xlsx",
                FileName         = $"SmartDoc_CompareReport_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx",
                InitialDirectory = _settings.Options.OutputBaseFolder
            };

            if (dlg.ShowDialog() != DialogResult.OK) return;

            try
            {
                // Convert CompareRow → ReportRow for the shared ExcelReporter
                var reportRows = _compareRows.Select(c => new ReportRow
                {
                    Status   = c.Status,
                    AttachID = c.AttachID,
                    DocKey   = c.DocKey,
                    DocDate  = c.DocDate,
                    DocType  = c.DocType,
                    FileName = c.FileName,
                    OldPath  = c.DbPath,
                    NewPath  = c.ExpectedPath,
                    Remark   = c.Status switch
                    {
                        "Missing in Target"     => "File exists in DB but not found in organised target folder",
                        "In Target — Not in DB" => "File exists in target folder but has no DB record",
                        "Matched"               => "File present in both DB and target folder",
                        _                       => ""
                    }
                }).ToList();

                ExcelReporter.Generate(reportRows, dlg.FileName);
                var open = MessageBox.Show($"Report saved:\n{dlg.FileName}\n\nOpen now?",
                    "Export Complete", MessageBoxButtons.YesNo, MessageBoxIcon.Information);
                if (open == DialogResult.Yes)
                    System.Diagnostics.Process.Start(dlg.FileName);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Export failed:\n{ex.Message}", "Export Error",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }

    // ── Models ────────────────────────────────────────────────────────────────
    public class AppSettings
    {
        public DbConfig     Database { get; set; } = new();
        public OrganiseOpts Options  { get; set; } = new();
    }
    public class DbConfig
    {
        public string Server         { get; set; } = "";
        public string DatabaseName   { get; set; } = "";
        public bool   UseWindowsAuth { get; set; } = true;
        public string UserId         { get; set; } = "";
        public string Password       { get; set; } = "";
    }
    public class OrganiseOpts
    {
        public string OutputBaseFolder   { get; set; } = "";
        public bool   CreateEmptyFolders { get; set; } = false;
        public bool   DryRun             { get; set; } = false;
        public int    CopyThreads        { get; set; } = 0;   // 0 = auto (min(8, CPU count))
        public int    DbBatchSize        { get; set; } = 0;   // 0 = default (1000)
    }
    // One pending DB write (insert into OrganizeDocAttachment + update DocAttachment)
    public class DbRow
    {
        public int    AttachID { get; set; }
        public string OldPath  { get; set; }
        public string NewPath  { get; set; }
        public string FileName { get; set; }
    }
    public class AttachRow
    {
        public int      DocKey    { get; set; }
        public DateTime DocDate   { get; set; }
        public int      DocTypeID { get; set; }
        public int      AttachID  { get; set; }
        public string   DocPath   { get; set; }
        public Guid?    UniqueKey { get; set; }
        public string   FileName  { get; set; }
    }
    public class ReportRow
    {
        public string   Status   { get; set; }
        public int      AttachID { get; set; }
        public int      DocKey   { get; set; }
        public DateTime DocDate  { get; set; }
        public string   DocType  { get; set; }
        public string   FileName { get; set; }
        public string   OldPath  { get; set; }
        public string   NewPath  { get; set; }
        public string   Remark   { get; set; }
    }
    public class CompareRow
    {
        public string   Status       { get; set; }   // Matched | Missing in Target | In Target — Not in DB
        public int      AttachID     { get; set; }
        public int      DocKey       { get; set; }
        public DateTime DocDate      { get; set; }
        public string   DocType      { get; set; }
        public string   FileName     { get; set; }
        public string   DbPath       { get; set; }   // DocAttachment.DocPath from DB
        public string   ExpectedPath { get; set; }   // Where file should be in organised folder
    }
}
