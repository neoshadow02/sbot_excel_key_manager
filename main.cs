// =============================================================================
// sbot_excel_key_manager — Excel Key Manager & Modular OpenXML Engine for Streamer.bot
// Repository:  https://github.com/neoshadow02/sbot_excel_key_manager
// Author:      NEoShadow02
// License:     Apache-2.0
// Compatible:  C# 7.3 / .NET Framework 4.8 (Streamer.bot v1.0.7+)
//
// Required Portable References in Execute C# Code (12 standard .NET 4.8 + JSON):
//   - C:\Windows\Microsoft.NET\Framework64\v4.0.30319\mscorlib.dll
//   - C:\Windows\Microsoft.NET\Framework64\v4.0.30319\System.dll
//   - C:\Windows\Microsoft.NET\Framework64\v4.0.30319\System.Core.dll
//   - .\Newtonsoft.Json.dll
//   - C:\Windows\Microsoft.NET\Framework64\v4.0.30319\WPF\PresentationFramework.dll
//   - C:\Windows\Microsoft.NET\Framework64\v4.0.30319\WPF\PresentationCore.dll
//   - C:\Windows\Microsoft.NET\Framework64\v4.0.30319\WPF\WindowsBase.dll
//   - C:\Windows\Microsoft.NET\Framework64\v4.0.30319\System.Xaml.dll
//   - C:\Windows\Microsoft.NET\Framework64\v4.0.30319\System.IO.Compression.dll
//   - C:\Windows\Microsoft.NET\Framework64\v4.0.30319\System.IO.Compression.FileSystem.dll
//   - C:\Windows\Microsoft.NET\Framework64\v4.0.30319\System.Xml.dll
//   - C:\Windows\Microsoft.NET\Framework64\v4.0.30319\System.Xml.Linq.dll
//
// CRITICAL: NEVER add 'using System.Windows.Shapes;' (CS0104 Path collision)!
// =============================================================================

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Net;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Threading;
using System.Xml;
using System.Xml.Linq;
using Microsoft.Win32;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

public class CPHInline
{
    // =========================================================================
    // 01 - CONSTANTS, GLOBAL KEYS & STATE LOCK
    // =========================================================================
    private const string ScriptVersion = "1.1.1";
    private const string DefaultUpdateChannel = "stable";
    private const string LogTag = "[Excel]";
    private const string GitHubRepoOwner = "neoshadow02";
    private const string GitHubRepoName = "sbot_excel_key_manager";
    private const string GitHubRepoUrl = "https://github.com/" + GitHubRepoOwner + "/" + GitHubRepoName;
    private const string GitHubLatestReleaseUrl = "https://api.github.com/repos/" + GitHubRepoOwner + "/" + GitHubRepoName + "/releases/latest";
    private const string GitHubDevCommitUrl = "https://api.github.com/repos/" + GitHubRepoOwner + "/" + GitHubRepoName + "/commits/dev";
    private const string GitHubReleasesFallbackUrl = "https://github.com/" + GitHubRepoOwner + "/" + GitHubRepoName + "/releases/latest";
    private const string GitHubDevBranchUrl = "https://github.com/" + GitHubRepoOwner + "/" + GitHubRepoName + "/tree/dev";
    private const string GitHubReleaseUrlPrefix = "https://github.com/" + GitHubRepoOwner + "/" + GitHubRepoName + "/";
    private const string GitHubRawFileUrlTemplate = "https://raw.githubusercontent.com/" + GitHubRepoOwner + "/" + GitHubRepoName + "/{0}/{1}";
    private const bool RequireSha256Verification = true; // Strict supply-chain integrity check against SHA256SUMS
    private const string Sha256SumsFileName = "SHA256SUMS";
    private const int MaxSha256SumsBytes = 64 * 1024;
    private const string GitHubDevCommitsListUrl = "https://api.github.com/repos/" + GitHubRepoOwner + "/" + GitHubRepoName + "/commits?sha=dev&per_page=20";
    private const string GitHubReleasesListUrl = "https://api.github.com/repos/" + GitHubRepoOwner + "/" + GitHubRepoName + "/releases?per_page=15";
    private const string GitHubDevCommitsWebUrl = "https://github.com/" + GitHubRepoOwner + "/" + GitHubRepoName + "/commits/dev";
    private const string GitHubReleasesWebUrl = "https://github.com/" + GitHubRepoOwner + "/" + GitHubRepoName + "/releases";

    private const string PluginsRootFolderName = "plugins";
    private const string PluginDataFolderName = "data";
    private const string PluginBackupsFolderName = "backups";
    private const string PluginXlsxBackupsFolderName = "xlsx_backups";
    private const string PluginUpdatesFolderName = "updates";
    private const string PluginSettingsFileName = "settings.json";
    private const string PluginReadmeLinkFileName = "readme.lnk";
    private const string PluginReadmeUrlFallbackFileName = "readme.url";
    private const string GitHubTokenFileName = "github_token.txt";
    private const string GitHubTokenEnvVar = "SBOT_EXCEL_GITHUB_TOKEN";

    private const string ClaimHistoryFileName = "claim_history.json";
    private const string ClaimedLedgerFileName = "claimed_ledger.json";
    private const string PendingWritesFileName = "pending_writes.json";
    private const string PendingPickFileName = "pending_pick.json";

    private const int MaxSettingsBackups = 10;
    private const int MaxClaimHistoryEntries = 500;
    private const int UpdateCheckIntervalHours = 24;
    private const int ManualUpdateCooldownSeconds = 15;
    private const int UpdateCheckTimeoutMs = 8000;
    private const int UpdateDownloadTimeoutMs = 15000;
    private const int MaxChatMessageLength = 490;
    private const int MaxReleaseJsonBytes = 512 * 1024;
    private const int MaxChangelogJsonBytes = 512 * 1024;
    private const int MaxImportDownloadBytes = 2 * 1024 * 1024;
    private const int MaxImportDecompressedBytes = 4 * 1024 * 1024;

    private const string GlobalPrefix = "sbot_excel_key_manager_";
    private const string LegacyGlobalPrefix = "SBOT_EXCEL_";
    private const string VarLanguage = GlobalPrefix + "excelLanguage";
    private const string VarCheckForUpdates = GlobalPrefix + "excelCheckForUpdates";
    private const string VarUpdateNotifyChat = GlobalPrefix + "excelUpdateNotifyChat";
    private const string VarUpdateChannel = GlobalPrefix + "excelUpdateChannel";
    private const string VarScriptVersion = GlobalPrefix + "script_version";
    private const string VarLatestVersion = GlobalPrefix + "latest_version";
    private const string VarUpdateAvailable = GlobalPrefix + "update_available";
    private const string VarLastUpdateCheckIso = GlobalPrefix + "last_update_check_iso";
    private const string VarLastManualUpdateIso = GlobalPrefix + "last_manual_update_iso";
    private const string VarInstalledDevSha = GlobalPrefix + "installed_dev_sha";
    private const string VarLatestDevSha = GlobalPrefix + "latest_dev_sha";

    private const string VarExcelFilePath = GlobalPrefix + "file_path";
    private const string VarExcelSheetName = GlobalPrefix + "sheet_name";
    private const string VarSelectionMode = GlobalPrefix + "selection_mode";
    private const string VarAvailableKeysCount = GlobalPrefix + "available_keys_count";
    private const string VarUsedKeysCount = GlobalPrefix + "used_keys_count";
    private const string VarPendingWritesCount = GlobalPrefix + "pending_writes_count";
    private const string VarNextPrize = GlobalPrefix + "next_prize";
    private const string VarLastWinner = GlobalPrefix + "last_winner";
    private const string VarLastGame = GlobalPrefix + "last_game";
    private const string VarPickActive = GlobalPrefix + "pick_active";
    private const string VarPickWinner = GlobalPrefix + "pick_winner";
    private const string VarPickMax = GlobalPrefix + "pick_max";

    private const string DefaultClaimHookActionName = "[Excel Key Manager] - Giveaway - Claim & Whisper Key";
    private const string DefaultGiveawayStartActionName = "[Giveaway] - Start Template (Stream Deck / Online Deck)";
    private const string DefaultMaintenanceTimerName = "[Excel Key Manager] - Timer - Maintenance";

    private static readonly object StateLock = new object();
    private static readonly object UiLock = new object();
    private static readonly Random Rng = new Random();
    private static string _tableStamp;
    private static ExcelTableReadResult _table;
    private static Window ActiveSettingsWindow;
    private static readonly Dictionary<string, List<ChangelogEntry>> ChangelogCache = new Dictionary<string, List<ChangelogEntry>>(StringComparer.OrdinalIgnoreCase);

    private static readonly TimeSpan RegexTimeout = TimeSpan.FromMilliseconds(200);
    private static readonly Regex StrictTagNameRegex = new Regex(@"^[vV]?\d+\.\d+(?:\.\d+){0,2}(?:-[0-9A-Za-z.-]+)?$", RegexOptions.Compiled, RegexTimeout);
    private static readonly Regex StrictCleanVersionRegex = new Regex(@"^\d+\.\d+(?:\.\d+){0,2}$", RegexOptions.Compiled, RegexTimeout);
    private static readonly Regex StrictCommitShaRegex = new Regex(@"^[0-9a-fA-F]{7,64}$", RegexOptions.Compiled, RegexTimeout);
    private static readonly Regex StrictUpdateFolderNameRegex = new Regex(@"^(?:\d+\.\d+(?:\.\d+){0,2}|dev-[0-9a-fA-F]{7,12})$", RegexOptions.Compiled, RegexTimeout);
    private static readonly Regex CellRefRegex = new Regex(@"^([A-Za-z]{1,3})(\d+)$", RegexOptions.Compiled, RegexTimeout);

    private static readonly string[] CustomMessageKeys = new string[]
    {
        "excelMsgWhisperKey",
        "excelMsgChatDelivered",
        "excelMsgChatWhisperFailed",
        "excelMsgPickPrompt",
        "excelMsgPickPromptNoTimeout",
        "excelMsgPickInvalidRange",
        "excelMsgPickNotWinner",
        "excelMsgPickNoActive",
        "excelMsgPickTimeoutRandom",
        "excelMsgPickTimeoutCancel",
        "excelMsgNoKeysAvailable",
        "excelMsgPermissionDenied",
        "excelMsgUpdateAvailable",
        "excelMsgUpdateUpToDate",
        "excelMsgUpdateCheckFailed",
        "excelMsgUpdateDenied",
        "excelMsgUpdateDownloadSuccess",
        "excelMsgUpdateDownloadFileOnly",
        "excelMsgUpdateDownloadFailed",
        "excelMsgUpdateDownloadDenied"
    };

    // =========================================================================
    // 02 - MODULAR REUSABLE OPENXML EXCEL ENGINE (ZERO EXTERNAL DEPENDENCIES)
    //      Works on any .xlsx file while preserving all other sheets (e.g.
    //      Tabelle3), charts, styles, tables (table1.xml), AutoFilters and
    //      formulas (SUBTOTAL, COUNTA, etc.).
    // =========================================================================
    public class ExcelCellUpdate
    {
        public int RowIndex { get; set; }
        public string ColumnLetter { get; set; }
        public string Value { get; set; }

        public ExcelCellUpdate() { }

        public ExcelCellUpdate(int rowIndex, string columnLetter, string value)
        {
            RowIndex = rowIndex;
            ColumnLetter = (columnLetter ?? "").Trim().ToUpperInvariant();
            Value = value ?? "";
        }
    }

    public class ExcelSheetRow
    {
        public int RowIndex { get; set; }
        public Dictionary<string, string> Cells { get; set; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        public Dictionary<string, string> Formulas { get; set; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

        public string GetCell(string colLetter)
        {
            if (string.IsNullOrEmpty(colLetter) || Cells == null) return "";
            string val;
            return Cells.TryGetValue(colLetter.Trim().ToUpperInvariant(), out val) ? (val ?? "") : "";
        }
    }

    public class ExcelTableReadResult
    {
        public bool Success { get; set; }
        public string ErrorMessage { get; set; } = "";
        public string ResolvedSheetName { get; set; } = "";
        public string WorksheetEntryPath { get; set; } = "";
        public List<string> AllSheetNames { get; set; } = new List<string>();
        public Dictionary<string, string> HeaderToColumn { get; set; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        public List<ExcelSheetRow> Rows { get; set; } = new List<ExcelSheetRow>();
        public string CellJ1Formula { get; set; } = "";
        public string CellJ1CachedValue { get; set; } = "";
    }

    public class ExcelWriteResult
    {
        public bool Success { get; set; }
        public bool FileLocked { get; set; }
        public string BackupPath { get; set; } = "";
        public string ErrorMessage { get; set; } = "";
    }

    public static class ExcelWorkbookEngine
    {
        private static readonly XNamespace MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private static readonly XNamespace DocRelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private static readonly XNamespace PkgRelNs = "http://schemas.openxmlformats.org/package/2006/relationships";
        private static readonly XNamespace XmlNs = XNamespace.Xml;

        public static int ColumnLetterToIndex(string col)
        {
            if (string.IsNullOrWhiteSpace(col)) return 0;
            string clean = col.Trim().ToUpperInvariant();
            int sum = 0;
            for (int i = 0; i < clean.Length; i++)
            {
                char ch = clean[i];
                if (ch < 'A' || ch > 'Z') return 0;
                sum = sum * 26 + (ch - 'A' + 1);
            }
            return sum;
        }

        public static string IndexToColumnLetter(int index)
        {
            if (index <= 0) return "";
            StringBuilder sb = new StringBuilder();
            int n = index;
            while (n > 0)
            {
                int rem = (n - 1) % 26;
                sb.Insert(0, (char)('A' + rem));
                n = (n - 1) / 26;
            }
            return sb.ToString();
        }

        public static bool TryParseCellRef(string cellRef, out string colLetter, out int rowIndex)
        {
            colLetter = "";
            rowIndex = 0;
            if (string.IsNullOrWhiteSpace(cellRef)) return false;
            Match m = CellRefRegex.Match(cellRef.Trim());
            if (!m.Success) return false;
            colLetter = m.Groups[1].Value.ToUpperInvariant();
            return int.TryParse(m.Groups[2].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out rowIndex) && rowIndex > 0;
        }

        public static bool IsSharingViolation(IOException ex)
        {
            if (ex == null) return false;
            int hr = ex.HResult & 0xFFFF;
            // ERROR_SHARING_VIOLATION = 32, ERROR_LOCK_VIOLATION = 33
            return hr == 32 || hr == 33 ||
                   (ex.Message != null && (
                       ex.Message.IndexOf("being used by another process", StringComparison.OrdinalIgnoreCase) >= 0 ||
                       ex.Message.IndexOf("von einem anderen Prozess verwendet", StringComparison.OrdinalIgnoreCase) >= 0 ||
                       ex.Message.IndexOf("sharing violation", StringComparison.OrdinalIgnoreCase) >= 0));
        }

        public static ExcelTableReadResult ReadSheetRows(string xlsxPath, string sheetName, int headerRow = 1)
        {
            var result = new ExcelTableReadResult();
            if (string.IsNullOrWhiteSpace(xlsxPath) || !File.Exists(xlsxPath))
            {
                result.ErrorMessage = "Excel-Datei nicht gefunden: " + (xlsxPath ?? "");
                return result;
            }

            string tempCopy = null;
            try
            {
                tempCopy = Path.Combine(Path.GetTempPath(), "sbot_excel_key_manager_read_" + Guid.NewGuid().ToString("N") + ".xlsx");
                using (var src = new FileStream(xlsxPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                using (var dst = new FileStream(tempCopy, FileMode.Create, FileAccess.Write, FileShare.None))
                {
                    src.CopyTo(dst);
                }

                using (var zip = ZipFile.OpenRead(tempCopy))
                {
                    List<string> allSheets;
                    string resolvedName;
                    string sheetEntryPath = ResolveWorksheetEntryPath(zip, sheetName, out resolvedName, out allSheets);
                    result.AllSheetNames = allSheets;
                    result.ResolvedSheetName = resolvedName;
                    result.WorksheetEntryPath = sheetEntryPath;

                    if (string.IsNullOrEmpty(sheetEntryPath))
                    {
                        result.ErrorMessage = "Tabellenblatt '" + (sheetName ?? "") + "' wurde in der Arbeitsmappe nicht gefunden.";
                        return result;
                    }

                    List<string> sharedStrings = ReadSharedStrings(zip);
                    ZipArchiveEntry sheetEntry = zip.GetEntry(sheetEntryPath);
                    if (sheetEntry == null)
                    {
                        result.ErrorMessage = "Worksheet-XML nicht gefunden: " + sheetEntryPath;
                        return result;
                    }

                    XDocument sheetDoc;
                    using (var s = sheetEntry.Open())
                    {
                        sheetDoc = XDocument.Load(s);
                    }

                    XElement sheetData = sheetDoc.Root != null ? sheetDoc.Root.Element(MainNs + "sheetData") : null;
                    if (sheetData == null)
                    {
                        result.Success = true;
                        return result;
                    }

                    foreach (XElement rowEl in sheetData.Elements(MainNs + "row"))
                    {
                        int rIdx = 0;
                        XAttribute rAttr = rowEl.Attribute("r");
                        if (rAttr != null)
                            int.TryParse(rAttr.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out rIdx);

                        var rowData = new ExcelSheetRow { RowIndex = rIdx };
                        bool hasAnyContent = false;

                        foreach (XElement cEl in rowEl.Elements(MainNs + "c"))
                        {
                            XAttribute refAttr = cEl.Attribute("r");
                            if (refAttr == null) continue;
                            string col;
                            int cellRow;
                            if (!TryParseCellRef(refAttr.Value, out col, out cellRow)) continue;
                            if (rowData.RowIndex <= 0) rowData.RowIndex = cellRow;

                            XElement fEl = cEl.Element(MainNs + "f");
                            if (fEl != null && !string.IsNullOrEmpty(fEl.Value))
                                rowData.Formulas[col] = fEl.Value;

                            string val = ExtractCellValue(cEl, sharedStrings);
                            if (!string.IsNullOrEmpty(val))
                            {
                                rowData.Cells[col] = val;
                                hasAnyContent = true;
                            }

                            if (cellRow == 1 && string.Equals(col, "J", StringComparison.OrdinalIgnoreCase))
                            {
                                if (fEl != null) result.CellJ1Formula = fEl.Value ?? "";
                                result.CellJ1CachedValue = val ?? "";
                            }
                        }

                        if (rowData.RowIndex == headerRow)
                        {
                            foreach (var kv in rowData.Cells)
                            {
                                string hdr = (kv.Value ?? "").Trim();
                                if (!string.IsNullOrEmpty(hdr) && !result.HeaderToColumn.ContainsKey(hdr))
                                    result.HeaderToColumn[hdr] = kv.Key;
                            }
                        }

                        if (hasAnyContent || rowData.Formulas.Count > 0)
                            result.Rows.Add(rowData);
                    }

                    result.Success = true;
                    return result;
                }
            }
            catch (Exception ex)
            {
                result.ErrorMessage = ex.Message;
                return result;
            }
            finally
            {
                if (!string.IsNullOrEmpty(tempCopy))
                {
                    try { if (File.Exists(tempCopy)) File.Delete(tempCopy); } catch { }
                }
            }
        }

        public static string ReadSingleCell(string xlsxPath, string sheetName, string cellRef, out string error)
        {
            error = "";
            string col;
            int rowIdx;
            if (!TryParseCellRef(cellRef, out col, out rowIdx))
            {
                error = "Ungültige Zellreferenz: " + (cellRef ?? "");
                return "";
            }
            ExcelTableReadResult table = ReadSheetRows(xlsxPath, sheetName, 1);
            if (!table.Success)
            {
                error = table.ErrorMessage;
                return "";
            }
            for (int i = 0; i < table.Rows.Count; i++)
            {
                if (table.Rows[i].RowIndex == rowIdx)
                    return table.Rows[i].GetCell(col);
            }
            return "";
        }

        public static ExcelWriteResult ApplyCellUpdates(
            string xlsxPath,
            string sheetName,
            List<ExcelCellUpdate> updates,
            string backupDir,
            int maxBackups,
            DateTime utcNow)
        {
            var res = new ExcelWriteResult();
            if (string.IsNullOrWhiteSpace(xlsxPath) || !File.Exists(xlsxPath))
            {
                res.ErrorMessage = "Excel-Datei nicht gefunden: " + (xlsxPath ?? "");
                return res;
            }
            if (updates == null || updates.Count == 0)
            {
                res.Success = true;
                return res;
            }

            // Early lock check: verify exclusive write access before building backup/temp
            try
            {
                using (var testStream = new FileStream(xlsxPath, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                {
                    // File is unlocked and writable
                }
            }
            catch (IOException ioEx)
            {
                res.FileLocked = IsSharingViolation(ioEx);
                res.ErrorMessage = res.FileLocked
                    ? "Excel-Datei ist aktuell gesperrt (vermutlich in Microsoft Excel geöffnet)."
                    : ioEx.Message;
                return res;
            }
            catch (UnauthorizedAccessException uaEx)
            {
                res.ErrorMessage = "Keine Schreibberechtigung für Excel-Datei: " + uaEx.Message;
                return res;
            }

            string tempPath = xlsxPath + ".sbot_" + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                // 1. Rotating backup of original .xlsx
                if (!string.IsNullOrWhiteSpace(backupDir) && maxBackups > 0)
                {
                    try
                    {
                        Directory.CreateDirectory(backupDir);
                        string baseName = Path.GetFileNameWithoutExtension(xlsxPath);
                        string stamp = utcNow.ToString("yyyyMMdd_HHmmss_fff", CultureInfo.InvariantCulture);
                        string backupPath = Path.Combine(backupDir, baseName + "_" + stamp + ".xlsx");
                        File.Copy(xlsxPath, backupPath, true);
                        res.BackupPath = backupPath;

                        string[] existing = Directory.GetFiles(backupDir, baseName + "_*.xlsx");
                        if (existing.Length > maxBackups)
                        {
                            Array.Sort(existing, StringComparer.OrdinalIgnoreCase);
                            int toDelete = existing.Length - maxBackups;
                            for (int i = 0; i < toDelete; i++)
                            {
                                try { File.Delete(existing[i]); } catch { }
                            }
                        }
                    }
                    catch { }
                }

                // 2. Copy to temp and edit OpenXML ZIP in-place (preserving ALL other sheets, charts, styles, tables & formulas)
                File.Copy(xlsxPath, tempPath, true);

                using (var zip = ZipFile.Open(tempPath, ZipArchiveMode.Update))
                {
                    List<string> allSheets;
                    string resolvedName;
                    string sheetEntryPath = ResolveWorksheetEntryPath(zip, sheetName, out resolvedName, out allSheets);
                    if (string.IsNullOrEmpty(sheetEntryPath))
                    {
                        res.ErrorMessage = "Tabellenblatt '" + (sheetName ?? "") + "' nicht gefunden.";
                        return res;
                    }

                    ZipArchiveEntry sheetEntry = zip.GetEntry(sheetEntryPath);
                    if (sheetEntry == null)
                    {
                        res.ErrorMessage = "Worksheet-XML nicht gefunden: " + sheetEntryPath;
                        return res;
                    }

                    XDocument sheetDoc;
                    using (var s = sheetEntry.Open())
                    {
                        sheetDoc = XDocument.Load(s);
                    }

                    XElement sheetData = sheetDoc.Root != null ? sheetDoc.Root.Element(MainNs + "sheetData") : null;
                    if (sheetData == null)
                    {
                        res.ErrorMessage = "Ungültige Worksheet-Struktur (sheetData fehlt).";
                        return res;
                    }

                    for (int i = 0; i < updates.Count; i++)
                    {
                        ExcelCellUpdate u = updates[i];
                        if (u == null || u.RowIndex <= 0 || string.IsNullOrWhiteSpace(u.ColumnLetter))
                            continue;
                        SetInlineStringCell(sheetData, u.RowIndex, u.ColumnLetter.Trim().ToUpperInvariant(), u.Value ?? "");
                    }

                    // Write updated worksheet XML back into ZIP entry
                    sheetEntry.Delete();
                    ZipArchiveEntry newSheetEntry = zip.CreateEntry(sheetEntryPath, CompressionLevel.Optimal);
                    using (var outStream = newSheetEntry.Open())
                    using (var writer = XmlWriter.Create(outStream, new XmlWriterSettings
                    {
                        Encoding = new UTF8Encoding(false),
                        Indent = false,
                        OmitXmlDeclaration = false
                    }))
                    {
                        sheetDoc.Save(writer);
                    }

                    // Ensure Excel recalculates all formulas (SUBTOTAL, COUNTA in J1, Tabelle3 stats) on next open
                    SetFullCalcOnLoad(zip);
                }

                // 3. Replace original file atomically (with brief retry for transient antivirus/sync locks)
                IOException lastIo = null;
                for (int attempt = 0; attempt < 3; attempt++)
                {
                    try
                    {
                        File.Replace(tempPath, xlsxPath, null);
                        lastIo = null;
                        break;
                    }
                    catch (IOException ioEx)
                    {
                        lastIo = ioEx;
                        if (attempt < 2) Thread.Sleep(150);
                    }
                }

                if (lastIo != null)
                {
                    res.FileLocked = IsSharingViolation(lastIo);
                    res.ErrorMessage = res.FileLocked
                        ? "Excel-Datei wurde während des Speicherns gesperrt (in Excel geöffnet)."
                        : lastIo.Message;
                    return res;
                }

                res.Success = true;
                return res;
            }
            catch (IOException ioEx)
            {
                res.FileLocked = IsSharingViolation(ioEx);
                res.ErrorMessage = ioEx.Message;
                return res;
            }
            catch (Exception ex)
            {
                res.ErrorMessage = ex.Message;
                return res;
            }
            finally
            {
                try { if (File.Exists(tempPath)) File.Delete(tempPath); } catch { }
            }
        }

        private static string ResolveWorksheetEntryPath(ZipArchive zip, string requestedSheetName, out string resolvedName, out List<string> allSheetNames)
        {
            resolvedName = "";
            allSheetNames = new List<string>();

            ZipArchiveEntry wbEntry = zip.GetEntry("xl/workbook.xml");
            ZipArchiveEntry relsEntry = zip.GetEntry("xl/_rels/workbook.xml.rels");
            if (wbEntry == null || relsEntry == null) return "";

            XDocument wbDoc;
            using (var s = wbEntry.Open()) { wbDoc = XDocument.Load(s); }
            XDocument relsDoc;
            using (var s = relsEntry.Open()) { relsDoc = XDocument.Load(s); }

            var relMap = new Dictionary<string, string>(StringComparer.Ordinal);
            if (relsDoc.Root != null)
            {
                foreach (XElement rel in relsDoc.Root.Elements(PkgRelNs + "Relationship"))
                {
                    XAttribute idAttr = rel.Attribute("Id");
                    XAttribute targetAttr = rel.Attribute("Target");
                    if (idAttr != null && targetAttr != null)
                        relMap[idAttr.Value] = targetAttr.Value;
                }
            }

            string firstTarget = "";
            string firstName = "";
            string matchedTarget = "";

            XElement sheetsEl = wbDoc.Root != null ? wbDoc.Root.Element(MainNs + "sheets") : null;
            if (sheetsEl != null)
            {
                foreach (XElement sheet in sheetsEl.Elements(MainNs + "sheet"))
                {
                    string name = sheet.Attribute("name") != null ? sheet.Attribute("name").Value : "";
                    string rId = sheet.Attribute(DocRelNs + "id") != null ? sheet.Attribute(DocRelNs + "id").Value : "";
                    if (!string.IsNullOrEmpty(name)) allSheetNames.Add(name);

                    string target;
                    if (string.IsNullOrEmpty(rId) || !relMap.TryGetValue(rId, out target)) continue;
                    string normalizedTarget = NormalizeZipEntryPath(target);

                    if (string.IsNullOrEmpty(firstTarget))
                    {
                        firstTarget = normalizedTarget;
                        firstName = name;
                    }

                    if (!string.IsNullOrWhiteSpace(requestedSheetName) &&
                        string.Equals(name, requestedSheetName.Trim(), StringComparison.OrdinalIgnoreCase))
                    {
                        matchedTarget = normalizedTarget;
                        resolvedName = name;
                    }
                }
            }

            if (!string.IsNullOrEmpty(matchedTarget))
                return matchedTarget;

            if (string.IsNullOrWhiteSpace(requestedSheetName) && !string.IsNullOrEmpty(firstTarget))
            {
                resolvedName = firstName;
                return firstTarget;
            }

            return "";
        }

        private static string NormalizeZipEntryPath(string target)
        {
            string clean = (target ?? "").Replace('\\', '/').TrimStart('/');
            if (clean.StartsWith("xl/", StringComparison.OrdinalIgnoreCase))
                return clean;
            return "xl/" + clean;
        }

        private static List<string> ReadSharedStrings(ZipArchive zip)
        {
            var list = new List<string>();
            ZipArchiveEntry ssEntry = zip.GetEntry("xl/sharedStrings.xml");
            if (ssEntry == null) return list;

            XDocument ssDoc;
            using (var s = ssEntry.Open()) { ssDoc = XDocument.Load(s); }
            if (ssDoc.Root == null) return list;

            foreach (XElement si in ssDoc.Root.Elements(MainNs + "si"))
            {
                StringBuilder sb = new StringBuilder();
                foreach (XElement t in si.Descendants(MainNs + "t"))
                    sb.Append(t.Value);
                list.Add(sb.ToString());
            }
            return list;
        }

        private static string ExtractCellValue(XElement cellEl, List<string> sharedStrings)
        {
            string cellType = cellEl.Attribute("t") != null ? cellEl.Attribute("t").Value : "";
            if (cellType == "inlineStr")
            {
                XElement isEl = cellEl.Element(MainNs + "is");
                if (isEl == null) return "";
                StringBuilder sb = new StringBuilder();
                foreach (XElement t in isEl.Descendants(MainNs + "t"))
                    sb.Append(t.Value);
                return sb.ToString();
            }

            XElement vEl = cellEl.Element(MainNs + "v");
            if (vEl == null) return "";
            string raw = vEl.Value ?? "";

            if (cellType == "s")
            {
                int idx;
                if (int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out idx) &&
                    idx >= 0 && idx < sharedStrings.Count)
                {
                    return sharedStrings[idx];
                }
                return "";
            }
            if (cellType == "b")
                return raw == "1" ? "TRUE" : "FALSE";

            return raw;
        }

        private static void SetInlineStringCell(XElement sheetData, int rowIndex, string colLetter, string value)
        {
            XElement targetRow = null;
            XElement insertBeforeRow = null;

            foreach (XElement row in sheetData.Elements(MainNs + "row"))
            {
                int r;
                XAttribute rAttr = row.Attribute("r");
                if (rAttr != null && int.TryParse(rAttr.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out r))
                {
                    if (r == rowIndex)
                    {
                        targetRow = row;
                        break;
                    }
                    if (r > rowIndex && insertBeforeRow == null)
                    {
                        insertBeforeRow = row;
                        break;
                    }
                }
            }

            if (targetRow == null)
            {
                targetRow = new XElement(MainNs + "row", new XAttribute("r", rowIndex.ToString(CultureInfo.InvariantCulture)));
                if (insertBeforeRow != null) insertBeforeRow.AddBeforeSelf(targetRow);
                else sheetData.Add(targetRow);
            }

            string cellRef = colLetter + rowIndex.ToString(CultureInfo.InvariantCulture);
            int targetColIdx = ColumnLetterToIndex(colLetter);

            XElement targetCell = null;
            XElement insertBeforeCell = null;

            foreach (XElement c in targetRow.Elements(MainNs + "c"))
            {
                XAttribute refAttr = c.Attribute("r");
                if (refAttr == null) continue;
                string existingCol;
                int existingRow;
                if (!TryParseCellRef(refAttr.Value, out existingCol, out existingRow)) continue;
                int existingColIdx = ColumnLetterToIndex(existingCol);
                if (existingColIdx == targetColIdx)
                {
                    targetCell = c;
                    break;
                }
                if (existingColIdx > targetColIdx && insertBeforeCell == null)
                {
                    insertBeforeCell = c;
                    break;
                }
            }

            string preservedStyle = targetCell != null && targetCell.Attribute("s") != null
                ? targetCell.Attribute("s").Value
                : null;

            if (targetCell == null)
            {
                targetCell = new XElement(MainNs + "c", new XAttribute("r", cellRef));
                if (insertBeforeCell != null) insertBeforeCell.AddBeforeSelf(targetCell);
                else targetRow.Add(targetCell);
            }
            else
            {
                targetCell.RemoveNodes();
                targetCell.RemoveAttributes();
                targetCell.SetAttributeValue("r", cellRef);
                if (!string.IsNullOrEmpty(preservedStyle))
                    targetCell.SetAttributeValue("s", preservedStyle);
            }

            if (!string.IsNullOrEmpty(value))
            {
                targetCell.SetAttributeValue("t", "inlineStr");
                var tEl = new XElement(MainNs + "t", value);
                if (value.Length > 0 && (char.IsWhiteSpace(value[0]) || char.IsWhiteSpace(value[value.Length - 1])))
                    tEl.SetAttributeValue(XmlNs + "space", "preserve");
                targetCell.Add(new XElement(MainNs + "is", tEl));
            }
        }

        private static void SetFullCalcOnLoad(ZipArchive zip)
        {
            ZipArchiveEntry wbEntry = zip.GetEntry("xl/workbook.xml");
            if (wbEntry == null) return;

            XDocument wbDoc;
            using (var s = wbEntry.Open()) { wbDoc = XDocument.Load(s); }
            if (wbDoc.Root == null) return;

            XElement calcPr = wbDoc.Root.Element(MainNs + "calcPr");
            if (calcPr == null)
            {
                calcPr = new XElement(MainNs + "calcPr");
                XElement anchor = wbDoc.Root.Element(MainNs + "definedNames") ?? wbDoc.Root.Element(MainNs + "sheets");
                if (anchor != null)
                {
                    anchor.AddAfterSelf(calcPr);
                }
                else
                {
                    XElement extLst = wbDoc.Root.Element(MainNs + "extLst");
                    if (extLst != null) extLst.AddBeforeSelf(calcPr);
                    else wbDoc.Root.Add(calcPr);
                }
            }
            calcPr.SetAttributeValue("fullCalcOnLoad", "1");

            wbEntry.Delete();
            ZipArchiveEntry newWbEntry = zip.CreateEntry("xl/workbook.xml", CompressionLevel.Optimal);
            using (var outStream = newWbEntry.Open())
            using (var writer = XmlWriter.Create(outStream, new XmlWriterSettings
            {
                Encoding = new UTF8Encoding(false),
                Indent = false,
                OmitXmlDeclaration = false
            }))
            {
                wbDoc.Save(writer);
            }
        }
    }

    // =========================================================================
    // 03 - GIVEAWAY KEY MANAGER, LEDGER, PENDING-WRITE-QUEUE & CLAIM HISTORY
    // =========================================================================
    public class KeyEntry
    {
        public int RowIndex { get; set; }
        public int AvailableNumber { get; set; } // 1..N among currently unused keys (matches J1!)
        public string Key { get; set; } = "";
        public string Game { get; set; } = "";
        public string Platform { get; set; } = "";
        public string User { get; set; } = "";
        public string Used { get; set; } = "";
        public bool IsAvailable { get; set; }
        public bool IsLedgerLocked { get; set; }
    }

    public class KeyInventorySnapshot
    {
        public bool Success { get; set; }
        public string ErrorMessage { get; set; } = "";
        public string ResolvedSheetName { get; set; } = "";
        public string EffectiveColKeys { get; set; } = "B";
        public string EffectiveColGame { get; set; } = "C";
        public string EffectiveColPlatform { get; set; } = "D";
        public string EffectiveColUser { get; set; } = "E";
        public string EffectiveColUsed { get; set; } = "F";
        public int TotalKeys { get; set; }
        public int AvailableCount { get; set; }
        public int UsedCount { get; set; }
        public List<KeyEntry> AllEntries { get; set; } = new List<KeyEntry>();
        public List<KeyEntry> AvailableEntries { get; set; } = new List<KeyEntry>();
    }

    public class ClaimHistoryEntry
    {
        public string Id { get; set; } = "";
        public string TimestampUtc { get; set; } = "";
        public int RowIndex { get; set; }
        public string Game { get; set; } = "";
        public string Platform { get; set; } = "";
        public string Key { get; set; } = "";
        public string WinnerDisplay { get; set; } = "";
        public string WinnerLogin { get; set; } = "";
        public string WinnerId { get; set; } = "";
        public string SelectionMode { get; set; } = "";
        public int PickedNumber { get; set; }
        public bool WhisperSent { get; set; }
        public string WhisperAccount { get; set; } = "Broadcaster";
        public bool ExcelSynced { get; set; }
        public string ExcelNote { get; set; } = "";
    }

    public class PendingExcelWrite
    {
        public string Id { get; set; } = "";
        public string CreatedUtc { get; set; } = "";
        public string XlsxPath { get; set; } = "";
        public string SheetName { get; set; } = "";
        public int RowIndex { get; set; }
        public string UserColumn { get; set; } = "E";
        public string UserValue { get; set; } = "";
        public string UsedColumn { get; set; } = "F";
        public string UsedValue { get; set; } = "x";
        public string ClaimHistoryId { get; set; } = "";
        public string Game { get; set; } = "";
    }

    public class ClaimedLedgerData
    {
        public Dictionary<string, string> ClaimedKeys { get; set; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        public Dictionary<string, string> ClaimedRows { get; set; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
    }

    public class PendingPickState
    {
        public bool Active { get; set; }
        public string WinnerDisplay { get; set; } = "";
        public string WinnerLogin { get; set; } = "";
        public string WinnerId { get; set; } = "";
        public string Prize { get; set; } = "";
        public int MaxAvailable { get; set; }
        public string StartedUtc { get; set; } = "";
        public string DeadlineUtc { get; set; } = "";
        public string PickCommand { get; set; } = "!pick";
    }

    private bool IsDebugModeEnabled()
    {
        try
        {
            PluginSettings s = LoadSettings();
            return s != null && s.DebugMode;
        }
        catch { return false; }
    }

    private void LogDebug(string message)
    {
        if (string.IsNullOrEmpty(message) || !IsDebugModeEnabled()) return;
        try { CPH.LogInfo($"{LogTag} [DEBUG] {SanitizeLogText(message)}"); } catch { }
    }

    private T Exclusive<T>(Func<T> work)
    {
        using (var mutex = new Mutex(false, @"Local\sbot_excel_key_manager"))
        {
            bool owned = false;
            try
            {
                try { owned = mutex.WaitOne(15000); }
                catch (AbandonedMutexException) { owned = true; }
                if (!owned) throw new TimeoutException("Key-Ausgabe ist blockiert.");
                return work();
            }
            finally { if (owned) mutex.ReleaseMutex(); }
        }
    }

    // -------------------------------------------------------------------------
    // STREAMER.BOT ENTRY POINTS
    // -------------------------------------------------------------------------
    public bool Execute()
    {
        try
        {
            string action = GetArgString("excelAction").ToLowerInvariant();
            LogDebug($"Execute: excelAction='{(string.IsNullOrEmpty(action) ? "(empty)" : action)}', user='{GetArgString("user")}'");
            switch (action)
            {
                case "open_gui":
                case "gui":
                    return OpenSettingsGui();
                case "claim":
                case "giveaway_claim":
                    return ClaimGiveawayKey();
                case "pick":
                    return HandlePickCommand();
                case "prepare_prize":
                    return PrepareNextPrize();
                case "flush":
                    return FlushPendingWritesAction();
                case "tick":
                    return MaintenanceTick();
                case "read_cell":
                    return ExcelReadCell();
                case "write_cell":
                    return ExcelWriteCell();
                case "count_available":
                    return ExcelCountAvailableRows();
                case "update":
                    return CheckUpdateManual();
                case "get_update":
                    return DownloadUpdate();
                default:
                    CPH.LogWarn($"{LogTag} Unbekannte excelAction '{SanitizeLogText(action)}' - kein Key ausgegeben.");
                    return true;
            }
        }
        catch (Exception ex)
        {
            CPH.LogError($"{LogTag} Error in Execute: {SanitizeLogText(ex.Message)}");
            return true;
        }
    }

    public bool ClaimGiveawayKey()
    {
        bool result;
        try
        {
            result = Exclusive(ClaimCore);
        }
        catch (Exception ex)
        {
            CPH.LogError($"{LogTag} Error in ClaimGiveawayKey: {SanitizeLogText(ex.Message)}");
            return true;
        }

        try { TryRunScheduledUpdateCheck(GetLanguage()); }
        catch { }
        return result;
    }

    private bool ClaimCore()
    {
        try
        {
            EnsurePluginDirectoryAndReadmeLink();
            PluginSettings settings = LoadSettings();
            string lang = GetLanguage();

            string winnerDisplay = GetArgString("giveawayWinner");
            if (string.IsNullOrEmpty(winnerDisplay)) winnerDisplay = GetArgString("user");
            string winnerLogin = GetArgString("giveawayWinnerLogin");
            if (string.IsNullOrEmpty(winnerLogin)) winnerLogin = GetArgString("userName");
            if (string.IsNullOrEmpty(winnerLogin)) winnerLogin = winnerDisplay;
            string winnerId = GetArgString("giveawayWinnerId");
            if (string.IsNullOrEmpty(winnerId)) winnerId = GetArgString("userId");
            string prize = GetArgString("giveawayPrize");
            if (string.IsNullOrEmpty(prize)) prize = GetArgString("prize");

            if (string.IsNullOrWhiteSpace(winnerLogin))
            {
                CPH.LogWarn($"{LogTag} ClaimGiveawayKey called without winner username (giveawayWinnerLogin / userName).");
                return true;
            }

            if (string.IsNullOrWhiteSpace(winnerDisplay))
                winnerDisplay = winnerLogin;

            KeyInventorySnapshot inv = LoadKeyInventory(settings);
            if (!inv.Success)
            {
                CPH.LogError($"{LogTag} Failed to read Excel inventory: {SanitizeLogText(inv.ErrorMessage)}");
                return true;
            }

            UpdateInventoryGlobals(inv);
            LogDebug($"ClaimGiveawayKey: winner='{winnerLogin}', prize='{prize}', availableKeys={inv.AvailableCount}, mode='{NormalizeSelectionMode(settings.SelectionMode)}'");

            if (inv.AvailableCount <= 0)
            {
                SafeSendMessage(Msg("excelMsgNoKeysAvailable", lang));
                CPH.LogWarn($"{LogTag} No available keys left in '{SanitizeLogText(settings.ExcelFilePath)}'.");
                return true;
            }

            // Priority 1: Check for an explicitly pinned re-raffle key (overrides SelectionMode including winner_pick_number)
            PinnedReraffleState pinned = LoadPinnedReraffleState();
            if (pinned != null && pinned.Active)
            {
                bool prizeMatches = string.IsNullOrWhiteSpace(prize) ||
                    string.IsNullOrWhiteSpace(pinned.Game) ||
                    string.Equals(prize.Trim(), pinned.Game.Trim(), StringComparison.OrdinalIgnoreCase);

                if (!prizeMatches)
                {
                    CPH.LogWarn($"{LogTag} Pinned re-raffle key '{SanitizeLogText(pinned.Game)}' (Row={pinned.RowIndex}) discarded because giveawayPrize='{SanitizeLogText(prize)}' does not match.");
                    ClearPinnedReraffleState();
                }
                else
                {
                    KeyEntry pinnedEntry = FindPinnedReraffleEntry(inv.AvailableEntries, pinned);
                    ClearPinnedReraffleState();
                    if (pinnedEntry != null)
                    {
                        CPH.LogInfo($"{LogTag} Delivering pinned re-raffle key '{SanitizeLogText(pinnedEntry.Game)}' (Row={pinnedEntry.RowIndex}) to '{SanitizeLogText(winnerDisplay)}'.");
                        DeliverKeyToWinner(settings, inv, pinnedEntry, winnerDisplay, winnerLogin, winnerId, "reraffle_pinned", pinnedEntry.AvailableNumber, lang);
                        return true;
                    }
                    CPH.LogWarn($"{LogTag} Pinned re-raffle key '{SanitizeLogText(pinned.Game)}' (Row={pinned.RowIndex}) is no longer available; falling back to normal selection.");
                }
            }

            string mode = NormalizeSelectionMode(settings.SelectionMode);
            if (mode == "winner_pick_number")
            {
                StartNumberPickSession(settings, lang, winnerDisplay, winnerLogin, winnerId, prize, inv.AvailableCount);
                return true;
            }

            KeyEntry selected = SelectAutoKey(inv.AvailableEntries, prize, mode);
            if (selected == null)
            {
                SafeSendMessage(Msg("excelMsgNoKeysAvailable", lang));
                return true;
            }

            DeliverKeyToWinner(settings, inv, selected, winnerDisplay, winnerLogin, winnerId, mode, 0, lang);
            return true;
        }
        catch (Exception ex)
        {
            CPH.LogError($"{LogTag} Error in ClaimGiveawayKey: {SanitizeLogText(ex.Message)}");
            return true;
        }
    }

    public bool HandlePickCommand()
    {
        try
        {
            return Exclusive(HandlePickCore);
        }
        catch (Exception ex)
        {
            CPH.LogError($"{LogTag} Error in HandlePickCommand: {SanitizeLogText(ex.Message)}");
            return true;
        }
    }

    private bool HandlePickCore()
    {
        try
        {
            PluginSettings settings = LoadSettings();
            string lang = GetLanguage();

            string callerDisplay = GetArgString("user");
            string callerLogin = GetArgString("userName");
            if (string.IsNullOrEmpty(callerLogin)) callerLogin = callerDisplay;
            if (string.IsNullOrEmpty(callerDisplay)) callerDisplay = callerLogin;
            string callerId = GetArgString("userId");
            string rawInput = GetArgString("rawInput");

            PendingPickState pick = LoadPendingPickState();
            if (pick == null || !pick.Active)
            {
                SafeSendMessage(Msg("excelMsgPickNoActive", lang).Replace("%user%", SanitizeUserName(callerDisplay)));
                return true;
            }

            bool isWinner = IsSameUser(pick.WinnerId, pick.WinnerLogin, pick.WinnerDisplay, callerId, callerLogin, callerDisplay);
            bool isAdminOverride = settings.AllowModPickOverride && HasAdminPermission(out string _);

            if (!isWinner && !isAdminOverride)
            {
                SafeSendMessage(Msg("excelMsgPickNotWinner", lang)
                    .Replace("%user%", SanitizeUserName(callerDisplay))
                    .Replace("%winner%", SanitizeUserName(pick.WinnerDisplay)));
                return true;
            }

            KeyInventorySnapshot inv = LoadKeyInventory(settings);
            if (!inv.Success)
            {
                CPH.LogError($"{LogTag} HandlePickCommand: Failed to read Excel inventory (keeping active pick state): {SanitizeLogText(inv.ErrorMessage)}");
                return true;
            }
            if (inv.AvailableCount <= 0)
            {
                ClearPendingPickState();
                SafeSendMessage(Msg("excelMsgNoKeysAvailable", lang));
                return true;
            }

            int pickedNum;
            if (!TryParseFirstPositiveInt(rawInput, out pickedNum) || pickedNum < 1 || pickedNum > inv.AvailableCount)
            {
                SafeSendMessage(Msg("excelMsgPickInvalidRange", lang)
                    .Replace("%user%", SanitizeUserName(callerDisplay))
                    .Replace("%max%", inv.AvailableCount.ToString(CultureInfo.InvariantCulture)));
                return true;
            }

            // Pick the k-th currently UNUSED key (1-indexed, matching J1!)
            KeyEntry chosen = inv.AvailableEntries[pickedNum - 1];
            DeliverKeyToWinner(settings, inv, chosen, pick.WinnerDisplay, pick.WinnerLogin, pick.WinnerId, "winner_pick_number", pickedNum, lang);
            ClearPendingPickState();
            return true;
        }
        catch (Exception ex)
        {
            CPH.LogError($"{LogTag} Error in HandlePickCommand: {SanitizeLogText(ex.Message)}");
            return true;
        }
    }

    public bool PrepareNextPrize()
    {
        try
        {
            PluginSettings settings = LoadSettings();
            KeyInventorySnapshot inv = LoadKeyInventory(settings);
            if (!inv.Success)
            {
                CPH.LogWarn($"{LogTag} PrepareNextPrize failed: {SanitizeLogText(inv.ErrorMessage)}");
                return false;
            }

            UpdateInventoryGlobals(inv);
            if (inv.AvailableCount <= 0)
            {
                CPH.SetArgument("excelNextPrize", "");
                SetVar(VarNextPrize, "");
                return false;
            }

            KeyEntry previewEntry;
            if (NormalizeSelectionMode(settings.SelectionMode) == "auto_match_fifo")
            {
                previewEntry = inv.AvailableEntries[0];
            }
            else
            {
                int idx;
                lock (StateLock) { idx = Rng.Next(inv.AvailableEntries.Count); }
                previewEntry = inv.AvailableEntries[idx];
            }

            string prizeName = !string.IsNullOrWhiteSpace(previewEntry.Game)
                ? previewEntry.Game
                : ("Key #" + previewEntry.AvailableNumber.ToString(CultureInfo.InvariantCulture));

            CPH.SetArgument("excelNextPrize", prizeName);
            CPH.SetArgument("excelNextPlatform", previewEntry.Platform ?? "");
            CPH.SetArgument("excelAvailableKeys", inv.AvailableCount);
            CPH.SetArgument("giveawayPrize", prizeName);
            SetVar(VarNextPrize, prizeName);

            if (settings.DebugMode)
                CPH.LogInfo($"{LogTag} PrepareNextPrize selected '{SanitizeLogText(prizeName)}' ({inv.AvailableCount} available).");
            return true;
        }
        catch (Exception ex)
        {
            CPH.LogError($"{LogTag} Error in PrepareNextPrize: {SanitizeLogText(ex.Message)}");
            return false;
        }
    }

    public bool MaintenanceTick()
    {
        try
        {
            // Leerlauf: keine Pick-Runde und leere Queue ("[]") -> sofort fertig
            var queue = new FileInfo(GetPendingWritesFilePath());
            if (!File.Exists(GetPendingPickFilePath()) && (!queue.Exists || queue.Length <= 2))
                return true;
            return Exclusive(MaintenanceTickCore);
        }
        catch (Exception ex)
        {
            CPH.LogWarn($"{LogTag} MaintenanceTick error: {SanitizeLogText(ex.Message)}");
            return true;
        }
    }

    private bool MaintenanceTickCore()
    {
        try
        {
            PluginSettings settings = LoadSettings();
            string lang = GetLanguage();

            // 1. Check Number-Pick timeout
            PendingPickState pick = LoadPendingPickState();
            if (pick != null && pick.Active && !string.IsNullOrEmpty(pick.DeadlineUtc))
            {
                if (TryParseIsoUtc(pick.DeadlineUtc, out DateTime deadlineUtc) && GetUtcNow() >= deadlineUtc)
                {
                    if (settings.PickTimeoutAutoRandom)
                    {
                        KeyInventorySnapshot inv = LoadKeyInventory(settings);
                        if (!inv.Success)
                        {
                            // Runde behalten, naechster Tick versucht es erneut
                            CPH.LogWarn($"{LogTag} Pick-Timeout: Excel nicht lesbar: {SanitizeLogText(inv.ErrorMessage)}");
                        }
                        else if (inv.AvailableCount > 0)
                        {
                            int idx;
                            lock (StateLock) { idx = Rng.Next(inv.AvailableEntries.Count); }
                            KeyEntry randomKey = inv.AvailableEntries[idx];
                            SafeSendMessage(Msg("excelMsgPickTimeoutRandom", lang)
                                .Replace("%user%", SanitizeUserName(pick.WinnerDisplay)));
                            DeliverKeyToWinner(settings, inv, randomKey, pick.WinnerDisplay, pick.WinnerLogin, pick.WinnerId, "pick_timeout_random", randomKey.AvailableNumber, lang);
                            ClearPendingPickState();
                        }
                        else
                        {
                            ClearPendingPickState();
                        }
                    }
                    else
                    {
                        ClearPendingPickState();
                        SafeSendMessage(Msg("excelMsgPickTimeoutCancel", lang)
                            .Replace("%user%", SanitizeUserName(pick.WinnerDisplay)));
                    }
                }
            }

            // 2. Auto-flush pending Excel writes (if Excel was previously open/locked)
            List<PendingExcelWrite> pending = LoadPendingWrites();
            if (pending.Count > 0)
            {
                int flushed = FlushPendingWrites(settings, out string _);
                if (flushed > 0 && settings.DebugMode)
                    CPH.LogInfo($"{LogTag} MaintenanceTick flushed {flushed} pending Excel write(s).");
            }
        }
        catch (Exception ex)
        {
            CPH.LogWarn($"{LogTag} MaintenanceTick error: {SanitizeLogText(ex.Message)}");
        }
        return true;
    }

    public bool FlushPendingWritesAction()
    {
        try
        {
            return Exclusive(FlushPendingWritesActionCore);
        }
        catch (Exception ex)
        {
            CPH.LogError($"{LogTag} Error in FlushPendingWritesAction: {SanitizeLogText(ex.Message)}");
            return true;
        }
    }

    private bool FlushPendingWritesActionCore()
    {
        try
        {
            PluginSettings settings = LoadSettings();
            int flushed = FlushPendingWrites(settings, out string msg);
            CPH.SetArgument("excelFlushedCount", flushed);
            CPH.SetArgument("excelFlushMessage", msg);
            CPH.LogInfo($"{LogTag} FlushPendingWritesAction: {SanitizeLogText(msg)}");
        }
        catch (Exception ex)
        {
            CPH.LogError($"{LogTag} Error in FlushPendingWritesAction: {SanitizeLogText(ex.Message)}");
        }
        return true;
    }

    // -------------------------------------------------------------------------
    // GENERIC REUSABLE EXCEL ACTIONS (FOR OTHER PROJECTS & WORKBOOKS)
    // -------------------------------------------------------------------------
    public bool ExcelReadCell()
    {
        try
        {
            PluginSettings settings = LoadSettings();
            string filePath = GetArgString("excelFilePath");
            if (string.IsNullOrEmpty(filePath)) filePath = settings.ExcelFilePath;
            string sheetName = GetArgString("excelSheetName");
            if (string.IsNullOrEmpty(sheetName)) sheetName = settings.SheetName;
            string cellRef = GetArgString("excelCellRef");

            string err;
            string val = ExcelWorkbookEngine.ReadSingleCell(filePath, sheetName, cellRef, out err);
            CPH.SetArgument("excelCellValue", val ?? "");
            CPH.SetArgument("excelError", err ?? "");
            return string.IsNullOrEmpty(err);
        }
        catch (Exception ex)
        {
            CPH.SetArgument("excelError", ex.Message);
            CPH.LogError($"{LogTag} Error in ExcelReadCell: {SanitizeLogText(ex.Message)}");
            return false;
        }
    }

    public bool ExcelWriteCell()
    {
        try
        {
            PluginSettings settings = LoadSettings();
            string filePath = GetArgString("excelFilePath");
            if (string.IsNullOrEmpty(filePath)) filePath = settings.ExcelFilePath;
            string sheetName = GetArgString("excelSheetName");
            if (string.IsNullOrEmpty(sheetName)) sheetName = settings.SheetName;
            string cellRef = GetArgString("excelCellRef");
            string val = GetArgStringRaw("excelValue");

            string col;
            int rowIdx;
            if (!ExcelWorkbookEngine.TryParseCellRef(cellRef, out col, out rowIdx))
            {
                CPH.SetArgument("excelError", "Invalid excelCellRef");
                return false;
            }

            var updates = new List<ExcelCellUpdate> { new ExcelCellUpdate(rowIdx, col, val) };
            ExcelWriteResult wr = Exclusive(() => ExcelWorkbookEngine.ApplyCellUpdates(
                filePath, sheetName, updates, GetXlsxBackupsDirectory(), settings.MaxXlsxBackups, GetUtcNow()));
            CPH.SetArgument("excelWriteSuccess", wr.Success);
            CPH.SetArgument("excelFileLocked", wr.FileLocked);
            CPH.SetArgument("excelError", wr.ErrorMessage ?? "");
            return wr.Success;
        }
        catch (Exception ex)
        {
            CPH.SetArgument("excelError", ex.Message);
            CPH.LogError($"{LogTag} Error in ExcelWriteCell: {SanitizeLogText(ex.Message)}");
            return false;
        }
    }

    public bool ExcelCountAvailableRows()
    {
        try
        {
            PluginSettings settings = LoadSettings();
            KeyInventorySnapshot inv = LoadKeyInventory(settings);
            UpdateInventoryGlobals(inv);
            CPH.SetArgument("excelAvailableKeys", inv.AvailableCount);
            CPH.SetArgument("excelUsedKeys", inv.UsedCount);
            CPH.SetArgument("excelTotalKeys", inv.TotalKeys);
            CPH.SetArgument("excelError", inv.ErrorMessage ?? "");
            return inv.Success;
        }
        catch (Exception ex)
        {
            CPH.SetArgument("excelError", ex.Message);
            CPH.LogError($"{LogTag} Error in ExcelCountAvailableRows: {SanitizeLogText(ex.Message)}");
            return false;
        }
    }

    // -------------------------------------------------------------------------
    // INTERNAL GIVEAWAY KEY LOGIC
    // -------------------------------------------------------------------------
    private ExcelTableReadResult ReadCached(PluginSettings s)
    {
        var f = new FileInfo(s.ExcelFilePath);
        string stamp = f.Exists
            ? $"{f.FullName}|{f.Length}|{f.LastWriteTimeUtc.Ticks}|{s.SheetName}|{s.HeaderRow}"
            : null;
        lock (StateLock)
        {
            if (stamp != null && stamp == _tableStamp) return _table;
            var t = ExcelWorkbookEngine.ReadSheetRows(s.ExcelFilePath, s.SheetName, s.HeaderRow);
            _tableStamp = t.Success ? stamp : null;
            _table = t;
            return t;
        }
    }

    protected KeyInventorySnapshot LoadKeyInventory(PluginSettings settings)
    {
        var snap = new KeyInventorySnapshot();
        if (settings == null || string.IsNullOrWhiteSpace(settings.ExcelFilePath))
        {
            snap.ErrorMessage = "Kein Excel-Dateipfad konfiguriert.";
            return snap;
        }

        ExcelTableReadResult table = ReadCached(settings);
        if (!table.Success)
        {
            snap.ErrorMessage = table.ErrorMessage;
            return snap;
        }

        snap.ResolvedSheetName = table.ResolvedSheetName;

        // Resolve columns via header names (if AutoHeaderMapping) with fallback to configured column letters
        snap.EffectiveColKeys = ResolveColumn(table, settings.AutoHeaderMapping, new string[] { "Keys", "Key", "Code" }, settings.ColKeys);
        snap.EffectiveColGame = ResolveColumn(table, settings.AutoHeaderMapping, new string[] { "Game", "Spiel", "Title", "Titel" }, settings.ColGame);
        snap.EffectiveColPlatform = ResolveColumn(table, settings.AutoHeaderMapping, new string[] { "Plattform", "Platform", "Store" }, settings.ColPlatform);
        snap.EffectiveColUser = ResolveColumn(table, settings.AutoHeaderMapping, new string[] { "User", "Winner", "Gewinner", "Username" }, settings.ColUser);
        snap.EffectiveColUsed = ResolveColumn(table, settings.AutoHeaderMapping, new string[] { "Used", "Verwendet", "Claimed", "Status" }, settings.ColUsed);

        ClaimedLedgerData ledger = LoadClaimedLedger();
        string fileKeyPrefix = NormalizeLedgerFileKey(settings.ExcelFilePath, snap.ResolvedSheetName);

        int availNumber = 0;
        for (int i = 0; i < table.Rows.Count; i++)
        {
            ExcelSheetRow row = table.Rows[i];
            if (row.RowIndex <= settings.HeaderRow) continue;

            string keyVal = row.GetCell(snap.EffectiveColKeys).Trim();
            string gameVal = row.GetCell(snap.EffectiveColGame).Trim();
            string platVal = row.GetCell(snap.EffectiveColPlatform).Trim();
            string userVal = row.GetCell(snap.EffectiveColUser).Trim();
            string usedVal = row.GetCell(snap.EffectiveColUsed).Trim();

            // Skip completely empty rows
            if (string.IsNullOrEmpty(keyVal) && string.IsNullOrEmpty(gameVal) && string.IsNullOrEmpty(userVal) && string.IsNullOrEmpty(usedVal))
                continue;

            bool hasKey = !string.IsNullOrEmpty(keyVal);
            bool markedUsedInSheet = !string.IsNullOrEmpty(usedVal);
            string rowLedgerId = fileKeyPrefix + "#" + row.RowIndex.ToString(CultureInfo.InvariantCulture);
            string keyHash = hasKey ? ComputeShortHash(keyVal) : "";
            bool lockedInLedger = ledger.ClaimedRows.ContainsKey(rowLedgerId) ||
                                  (!string.IsNullOrEmpty(keyHash) && ledger.ClaimedKeys.ContainsKey(keyHash));

            if (lockedInLedger && string.IsNullOrEmpty(userVal))
            {
                string ledgerUser;
                if (ledger.ClaimedRows.TryGetValue(rowLedgerId, out ledgerUser))
                    userVal = ledgerUser;
            }

            bool isAvailable = hasKey && !markedUsedInSheet && !lockedInLedger;
            var entry = new KeyEntry
            {
                RowIndex = row.RowIndex,
                Key = keyVal,
                Game = gameVal,
                Platform = platVal,
                User = userVal,
                Used = markedUsedInSheet ? usedVal : (lockedInLedger ? settings.UsedMarker : ""),
                IsAvailable = isAvailable,
                IsLedgerLocked = lockedInLedger
            };

            if (hasKey)
            {
                snap.TotalKeys++;
                if (isAvailable)
                {
                    availNumber++;
                    entry.AvailableNumber = availNumber;
                    snap.AvailableCount++;
                    snap.AvailableEntries.Add(entry);
                }
                else
                {
                    snap.UsedCount++;
                }
            }
            else if (markedUsedInSheet)
            {
                // Row without key (e.g. template placeholder row marked 'x')
                snap.UsedCount++;
            }

            snap.AllEntries.Add(entry);
        }

        snap.Success = true;
        return snap;
    }

    private string ResolveColumn(ExcelTableReadResult table, bool autoHeader, string[] headerCandidates, string fallbackCol)
    {
        if (autoHeader && table != null && table.HeaderToColumn != null)
        {
            for (int i = 0; i < headerCandidates.Length; i++)
            {
                string col;
                if (table.HeaderToColumn.TryGetValue(headerCandidates[i], out col) && !string.IsNullOrEmpty(col))
                    return col.ToUpperInvariant();
            }
        }
        return NormalizeColumnLetter(fallbackCol, "B");
    }

    private KeyEntry SelectAutoKey(List<KeyEntry> available, string prize, string mode)
    {
        if (available == null || available.Count == 0) return null;

        string cleanPrize = (prize ?? "").Trim();
        if (!string.IsNullOrEmpty(cleanPrize))
        {
            // 1. Exact Game name match (case-insensitive)
            for (int i = 0; i < available.Count; i++)
            {
                if (!string.IsNullOrEmpty(available[i].Game) &&
                    string.Equals(available[i].Game.Trim(), cleanPrize, StringComparison.OrdinalIgnoreCase))
                {
                    return available[i];
                }
            }
        }

        if (mode == "auto_match_fifo")
            return available[0];

        int idx;
        lock (StateLock) { idx = Rng.Next(available.Count); }
        return available[idx];
    }

    private void StartNumberPickSession(
        PluginSettings settings,
        string lang,
        string winnerDisplay,
        string winnerLogin,
        string winnerId,
        string prize,
        int maxAvailable)
    {
        DateTime nowUtc = GetUtcNow();
        string deadlineIso = settings.PickTimeoutSec > 0
            ? nowUtc.AddSeconds(settings.PickTimeoutSec).ToString("o", CultureInfo.InvariantCulture)
            : "";

        var state = new PendingPickState
        {
            Active = true,
            WinnerDisplay = winnerDisplay,
            WinnerLogin = winnerLogin,
            WinnerId = winnerId ?? "",
            Prize = prize ?? "",
            MaxAvailable = maxAvailable,
            StartedUtc = nowUtc.ToString("o", CultureInfo.InvariantCulture),
            DeadlineUtc = deadlineIso,
            PickCommand = NormalizeCommandToken(settings.PickCommand, "!pick")
        };

        SavePendingPickState(state);

        string msgKey = settings.PickTimeoutSec > 0 ? "excelMsgPickPrompt" : "excelMsgPickPromptNoTimeout";
        string prompt = Msg(msgKey, lang)
            .Replace("%user%", SanitizeUserName(winnerDisplay))
            .Replace("%max%", maxAvailable.ToString(CultureInfo.InvariantCulture))
            .Replace("%pickCommand%", state.PickCommand)
            .Replace("%seconds%", settings.PickTimeoutSec.ToString(CultureInfo.InvariantCulture));
        SafeSendMessage(prompt);
    }

    protected ClaimHistoryEntry DeliverKeyToWinner(
        PluginSettings settings,
        KeyInventorySnapshot inv,
        KeyEntry entry,
        string winnerDisplay,
        string winnerLogin,
        string winnerId,
        string mode,
        int pickedNumber,
        string lang)
    {
        string safeUserDisplay = StripControlChars(winnerDisplay ?? winnerLogin ?? "").Trim();
        string safeUserLogin = StripControlChars(winnerLogin ?? winnerDisplay ?? "").Trim();
        string gameName = !string.IsNullOrWhiteSpace(entry.Game) ? entry.Game : "Game Key";
        string platformName = !string.IsNullOrWhiteSpace(entry.Platform) ? entry.Platform : "PC";
        int remainingAfter = Math.Max(0, inv.AvailableCount - 1);

        // 1. Immediately lock key in local ledger (prevents double-issuing even if Excel is open!)
        MarkKeyInLedger(settings.ExcelFilePath, inv.ResolvedSheetName, entry.RowIndex, entry.Key, safeUserDisplay);

        // 2. Send Twitch Whisper
        string whisperText = Msg("excelMsgWhisperKey", lang)
            .Replace("%user%", safeUserDisplay)
            .Replace("%game%", gameName)
            .Replace("%platform%", platformName)
            .Replace("%key%", entry.Key)
            .Replace("%nr%", (pickedNumber > 0 ? pickedNumber : entry.AvailableNumber).ToString(CultureInfo.InvariantCulture))
            .Replace("%remaining%", remainingAfter.ToString(CultureInfo.InvariantCulture));

        bool whisperOk = SendWhisperSafe(safeUserLogin, whisperText, settings.WhisperUseBotAccount);
        string accountLabel = settings.WhisperUseBotAccount ? "Bot" : "Broadcaster";

        // 3. Write User + Used='x' to Excel (or queue in Pending-Write-Queue if locked!)
        var updates = new List<ExcelCellUpdate>
        {
            new ExcelCellUpdate(entry.RowIndex, inv.EffectiveColUser, safeUserDisplay),
            new ExcelCellUpdate(entry.RowIndex, inv.EffectiveColUsed, settings.UsedMarker)
        };

        ExcelWriteResult writeRes = ExcelWorkbookEngine.ApplyCellUpdates(
            settings.ExcelFilePath,
            inv.ResolvedSheetName,
            updates,
            GetXlsxBackupsDirectory(),
            settings.MaxXlsxBackups,
            GetUtcNow());

        string historyId = Guid.NewGuid().ToString("N");
        var histEntry = new ClaimHistoryEntry
        {
            Id = historyId,
            TimestampUtc = GetUtcNow().ToString("o", CultureInfo.InvariantCulture),
            RowIndex = entry.RowIndex,
            Game = gameName,
            Platform = platformName,
            Key = entry.Key,
            WinnerDisplay = safeUserDisplay,
            WinnerLogin = safeUserLogin,
            WinnerId = winnerId ?? "",
            SelectionMode = mode,
            PickedNumber = pickedNumber,
            WhisperSent = whisperOk,
            WhisperAccount = accountLabel,
            ExcelSynced = writeRes.Success,
            ExcelNote = writeRes.Success ? "Gespeichert" : (writeRes.FileLocked ? "In Warteschlange (Excel gesperrt)" : SanitizeLogText(writeRes.ErrorMessage))
        };

        if (!writeRes.Success)
        {
            EnqueuePendingWrite(new PendingExcelWrite
            {
                Id = Guid.NewGuid().ToString("N"),
                CreatedUtc = histEntry.TimestampUtc,
                XlsxPath = settings.ExcelFilePath,
                SheetName = inv.ResolvedSheetName,
                RowIndex = entry.RowIndex,
                UserColumn = inv.EffectiveColUser,
                UserValue = safeUserDisplay,
                UsedColumn = inv.EffectiveColUsed,
                UsedValue = settings.UsedMarker,
                ClaimHistoryId = historyId,
                Game = gameName
            });
            CPH.LogWarn($"{LogTag} Excel write deferred to pending queue (Row {entry.RowIndex}, Locked={writeRes.FileLocked}): {SanitizeLogText(writeRes.ErrorMessage)}");
        }

        AppendClaimHistory(histEntry);

        // Update runtime globals & arguments (NEVER expose raw key to chat!)
        SetVar(VarAvailableKeysCount, remainingAfter.ToString(CultureInfo.InvariantCulture));
        SetVar(VarUsedKeysCount, (inv.UsedCount + 1).ToString(CultureInfo.InvariantCulture));
        SetVar(VarLastWinner, safeUserDisplay);
        SetVar(VarLastGame, gameName);
        CPH.SetArgument("excelClaimedGame", gameName);
        CPH.SetArgument("excelClaimedPlatform", platformName);
        CPH.SetArgument("excelClaimedRow", entry.RowIndex);
        CPH.SetArgument("excelWhisperSent", whisperOk);
        CPH.SetArgument("excelSynced", writeRes.Success);
        CPH.SetArgument("excelRemainingKeys", remainingAfter);

        string loggedKey = settings.MaskKeysInLog ? MaskKey(entry.Key) : entry.Key;
        CPH.LogInfo($"{LogTag} Key delivered to '{SanitizeLogText(safeUserDisplay)}' (Game='{SanitizeLogText(gameName)}', Row={entry.RowIndex}, Key={loggedKey}, Whisper={whisperOk} via {accountLabel}, ExcelSynced={writeRes.Success}).");

        if (settings.SendChatConfirmation)
        {
            if (whisperOk)
            {
                SafeSendMessage(Msg("excelMsgChatDelivered", lang)
                    .Replace("%user%", SanitizeUserName(safeUserDisplay))
                    .Replace("%game%", gameName)
                    .Replace("%platform%", platformName)
                    .Replace("%remaining%", remainingAfter.ToString(CultureInfo.InvariantCulture)));
            }
            else
            {
                SafeSendMessage(Msg("excelMsgChatWhisperFailed", lang)
                    .Replace("%user%", SanitizeUserName(safeUserDisplay))
                    .Replace("%game%", gameName)
                    .Replace("%platform%", platformName));
            }
        }

        return histEntry;
    }

    public class KeyReleaseResult
    {
        public bool Success { get; set; }
        public bool ExcelSynced { get; set; }
        public bool Queued { get; set; }
        public string Message { get; set; } = "";
    }

    protected KeyReleaseResult ReleaseClaimedKey(
        PluginSettings settings,
        KeyInventorySnapshot inv,
        int rowIndex,
        string key,
        string game,
        string previousWinner)
    {
        var res = new KeyReleaseResult();
        if (settings == null || inv == null || !inv.Success || rowIndex <= 0)
        {
            res.Message = "Ungültige Key- oder Excel-Konfiguration.";
            return res;
        }

        // 1. Remove from local claimed ledger so the key is immediately selectable again
        UnmarkKeyInLedger(settings.ExcelFilePath, inv.ResolvedSheetName, rowIndex, key);

        // 2. Remove any pending writes for this exact row so an old queued claim cannot overwrite the release
        RemovePendingWritesForRow(settings.ExcelFilePath, inv.ResolvedSheetName, rowIndex);

        // 3. Clear User & Used columns in Excel (or queue empty write if Excel is locked)
        var updates = new List<ExcelCellUpdate>
        {
            new ExcelCellUpdate(rowIndex, inv.EffectiveColUser, ""),
            new ExcelCellUpdate(rowIndex, inv.EffectiveColUsed, "")
        };

        ExcelWriteResult writeRes = ExcelWorkbookEngine.ApplyCellUpdates(
            settings.ExcelFilePath,
            inv.ResolvedSheetName,
            updates,
            GetXlsxBackupsDirectory(),
            settings.MaxXlsxBackups,
            GetUtcNow());

        if (!writeRes.Success)
        {
            EnqueuePendingWrite(new PendingExcelWrite
            {
                Id = Guid.NewGuid().ToString("N"),
                CreatedUtc = GetUtcNow().ToString("o", CultureInfo.InvariantCulture),
                XlsxPath = settings.ExcelFilePath,
                SheetName = inv.ResolvedSheetName,
                RowIndex = rowIndex,
                UserColumn = inv.EffectiveColUser,
                UserValue = "",
                UsedColumn = inv.EffectiveColUsed,
                UsedValue = "",
                ClaimHistoryId = "",
                Game = game ?? ""
            });
            res.Queued = true;
            CPH.LogWarn($"{LogTag} Excel key release deferred to pending queue (Row {rowIndex}, Locked={writeRes.FileLocked}): {SanitizeLogText(writeRes.ErrorMessage)}");
        }

        // 4. Mark matching Claim-Log entries as released
        MarkClaimHistoryReleased(rowIndex, key, writeRes.Success);

        // 5. Refresh runtime counters
        KeyInventorySnapshot refreshed = LoadKeyInventory(settings);
        if (refreshed.Success)
        {
            SetVar(VarAvailableKeysCount, refreshed.AvailableCount.ToString(CultureInfo.InvariantCulture));
            SetVar(VarUsedKeysCount, refreshed.UsedCount.ToString(CultureInfo.InvariantCulture));
        }

        string loggedKey = settings.MaskKeysInLog ? MaskKey(key) : (key ?? "");
        CPH.LogInfo($"{LogTag} Key released (Row={rowIndex}, Game='{SanitizeLogText(game)}', PrevUser='{SanitizeLogText(previousWinner)}', Key={loggedKey}, ExcelSynced={writeRes.Success}).");

        res.Success = true;
        res.ExcelSynced = writeRes.Success;
        res.Message = writeRes.Success
            ? $"Key '{game}' (Zeile {rowIndex}) wurde wieder freigegeben."
            : $"Key '{game}' (Zeile {rowIndex}) im Ledger freigegeben; Excel-Freigabe in Warteschlange ({SanitizeLogText(writeRes.ErrorMessage)}).";
        return res;
    }

    protected KeyReleaseResult PrepareKeyForReraffle(
        PluginSettings settings,
        KeyInventorySnapshot inv,
        int rowIndex,
        string key,
        string game,
        string previousWinner,
        bool currentlyUsed,
        bool startGiveaway = true)
    {
        KeyReleaseResult res = new KeyReleaseResult { Success = true, ExcelSynced = true };
        if (currentlyUsed)
        {
            res = ReleaseClaimedKey(settings, inv, rowIndex, key, game, previousWinner);
            if (!res.Success) return res;
        }

        string prizeName = !string.IsNullOrWhiteSpace(game) ? game.Trim() : "Game Key";
        SetVar(VarNextPrize, prizeName);
        CPH.SetArgument("excelNextPrize", prizeName);
        CPH.SetArgument("giveawayPrize", prizeName);
        CPH.SetArgument("excelReraffleRow", rowIndex);

        if (startGiveaway)
        {
            SavePinnedReraffleState(new PinnedReraffleState
            {
                Active = true,
                RowIndex = rowIndex,
                Key = key ?? "",
                Game = prizeName,
                PinnedUtc = GetUtcNow().ToString("o", CultureInfo.InvariantCulture)
            });
        }
        else
        {
            ClearPinnedReraffleState();
        }

        bool giveawayStarted = false;
        string giveawayStartErr = null;
        if (startGiveaway && settings != null && settings.SbotGiveawayIntegration)
        {
            string startAction = !string.IsNullOrWhiteSpace(settings.GiveawayStartActionName)
                ? settings.GiveawayStartActionName.Trim()
                : DefaultGiveawayStartActionName;
            string tplKey = (settings.GiveawayReraffleTemplate ?? "").Trim();
            try
            {
                CPH.SetArgument("giveawayPrize", prizeName);
                CPH.SetArgument("giveawayTemplate", tplKey);
                CPH.RunAction(startAction, false);
                giveawayStarted = true;
            }
            catch (Exception ex)
            {
                giveawayStartErr = ex.Message;
                CPH.LogWarn($"{LogTag} Could not auto-start giveaway action '{SanitizeLogText(startAction)}': {SanitizeLogText(ex.Message)}");
            }
        }

        CPH.LogInfo($"{LogTag} Key prepared for re-raffle (Row={rowIndex}, Prize='{SanitizeLogText(prizeName)}', Released={currentlyUsed}, GiveawayStarted={giveawayStarted}).");

        string prefix = currentlyUsed
            ? (res.ExcelSynced
                ? $"Key '{prizeName}' (Zeile {rowIndex}) wurde freigegeben"
                : $"Key '{prizeName}' (Zeile {rowIndex}) freigegeben (Excel in Warteschlange)")
            : $"Key '{prizeName}' (Zeile {rowIndex})";

        if (giveawayStarted)
            res.Message = $"{prefix}, gepinnt und Giveaway mit '{prizeName}' wurde gestartet.";
        else if (!string.IsNullOrEmpty(giveawayStartErr))
            res.Message = $"{prefix} und gepinnt (Giveaway-Start fehlgeschlagen: {SanitizeLogText(giveawayStartErr)}).";
        else
            res.Message = $"{prefix} und als nächster Giveaway-Preis gesetzt.";
        return res;
    }

    protected virtual bool SendWhisperSafe(string userLogin, string message, bool useBotAccount)
    {
        if (string.IsNullOrWhiteSpace(userLogin) || string.IsNullOrWhiteSpace(message))
            return false;
        try
        {
            string cleanMsg = StripControlChars(message).Trim();
            if (cleanMsg.Length > MaxChatMessageLength)
                cleanMsg = cleanMsg.Substring(0, MaxChatMessageLength);
            return CPH.SendWhisper(userLogin.Trim(), cleanMsg, useBotAccount);
        }
        catch (Exception ex)
        {
            CPH.LogWarn($"{LogTag} SendWhisper failed for '{SanitizeLogText(userLogin)}': {SanitizeLogText(ex.Message)}");
            return false;
        }
    }

    protected int FlushPendingWrites(PluginSettings settings, out string summary)
    {
        List<PendingExcelWrite> pending = LoadPendingWrites();
        if (pending.Count == 0)
        {
            summary = "Keine ausstehenden Schreibvorgänge.";
            SetVar(VarPendingWritesCount, "0");
            return 0;
        }

        var grouped = new Dictionary<string, List<PendingExcelWrite>>(StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i < pending.Count; i++)
        {
            PendingExcelWrite p = pending[i];
            string groupKey = (p.XlsxPath ?? "") + "|" + (p.SheetName ?? "");
            List<PendingExcelWrite> bucket;
            if (!grouped.TryGetValue(groupKey, out bucket))
            {
                bucket = new List<PendingExcelWrite>();
                grouped[groupKey] = bucket;
            }
            bucket.Add(p);
        }

        var remaining = new List<PendingExcelWrite>();
        var syncedHistoryIds = new Dictionary<string, bool>(StringComparer.Ordinal);
        int flushedCount = 0;
        string lastErr = "";

        foreach (var kv in grouped)
        {
            List<PendingExcelWrite> batch = kv.Value;
            if (batch.Count == 0) continue;
            string xlsxPath = batch[0].XlsxPath;
            string sheetName = batch[0].SheetName;

            var cellUpdates = new List<ExcelCellUpdate>();
            for (int i = 0; i < batch.Count; i++)
            {
                cellUpdates.Add(new ExcelCellUpdate(batch[i].RowIndex, batch[i].UserColumn, batch[i].UserValue));
                cellUpdates.Add(new ExcelCellUpdate(batch[i].RowIndex, batch[i].UsedColumn, batch[i].UsedValue));
            }

            ExcelWriteResult wr = ExcelWorkbookEngine.ApplyCellUpdates(
                xlsxPath,
                sheetName,
                cellUpdates,
                GetXlsxBackupsDirectory(),
                settings != null ? settings.MaxXlsxBackups : 10,
                GetUtcNow());

            if (wr.Success)
            {
                flushedCount += batch.Count;
                for (int i = 0; i < batch.Count; i++)
                {
                    if (!string.IsNullOrEmpty(batch[i].ClaimHistoryId))
                        syncedHistoryIds[batch[i].ClaimHistoryId] = true;
                }
            }
            else
            {
                lastErr = wr.ErrorMessage;
                remaining.AddRange(batch);
            }
        }

        if (flushedCount > 0)
        {
            SavePendingWrites(remaining);
            SetVar(VarPendingWritesCount, remaining.Count.ToString(CultureInfo.InvariantCulture));
        }

        if (syncedHistoryIds.Count > 0)
            MarkClaimHistorySynced(syncedHistoryIds);

        summary = remaining.Count == 0
            ? (flushedCount + " ausstehende(r) Schreibvorgang/Schreibvorgänge erfolgreich in Excel gespeichert.")
            : (flushedCount + " geschrieben, " + remaining.Count + " noch ausstehend (" + lastErr + ").");
        return flushedCount;
    }

    // -------------------------------------------------------------------------
    // LOCAL STATE PERSISTENCE (LEDGER, PENDING WRITES, CLAIM HISTORY, PICK)
    // -------------------------------------------------------------------------
    private string GetXlsxBackupsDirectory() { return Path.Combine(GetDataDirectory(), PluginXlsxBackupsFolderName); }
    private string GetClaimHistoryFilePath() { return Path.Combine(GetDataDirectory(), ClaimHistoryFileName); }
    private string GetClaimedLedgerFilePath() { return Path.Combine(GetDataDirectory(), ClaimedLedgerFileName); }
    private string GetPendingWritesFilePath() { return Path.Combine(GetDataDirectory(), PendingWritesFileName); }
    private string GetPendingPickFilePath() { return Path.Combine(GetDataDirectory(), PendingPickFileName); }

    private void WriteJsonAtomic(string path, object data)
    {
        string dir = Path.GetDirectoryName(path);
        if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
        string json = JsonConvert.SerializeObject(data, Newtonsoft.Json.Formatting.Indented);
        string tmp = path + ".tmp";
        File.WriteAllText(tmp, json, new UTF8Encoding(false));
        if (File.Exists(path))
            File.Replace(tmp, path, null);
        else
            File.Move(tmp, path);
    }

    private void QuarantineCorruptFile(string path, Exception cause)
    {
        // Kopie sichern, bevor der naechste Schreibvorgang die defekte Datei ersetzt.
        // Schlaegt die Kopie fehl, bricht der Aufrufer ab (kein stiller Datenverlust).
        string copy = path + ".corrupt_" + DateTime.UtcNow.ToString("yyyyMMdd_HHmmss_fff", CultureInfo.InvariantCulture);
        File.Copy(path, copy, false);
        CPH.LogError($"{LogTag} Datei nicht lesbar, gesichert als '{Path.GetFileName(copy)}': {SanitizeLogText(cause.Message)}");
    }

    private ClaimedLedgerData LoadClaimedLedger()
    {
        lock (StateLock)
        {
            string path = GetClaimedLedgerFilePath();
            if (!File.Exists(path))
                return new ClaimedLedgerData();

            var data = JsonConvert.DeserializeObject<ClaimedLedgerData>(File.ReadAllText(path, Encoding.UTF8));
            if (data == null)
                throw new InvalidDataException("Claimed ledger JSON is empty or invalid.");

            if (data.ClaimedKeys == null) data.ClaimedKeys = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (data.ClaimedRows == null) data.ClaimedRows = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            return data;
        }
    }

    private void MarkKeyInLedger(string xlsxPath, string sheetName, int rowIndex, string key, string winnerDisplay)
    {
        lock (StateLock)
        {
            ClaimedLedgerData ledger = LoadClaimedLedger();
            string prefix = NormalizeLedgerFileKey(xlsxPath, sheetName);
            string rowId = prefix + "#" + rowIndex.ToString(CultureInfo.InvariantCulture);
            ledger.ClaimedRows[rowId] = winnerDisplay ?? "";
            if (!string.IsNullOrWhiteSpace(key))
                ledger.ClaimedKeys[ComputeShortHash(key)] = winnerDisplay ?? "";
            WriteJsonAtomic(GetClaimedLedgerFilePath(), ledger);
        }
    }

    private void UnmarkKeyInLedger(string xlsxPath, string sheetName, int rowIndex, string key)
    {
        lock (StateLock)
        {
            try
            {
                ClaimedLedgerData ledger = LoadClaimedLedger();
                string prefix = NormalizeLedgerFileKey(xlsxPath, sheetName);
                string rowId = prefix + "#" + rowIndex.ToString(CultureInfo.InvariantCulture);
                bool changed = ledger.ClaimedRows.Remove(rowId);
                if (!string.IsNullOrWhiteSpace(key))
                {
                    if (ledger.ClaimedKeys.Remove(ComputeShortHash(key)))
                        changed = true;
                }
                if (changed)
                    WriteJsonAtomic(GetClaimedLedgerFilePath(), ledger);
            }
            catch (Exception ex)
            {
                CPH.LogWarn($"{LogTag} Failed to remove key from claimed ledger: {SanitizeLogText(ex.Message)}");
            }
        }
    }

    private List<PendingExcelWrite> LoadPendingWrites()
    {
        lock (StateLock)
        {
            try
            {
                string path = GetPendingWritesFilePath();
                if (File.Exists(path))
                {
                    var list = JsonConvert.DeserializeObject<List<PendingExcelWrite>>(File.ReadAllText(path, Encoding.UTF8));
                    if (list != null) return list;
                }
            }
            catch (Exception ex) { QuarantineCorruptFile(GetPendingWritesFilePath(), ex); }
            return new List<PendingExcelWrite>();
        }
    }

    private void SavePendingWrites(List<PendingExcelWrite> items)
    {
        lock (StateLock)
        {
            try { WriteJsonAtomic(GetPendingWritesFilePath(), items ?? new List<PendingExcelWrite>()); }
            catch (Exception ex) { CPH.LogWarn($"{LogTag} Failed to save pending writes: {SanitizeLogText(ex.Message)}"); }
        }
    }

    private void EnqueuePendingWrite(PendingExcelWrite item)
    {
        lock (StateLock)
        {
            List<PendingExcelWrite> list = LoadPendingWrites();
            list.Add(item);
            SavePendingWrites(list);
            SetVar(VarPendingWritesCount, list.Count.ToString(CultureInfo.InvariantCulture));
        }
    }

    private void RemovePendingWritesForRow(string xlsxPath, string sheetName, int rowIndex)
    {
        lock (StateLock)
        {
            List<PendingExcelWrite> list = LoadPendingWrites();
            int removed = 0;
            for (int i = list.Count - 1; i >= 0; i--)
            {
                PendingExcelWrite p = list[i];
                if (p != null &&
                    p.RowIndex == rowIndex &&
                    string.Equals(p.XlsxPath ?? "", xlsxPath ?? "", StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(p.SheetName ?? "", sheetName ?? "", StringComparison.OrdinalIgnoreCase))
                {
                    list.RemoveAt(i);
                    removed++;
                }
            }
            if (removed > 0)
            {
                SavePendingWrites(list);
                SetVar(VarPendingWritesCount, list.Count.ToString(CultureInfo.InvariantCulture));
            }
        }
    }

    private List<ClaimHistoryEntry> LoadClaimHistory()
    {
        lock (StateLock)
        {
            try
            {
                string path = GetClaimHistoryFilePath();
                if (File.Exists(path))
                {
                    var list = JsonConvert.DeserializeObject<List<ClaimHistoryEntry>>(File.ReadAllText(path, Encoding.UTF8));
                    if (list != null)
                    {
                        for (int i = 0; i < list.Count; i++)
                        {
                            if (list[i] != null && !string.IsNullOrEmpty(list[i].Key) &&
                                list[i].Key.StartsWith(DpapiSecretPrefix, StringComparison.Ordinal) &&
                                TryUnprotectSecretDpapi(list[i].Key, out string plainKey))
                            {
                                list[i].Key = plainKey;
                            }
                        }
                        return list;
                    }
                }
            }
            catch (Exception ex) { QuarantineCorruptFile(GetClaimHistoryFilePath(), ex); }
            return new List<ClaimHistoryEntry>();
        }
    }

    private void SaveClaimHistoryProtected(List<ClaimHistoryEntry> list)
    {
        var toSave = new List<ClaimHistoryEntry>(list != null ? list.Count : 0);
        if (list != null)
        {
            for (int i = 0; i < list.Count; i++)
            {
                ClaimHistoryEntry src = list[i];
                if (src == null) continue;
                string storedKey = src.Key ?? "";
                if (!string.IsNullOrEmpty(storedKey) &&
                    !storedKey.StartsWith(DpapiSecretPrefix, StringComparison.Ordinal) &&
                    TryProtectSecretDpapi(storedKey, out string encKey) &&
                    !string.IsNullOrEmpty(encKey))
                {
                    storedKey = encKey;
                }
                toSave.Add(new ClaimHistoryEntry
                {
                    Id = src.Id,
                    TimestampUtc = src.TimestampUtc,
                    WinnerDisplay = src.WinnerDisplay,
                    WinnerLogin = src.WinnerLogin,
                    WinnerId = src.WinnerId,
                    Game = src.Game,
                    Platform = src.Platform,
                    Key = storedKey,
                    RowIndex = src.RowIndex,
                    SelectionMode = src.SelectionMode,
                    PickedNumber = src.PickedNumber,
                    WhisperSent = src.WhisperSent,
                    WhisperAccount = src.WhisperAccount,
                    ExcelSynced = src.ExcelSynced,
                    ExcelNote = src.ExcelNote
                });
            }
        }
        WriteJsonAtomic(GetClaimHistoryFilePath(), toSave);
    }

    private void AppendClaimHistory(ClaimHistoryEntry entry)
    {
        lock (StateLock)
        {
            try
            {
                List<ClaimHistoryEntry> list = LoadClaimHistory();
                list.Insert(0, entry);
                if (list.Count > MaxClaimHistoryEntries)
                    list.RemoveRange(MaxClaimHistoryEntries, list.Count - MaxClaimHistoryEntries);
                SaveClaimHistoryProtected(list);
            }
            catch (Exception ex)
            {
                CPH.LogWarn($"{LogTag} Failed to write claim history: {SanitizeLogText(ex.Message)}");
            }
        }
    }

    private void MarkClaimHistorySynced(Dictionary<string, bool> syncedIds)
    {
        lock (StateLock)
        {
            try
            {
                List<ClaimHistoryEntry> list = LoadClaimHistory();
                bool changed = false;
                for (int i = 0; i < list.Count; i++)
                {
                    if (!string.IsNullOrEmpty(list[i].Id) && syncedIds.ContainsKey(list[i].Id))
                    {
                        list[i].ExcelSynced = true;
                        list[i].ExcelNote = "Nachgetragen (Flush)";
                        changed = true;
                    }
                }
                if (changed) SaveClaimHistoryProtected(list);
            }
            catch { }
        }
    }

    private void MarkClaimHistoryReleased(int rowIndex, string key, bool excelSynced)
    {
        lock (StateLock)
        {
            try
            {
                List<ClaimHistoryEntry> list = LoadClaimHistory();
                bool changed = false;
                for (int i = 0; i < list.Count; i++)
                {
                    bool rowMatch = rowIndex > 0 && list[i].RowIndex == rowIndex;
                    bool keyMatch = !string.IsNullOrWhiteSpace(key) && string.Equals(list[i].Key ?? "", key, StringComparison.Ordinal);
                    if (rowMatch || keyMatch)
                    {
                        list[i].ExcelSynced = excelSynced;
                        list[i].ExcelNote = excelSynced ? "Wieder freigegeben" : "Freigabe in Warteschlange";
                        changed = true;
                    }
                }
                if (changed) SaveClaimHistoryProtected(list);
            }
            catch { }
        }
    }

    private PendingPickState LoadPendingPickState()
    {
        lock (StateLock)
        {
            try
            {
                string path = GetPendingPickFilePath();
                if (File.Exists(path))
                    return JsonConvert.DeserializeObject<PendingPickState>(File.ReadAllText(path, Encoding.UTF8));
            }
            catch { }
            return null;
        }
    }

    private void SavePendingPickState(PendingPickState state)
    {
        lock (StateLock)
        {
            try
            {
                WriteJsonAtomic(GetPendingPickFilePath(), state);
                SetVar(VarPickActive, state != null && state.Active ? "true" : "false");
                SetVar(VarPickWinner, state != null ? (state.WinnerDisplay ?? "") : "");
                SetVar(VarPickMax, state != null ? state.MaxAvailable.ToString(CultureInfo.InvariantCulture) : "0");
            }
            catch { }
        }
    }

    private void ClearPendingPickState()
    {
        lock (StateLock)
        {
            try
            {
                string path = GetPendingPickFilePath();
                if (File.Exists(path)) File.Delete(path);
                SetVar(VarPickActive, "false");
                SetVar(VarPickWinner, "");
                SetVar(VarPickMax, "0");
            }
            catch { }
        }
    }

    public class PinnedReraffleState
    {
        public bool Active { get; set; }
        public int RowIndex { get; set; }
        public string Key { get; set; }
        public string Game { get; set; }
        public string PinnedUtc { get; set; }
    }

    private string GetPinnedReraffleFilePath()
    {
        return Path.Combine(GetDataDirectory(), "pinned_reraffle.json");
    }

    private PinnedReraffleState LoadPinnedReraffleState()
    {
        lock (StateLock)
        {
            try
            {
                string path = GetPinnedReraffleFilePath();
                if (File.Exists(path))
                    return JsonConvert.DeserializeObject<PinnedReraffleState>(File.ReadAllText(path, Encoding.UTF8));
            }
            catch { }
            return null;
        }
    }

    private void SavePinnedReraffleState(PinnedReraffleState state)
    {
        lock (StateLock)
        {
            try
            {
                WriteJsonAtomic(GetPinnedReraffleFilePath(), state);
            }
            catch { }
        }
    }

    private void ClearPinnedReraffleState()
    {
        lock (StateLock)
        {
            try
            {
                string path = GetPinnedReraffleFilePath();
                if (File.Exists(path)) File.Delete(path);
            }
            catch { }
        }
    }

    private static KeyEntry FindPinnedReraffleEntry(List<KeyEntry> available, PinnedReraffleState pinned)
    {
        if (available == null || available.Count == 0 || pinned == null) return null;

        // 1. Exact RowIndex + Key match
        if (pinned.RowIndex > 0 && !string.IsNullOrEmpty(pinned.Key))
        {
            for (int i = 0; i < available.Count; i++)
            {
                if (available[i].RowIndex == pinned.RowIndex &&
                    string.Equals(available[i].Key, pinned.Key, StringComparison.Ordinal))
                    return available[i];
            }
        }

        // 2. Fallback: Exact Key match (in case Excel rows were shifted)
        if (!string.IsNullOrEmpty(pinned.Key))
        {
            for (int i = 0; i < available.Count; i++)
            {
                if (string.Equals(available[i].Key, pinned.Key, StringComparison.Ordinal))
                    return available[i];
            }
        }

        return null;
    }

    private void UpdateInventoryGlobals(KeyInventorySnapshot inv)
    {
        if (inv == null || !inv.Success) return;
        SetVar(VarAvailableKeysCount, inv.AvailableCount.ToString(CultureInfo.InvariantCulture));
        SetVar(VarUsedKeysCount, inv.UsedCount.ToString(CultureInfo.InvariantCulture));
        SetVar(VarPendingWritesCount, LoadPendingWrites().Count.ToString(CultureInfo.InvariantCulture));
    }

    private static string NormalizeLedgerFileKey(string xlsxPath, string sheetName)
    {
        string file = Path.GetFileName(xlsxPath ?? "").ToLowerInvariant();
        string sheet = (sheetName ?? "tabelle1").Trim().ToLowerInvariant();
        return file + "::" + sheet;
    }

    private static string ComputeShortHash(string input)
    {
        using (var sha = SHA256.Create())
        {
            byte[] bytes = sha.ComputeHash(Encoding.UTF8.GetBytes((input ?? "").Trim()));
            StringBuilder sb = new StringBuilder(16);
            for (int i = 0; i < 8; i++)
                sb.Append(bytes[i].ToString("x2", CultureInfo.InvariantCulture));
            return sb.ToString();
        }
    }

    private static string MaskKey(string key)
    {
        if (string.IsNullOrEmpty(key)) return "";
        string trimmed = key.Trim();
        if (trimmed.Length <= 6) return "******";
        return trimmed.Substring(0, 3) + new string('*', Math.Min(8, trimmed.Length - 6)) + trimmed.Substring(trimmed.Length - 3);
    }

    private static bool TryParseFirstPositiveInt(string raw, out int value)
    {
        value = 0;
        if (string.IsNullOrWhiteSpace(raw)) return false;
        string[] tokens = raw.Trim().Split(new char[] { ' ', '\t', '#' }, StringSplitOptions.RemoveEmptyEntries);
        for (int i = 0; i < tokens.Length; i++)
        {
            if (int.TryParse(tokens[i], NumberStyles.Integer, CultureInfo.InvariantCulture, out int n) && n > 0)
            {
                value = n;
                return true;
            }
        }
        return false;
    }

    private static bool IsSameUser(string aId, string aLogin, string aDisplay, string bId, string bLogin, string bDisplay)
    {
        if (!string.IsNullOrEmpty(aId) && !string.IsNullOrEmpty(bId))
            return string.Equals(aId, bId, StringComparison.OrdinalIgnoreCase);
        if (!string.IsNullOrEmpty(aLogin) && !string.IsNullOrEmpty(bLogin))
            return string.Equals(aLogin, bLogin, StringComparison.OrdinalIgnoreCase);
        if (!string.IsNullOrEmpty(aDisplay) && !string.IsNullOrEmpty(bDisplay))
            return string.Equals(aDisplay, bDisplay, StringComparison.OrdinalIgnoreCase);
        return false;
    }

    private static string NormalizeSelectionMode(string raw)
    {
        string s = (raw ?? "").Trim().ToLowerInvariant();
        if (s == "auto_match_fifo" || s == "fifo") return "auto_match_fifo";
        if (s == "winner_pick_number" || s == "pick" || s == "number") return "winner_pick_number";
        return "auto_match_random";
    }

    private static string NormalizeColumnLetter(string raw, string fallback)
    {
        string s = (raw ?? "").Trim().ToUpperInvariant();
        if (s.Length >= 1 && s.Length <= 3 && ExcelWorkbookEngine.ColumnLetterToIndex(s) > 0)
            return s;
        return fallback;
    }

    private static string NormalizeCommandToken(string raw, string fallback)
    {
        string s = (raw ?? "").Trim();
        if (string.IsNullOrEmpty(s)) return fallback;
        int sp = s.IndexOf(' ');
        if (sp > 0) s = s.Substring(0, sp);
        return s;
    }

    private bool IsCompanionPluginInstalled(string repoName)
    {
        try
        {
            string path = Path.Combine(Path.Combine(GetBaseDirectory(), PluginsRootFolderName), repoName);
            return Directory.Exists(path);
        }
        catch { return false; }
    }

    // =========================================================================
    // 04 - SETTINGS PERSISTENCE (ATOMIC JSON + 10-BACKUP ROTATION + LEGACY)
    // =========================================================================
    private static PluginSettings CachedSettings;
    private static DateTime CachedSettingsWriteUtc = DateTime.MinValue;
    private static string CachedSettingsPath = "";

    public class PluginSettings
    {
        // Standard sbot_* fields
        public string Language { get; set; } = "";
        public Dictionary<string, string> CustomMessages { get; set; } = new Dictionary<string, string>(StringComparer.Ordinal);
        public string UpdateChannel { get; set; } = DefaultUpdateChannel;
        public bool CheckForUpdates { get; set; } = true;
        public bool UpdateNotifyChat { get; set; } = true;
        public bool DebugMode { get; set; } = false;

        // Excel Workbook settings
        public string ExcelFilePath { get; set; } = "";
        public string SheetName { get; set; } = "Tabelle1";
        public int HeaderRow { get; set; } = 1;
        public bool AutoHeaderMapping { get; set; } = true;
        public string ColKeys { get; set; } = "B";
        public string ColGame { get; set; } = "C";
        public string ColPlatform { get; set; } = "D";
        public string ColUser { get; set; } = "E";
        public string ColUsed { get; set; } = "F";
        public string UsedMarker { get; set; } = "x";
        public int MaxXlsxBackups { get; set; } = 10;

        // Giveaway & Number-Pick settings
        public string SelectionMode { get; set; } = "auto_match_random";
        public string PickCommand { get; set; } = "!pick";
        public int PickTimeoutSec { get; set; } = 60;
        public bool PickTimeoutAutoRandom { get; set; } = true;
        public bool AllowModPickOverride { get; set; } = true;
        public bool SbotGiveawayIntegration { get; set; } = true;
        public string GiveawayStartActionName { get; set; } = DefaultGiveawayStartActionName;
        public string GiveawayReraffleTemplate { get; set; } = "";

        // Whisper & Chat settings (Broadcaster default: false)
        public bool WhisperUseBotAccount { get; set; } = false;
        public bool SendChatConfirmation { get; set; } = true;
        public bool MaskKeysInLog { get; set; } = true;

        public static PluginSettings CreateDefaults()
        {
            return new PluginSettings();
        }

        public PluginSettings Clone()
        {
            var copy = new PluginSettings
            {
                Language = Language,
                UpdateChannel = UpdateChannel,
                CheckForUpdates = CheckForUpdates,
                UpdateNotifyChat = UpdateNotifyChat,
                DebugMode = DebugMode,
                ExcelFilePath = ExcelFilePath,
                SheetName = SheetName,
                HeaderRow = HeaderRow,
                AutoHeaderMapping = AutoHeaderMapping,
                ColKeys = ColKeys,
                ColGame = ColGame,
                ColPlatform = ColPlatform,
                ColUser = ColUser,
                ColUsed = ColUsed,
                UsedMarker = UsedMarker,
                MaxXlsxBackups = MaxXlsxBackups,
                SelectionMode = SelectionMode,
                PickCommand = PickCommand,
                PickTimeoutSec = PickTimeoutSec,
                PickTimeoutAutoRandom = PickTimeoutAutoRandom,
                AllowModPickOverride = AllowModPickOverride,
                SbotGiveawayIntegration = SbotGiveawayIntegration,
                GiveawayStartActionName = GiveawayStartActionName,
                GiveawayReraffleTemplate = GiveawayReraffleTemplate,
                WhisperUseBotAccount = WhisperUseBotAccount,
                SendChatConfirmation = SendChatConfirmation,
                MaskKeysInLog = MaskKeysInLog,
                CustomMessages = new Dictionary<string, string>(StringComparer.Ordinal)
            };
            if (CustomMessages != null)
            {
                foreach (var kv in CustomMessages)
                {
                    if (!string.IsNullOrEmpty(kv.Key))
                        copy.CustomMessages[kv.Key] = kv.Value ?? "";
                }
            }
            return copy;
        }
    }

    protected virtual string GetSettingsBackupsDirectory()
    {
        return Path.Combine(GetDataDirectory(), PluginBackupsFolderName);
    }

    protected virtual string GetSettingsFilePath()
    {
        return Path.Combine(GetDataDirectory(), PluginSettingsFileName);
    }

    protected virtual bool HasSettingsFile()
    {
        try { return File.Exists(GetSettingsFilePath()); }
        catch { return false; }
    }

    private PluginSettings NormalizeSettings(PluginSettings raw)
    {
        PluginSettings s = raw != null ? raw.Clone() : new PluginSettings();
        s.Language = NormalizeLanguage(s.Language);
        s.UpdateChannel = NormalizeUpdateChannel(s.UpdateChannel);
        if (s.CustomMessages == null)
            s.CustomMessages = new Dictionary<string, string>(StringComparer.Ordinal);

        s.ExcelFilePath = StripControlChars(s.ExcelFilePath ?? "").Trim();
        s.SheetName = StripControlChars(s.SheetName ?? "").Trim();
        if (string.IsNullOrEmpty(s.SheetName)) s.SheetName = "Tabelle1";
        if (s.HeaderRow < 1) s.HeaderRow = 1;
        if (s.HeaderRow > 100) s.HeaderRow = 100;

        s.ColKeys = NormalizeColumnLetter(s.ColKeys, "B");
        s.ColGame = NormalizeColumnLetter(s.ColGame, "C");
        s.ColPlatform = NormalizeColumnLetter(s.ColPlatform, "D");
        s.ColUser = NormalizeColumnLetter(s.ColUser, "E");
        s.ColUsed = NormalizeColumnLetter(s.ColUsed, "F");

        s.UsedMarker = StripControlChars(s.UsedMarker ?? "").Trim();
        if (string.IsNullOrEmpty(s.UsedMarker)) s.UsedMarker = "x";

        if (s.MaxXlsxBackups < 0) s.MaxXlsxBackups = 0;
        if (s.MaxXlsxBackups > 100) s.MaxXlsxBackups = 100;

        s.SelectionMode = NormalizeSelectionMode(s.SelectionMode);
        s.PickCommand = NormalizeCommandToken(s.PickCommand, "!pick");
        if (s.PickTimeoutSec < 0) s.PickTimeoutSec = 0;
        if (s.PickTimeoutSec > 3600) s.PickTimeoutSec = 3600;
        return s;
    }

    protected PluginSettings LoadSettings(bool forceReload = false)
    {
        string path = GetSettingsFilePath();
        lock (StateLock)
        {
            try
            {
                if (File.Exists(path))
                {
                    DateTime writeUtc = File.GetLastWriteTimeUtc(path);
                    if (!forceReload &&
                        CachedSettings != null &&
                        string.Equals(CachedSettingsPath, path, StringComparison.OrdinalIgnoreCase) &&
                        writeUtc == CachedSettingsWriteUtc)
                    {
                        return CachedSettings;
                    }

                    string json = File.ReadAllText(path, Encoding.UTF8);
                    PluginSettings loaded = JsonConvert.DeserializeObject<PluginSettings>(json);
                    CachedSettings = NormalizeSettings(loaded);
                    CachedSettingsWriteUtc = writeUtc;
                    CachedSettingsPath = path;
                    return CachedSettings;
                }
            }
            catch (Exception ex)
            {
                CPH.LogWarn($"{LogTag} Failed to read settings.json: {SanitizeLogText(ex.Message)}");
            }

            if (CachedSettings != null &&
                !forceReload &&
                string.Equals(CachedSettingsPath, path, StringComparison.OrdinalIgnoreCase))
            {
                return CachedSettings;
            }

            PluginSettings defaults = new PluginSettings();
            if (HasLegacySettings())
            {
                ApplyLegacySettingsTo(defaults);
                try
                {
                    SaveSettingsInternal(defaults, createBackup: false);
                    CPH.LogInfo($"{LogTag} Migrated legacy GlobalVars to settings.json.");
                }
                catch { }
            }
            CachedSettings = NormalizeSettings(defaults);
            CachedSettingsPath = path;
            if (!File.Exists(path))
                CachedSettingsWriteUtc = DateTime.MinValue;
            return CachedSettings;
        }
    }

    private string GetLegacyOrCurrentGlobal(string unifiedKey)
    {
        string v = GetGlobalStringRaw(unifiedKey);
        if (!string.IsNullOrEmpty(v)) return v;
        if (unifiedKey != null && unifiedKey.StartsWith(GlobalPrefix, StringComparison.Ordinal))
            return GetGlobalStringRaw(LegacyGlobalPrefix + unifiedKey.Substring(GlobalPrefix.Length));
        return "";
    }

    private string GetLegacyOrCurrentGlobalPreserveSpaces(string unifiedKey)
    {
        string v = GetGlobalStringPreserveSpaces(unifiedKey);
        if (!string.IsNullOrEmpty(v)) return v;
        if (unifiedKey != null && unifiedKey.StartsWith(GlobalPrefix, StringComparison.Ordinal))
            return GetGlobalStringPreserveSpaces(LegacyGlobalPrefix + unifiedKey.Substring(GlobalPrefix.Length));
        return "";
    }

    protected bool HasLegacySettings()
    {
        if (!string.IsNullOrEmpty(GetLegacyOrCurrentGlobal(VarLanguage))) return true;
        if (!string.IsNullOrEmpty(GetLegacyOrCurrentGlobal(VarCheckForUpdates))) return true;
        if (!string.IsNullOrEmpty(GetLegacyOrCurrentGlobal(VarUpdateNotifyChat))) return true;
        if (!string.IsNullOrEmpty(GetLegacyOrCurrentGlobal(VarUpdateChannel))) return true;
        if (!string.IsNullOrEmpty(GetLegacyOrCurrentGlobal(VarExcelFilePath))) return true;

        for (int i = 0; i < CustomMessageKeys.Length; i++)
        {
            string key = CustomMessageKeys[i];
            string val = GetLegacyOrCurrentGlobalPreserveSpaces(GlobalPrefix + key);
            if (!string.IsNullOrEmpty(val) &&
                !string.Equals(val, GetBuiltInMessage(key, "de"), StringComparison.Ordinal) &&
                !string.Equals(val, GetBuiltInMessage(key, "en"), StringComparison.Ordinal))
            {
                return true;
            }
        }
        return false;
    }

    private void ApplyLegacySettingsTo(PluginSettings target)
    {
        if (target == null) return;

        string legacyLang = GetLegacyOrCurrentGlobal(VarLanguage);
        if (!string.IsNullOrEmpty(legacyLang)) target.Language = NormalizeLanguage(legacyLang);

        string legacyCheck = GetLegacyOrCurrentGlobal(VarCheckForUpdates);
        if (!string.IsNullOrEmpty(legacyCheck)) target.CheckForUpdates = ParseBoolLoose(legacyCheck, true);

        string legacyNotify = GetLegacyOrCurrentGlobal(VarUpdateNotifyChat);
        if (!string.IsNullOrEmpty(legacyNotify)) target.UpdateNotifyChat = ParseBoolLoose(legacyNotify, true);

        string legacyChan = GetLegacyOrCurrentGlobal(VarUpdateChannel);
        if (!string.IsNullOrEmpty(legacyChan)) target.UpdateChannel = NormalizeUpdateChannel(legacyChan);

        string legacyFile = GetLegacyOrCurrentGlobal(VarExcelFilePath);
        if (!string.IsNullOrEmpty(legacyFile)) target.ExcelFilePath = legacyFile;

        string legacySheet = GetLegacyOrCurrentGlobal(VarExcelSheetName);
        if (!string.IsNullOrEmpty(legacySheet)) target.SheetName = legacySheet;

        string legacyMode = GetLegacyOrCurrentGlobal(VarSelectionMode);
        if (!string.IsNullOrEmpty(legacyMode)) target.SelectionMode = NormalizeSelectionMode(legacyMode);

        if (target.CustomMessages == null)
            target.CustomMessages = new Dictionary<string, string>(StringComparer.Ordinal);

        for (int i = 0; i < CustomMessageKeys.Length; i++)
        {
            string key = CustomMessageKeys[i];
            string val = GetLegacyOrCurrentGlobalPreserveSpaces(GlobalPrefix + key);
            if (!string.IsNullOrEmpty(val) &&
                !string.Equals(val, GetBuiltInMessage(key, "de"), StringComparison.Ordinal) &&
                !string.Equals(val, GetBuiltInMessage(key, "en"), StringComparison.Ordinal))
            {
                target.CustomMessages[key] = val;
            }
        }
    }

    protected void ApplySettingsToRuntimeGlobals(PluginSettings normalized)
    {
        if (normalized == null) return;
        SetVar(VarLanguage, normalized.Language);
        SetVar(VarCheckForUpdates, normalized.CheckForUpdates ? "true" : "false");
        SetVar(VarUpdateNotifyChat, normalized.UpdateNotifyChat ? "true" : "false");
        SetVar(VarUpdateChannel, normalized.UpdateChannel);
        SetVar(VarExcelFilePath, normalized.ExcelFilePath ?? "");
        SetVar(VarExcelSheetName, normalized.SheetName ?? "Tabelle1");
        SetVar(VarSelectionMode, normalized.SelectionMode ?? "auto_match_random");
    }

    protected bool SaveSettings(PluginSettings settings)
    {
        lock (StateLock)
        {
            return SaveSettingsInternal(settings, createBackup: true);
        }
    }

    private bool SaveSettingsInternal(PluginSettings settings, bool createBackup)
    {
        try
        {
            EnsurePluginDirectoryAndReadmeLink();
            PluginSettings normalized = NormalizeSettings(settings);
            string dataDir = GetDataDirectory();
            Directory.CreateDirectory(dataDir);

            string settingsPath = GetSettingsFilePath();
            if (createBackup && File.Exists(settingsPath))
            {
                try
                {
                    string backupsDir = GetSettingsBackupsDirectory();
                    Directory.CreateDirectory(backupsDir);
                    string stamp = GetUtcNow().ToString("yyyyMMdd_HHmmss_fff", CultureInfo.InvariantCulture);
                    string backupPath = Path.Combine(backupsDir, "settings_" + stamp + ".json");
                    int suffix = 1;
                    while (File.Exists(backupPath))
                    {
                        backupPath = Path.Combine(backupsDir, "settings_" + stamp + "_" + suffix.ToString("D3", CultureInfo.InvariantCulture) + ".json");
                        suffix++;
                    }
                    File.Copy(settingsPath, backupPath, true);

                    string[] existingBackups = Directory.GetFiles(backupsDir, "settings_*.json");
                    if (existingBackups.Length > MaxSettingsBackups)
                    {
                        Array.Sort(existingBackups, StringComparer.OrdinalIgnoreCase);
                        int toDelete = existingBackups.Length - MaxSettingsBackups;
                        for (int i = 0; i < toDelete; i++)
                        {
                            try { File.Delete(existingBackups[i]); } catch { }
                        }
                    }
                }
                catch { }
            }

            string json = JsonConvert.SerializeObject(normalized, Newtonsoft.Json.Formatting.Indented);
            string tmpPath = settingsPath + ".tmp";
            File.WriteAllText(tmpPath, json, new UTF8Encoding(false));
            if (File.Exists(settingsPath))
            {
                File.Replace(tmpPath, settingsPath, null);
            }
            else
            {
                File.Move(tmpPath, settingsPath);
            }

            CachedSettings = normalized;
            CachedSettingsWriteUtc = File.GetLastWriteTimeUtc(settingsPath);
            CachedSettingsPath = settingsPath;

            ApplySettingsToRuntimeGlobals(normalized);
            return true;
        }
        catch (Exception ex)
        {
            CPH.LogError($"{LogTag} Failed to save settings.json: {SanitizeLogText(ex.Message)}");
            return false;
        }
    }

    // =========================================================================
    // =========================================================================
    // 05 - 8-LANGUAGE (+ CUSTOM) i18n SYSTEM + OS AUTO-DETECTION + MULTILINGUAL GUI
    // =========================================================================
    protected virtual string GetOsCultureName()
    {
        try
        {
            var ui = CultureInfo.CurrentUICulture;
            if (ui != null && !string.IsNullOrEmpty(ui.Name)) return ui.Name;
            var inst = CultureInfo.InstalledUICulture;
            if (inst != null && !string.IsNullOrEmpty(inst.Name)) return inst.Name;
        }
        catch { }
        return "en";
    }

    protected string DetectSystemLanguage()
    {
        string raw = (GetOsCultureName() ?? "").Trim().ToLowerInvariant().Replace("_", "-");
        if (string.IsNullOrEmpty(raw)) return "en";
        if (raw == "de" || raw.StartsWith("de-")) return "de";
        if (raw == "en" || raw.StartsWith("en-")) return "en";
        if (raw == "es" || raw.StartsWith("es-")) return "es";
        if (raw == "fr" || raw.StartsWith("fr-")) return "fr";
        if (raw == "pt" || raw.StartsWith("pt-")) return "pt-br";
        if (raw == "tr" || raw.StartsWith("tr-")) return "tr";
        if (raw == "nl" || raw.StartsWith("nl-")) return "nl";
        if (raw == "pl" || raw.StartsWith("pl-")) return "pl";
        return "en";
    }

    protected string ResolveGuiLanguage(string lang)
    {
        string normalized = NormalizeLanguage(lang);
        return normalized == "custom" ? "en" : normalized;
    }

    private static int GetGuiLangIndex(string lang)
    {
        if (string.IsNullOrEmpty(lang)) return 1;
        switch (lang.Trim().ToLowerInvariant())
        {
            case "de": return 0;
            case "en": return 1;
            case "es": return 2;
            case "fr": return 3;
            case "pt-br": return 4;
            case "tr": return 5;
            case "nl": return 6;
            case "pl": return 7;
            default: return 1;
        }
    }

    // [0]=de, [1]=en, [2]=es, [3]=fr, [4]=pt-br, [5]=tr, [6]=nl, [7]=pl
    private static readonly Dictionary<string, string[]> GuiTexts = new Dictionary<string, string[]>(StringComparer.Ordinal)
    {
        ["hdr_title"] = new[] { "📊 Excel Key Manager Settings", "📊 Excel Key Manager Settings", "📊 Ajustes de Excel Key Manager", "📊 Paramètres Excel Key Manager", "📊 Configurações Excel Key Manager", "📊 Excel Key Manager Ayarları", "📊 Excel Key Manager Instellingen", "📊 Ustawienia Excel Key Manager" },
        ["win_title_fmt"] = new[] { "Excel Key Manager Einstellungen — v{0} ({1})", "Excel Key Manager Settings — v{0} ({1})", "Ajustes de Excel Key Manager — v{0} ({1})", "Paramètres Excel Key Manager — v{0} ({1})", "Configurações Excel Key Manager — v{0} ({1})", "Excel Key Manager Ayarları — v{0} ({1})", "Excel Key Manager Instellingen — v{0} ({1})", "Ustawienia Excel Key Manager — v{0} ({1})" },
        ["hdr_chan_dev"] = new[] { "CHANNEL: DEV", "CHANNEL: DEV", "CANAL: DEV", "CANAL : DEV", "CANAL: DEV", "KANAL: DEV", "KANAAL: DEV", "KANAŁ: DEV" },
        ["hdr_chan_stable"] = new[] { "CHANNEL: STABLE", "CHANNEL: STABLE", "CANAL: STABLE", "CANAL : STABLE", "CANAL: STABLE", "KANAL: STABLE", "KANAAL: STABLE", "KANAŁ: STABLE" },
        ["nav_0"] = new[] { "1. Excel & Giveaway", "1. Excel & Giveaway", "1. Excel y Sorteo", "1. Excel & Giveaway", "1. Excel e Sorteio", "1. Excel ve Çekiliş", "1. Excel & Giveaway", "1. Excel i Giveaway" },
        ["nav_1"] = new[] { "2. Key-Verwaltung", "2. Key Management", "2. Gestión de Claves", "2. Gestion des Clés", "2. Gestão de Chaves", "2. Anahtar Yönetimi", "2. Sleutelbeheer", "2. Zarządzanie Kluczami" },
        ["nav_2"] = new[] { "3. Sprache & Texte", "3. Language & Texts", "3. Idioma y Textos", "3. Langue & Textes", "3. Idioma e Textos", "3. Dil ve Metinler", "3. Taal & Teksten", "3. Język i Teksty" },
        ["nav_3"] = new[] { "4. Update & Kanal", "4. Update & Channel", "4. Actualización y Canal", "4. Mise à jour & Canal", "4. Atualização e Canal", "4. Güncelleme ve Kanal", "4. Update & Kanaal", "4. Aktualizacja i Kanał" },
        ["nav_4"] = new[] { "5. System & Status", "5. System & Status", "5. Sistema y Estado", "5. Système & Statut", "5. Sistema e Status", "5. Sistem ve Durum", "5. Systeem & Status", "5. System i Status" },
        ["nav_5"] = new[] { "6. Changelog", "6. Changelog", "6. Historial", "6. Changelog", "6. Changelog", "6. Değişiklikler", "6. Changelog", "6. Zmiany" },
        ["btn_defaults"] = new[] { "↺ Standardwerte", "↺ Defaults", "↺ Predeterminados", "↺ Par défaut", "↺ Padrões", "↺ Varsayılanlar", "↺ Standaard", "↺ Domyślne" },
        ["btn_close"] = new[] { "Schließen", "Close", "Cerrar", "Fermer", "Fechar", "Kapat", "Sluiten", "Zamknij" },
        ["btn_save"] = new[] { "💾 Speichern", "💾 Save", "💾 Guardar", "💾 Enregistrer", "💾 Salvar", "💾 Kaydet", "💾 Opslaan", "💾 Zapisz" },
        ["status_loaded"] = new[] { "settings.json geladen", "settings.json loaded", "settings.json cargado", "settings.json chargé", "settings.json carregado", "settings.json yüklendi", "settings.json geladen", "Załadowano settings.json" },
        ["status_saved"] = new[] { "Gespeichert (+ Backup erstellt)  •  {0}", "Saved (+ backup created)  •  {0}", "Guardado (+ copia creada)  •  {0}", "Enregistré (+ sauvegarde créée)  •  {0}", "Salvo (+ backup criado)  •  {0}", "Kaydedildi (+ yedek oluşturuldu)  •  {0}", "Opgeslagen (+ back-up gemaakt)  •  {0}", "Zapisano (+ utworzono kopię)  •  {0}" },
        ["status_defaults_saved"] = new[] { "↺ Standardwerte gespeichert (+ Backup) & live synchronisiert.", "↺ Defaults saved (+ backup) & synced live.", "↺ Predeterminados guardados (+ copia) y sincronizados.", "↺ Valeurs par défaut enregistrées (+ sauvegarde).", "↺ Padrões salvos (+ backup) e sincronizados.", "↺ Varsayılanlar kaydedildi (+ yedek) ve eşitlendi.", "↺ Standaardwaarden opgeslagen (+ back-up).", "↺ Zapisano wartości domyślne (+ kopia)." },
        ["msg_defaults_title"] = new[] { "Standardwerte", "Defaults", "Valores predeterminados", "Valeurs par défaut", "Padrões", "Varsayılanlar", "Standaardwaarden", "Wartości domyślne" },
        ["msg_defaults_confirm"] = new[] { "Alle Einstellungen sofort auf Standardwerte zurücksetzen? (Vorher wird automatisch ein Backup angelegt.)", "Reset all settings to default values immediately? (An automatic backup will be created first.)", "¿Restablecer todos los ajustes a los valores predeterminados? (Se creará una copia de seguridad.)", "Réinitialiser tous les paramètres aux valeurs par défaut ? (Une sauvegarde sera créée.)", "Redefinir todas as configurações para os padrões? (Um backup automático será criado.)", "Tüm ayarlar varsayılan değerlere sıfırlansın mı? (Önce otomatik yedek oluşturulur.)", "Alle instellingen terugzetten naar standaardwaarden? (Eerst wordt een back-up gemaakt.)", "Zresetować wszystkie ustawienia do domyślnych? (Najpierw zostanie utworzona kopia.)" },
        ["msg_save_err_title"] = new[] { "Speicherfehler", "Save Error", "Error al guardar", "Erreur d'enregistrement", "Erro ao salvar", "Kaydetme Hatası", "Opslagfout", "Błąd zapisu" },
        ["msg_save_err"] = new[] { "Fehler beim Speichern von settings.json. Details im Streamer.bot-Log.", "Failed to save settings.json. Check the Streamer.bot log for details.", "Error al guardar settings.json. Revisa el registro de Streamer.bot.", "Échec de l'enregistrement de settings.json. Voir les logs Streamer.bot.", "Falha ao salvar settings.json. Veja os logs do Streamer.bot.", "settings.json kaydedilemedi. Ayrıntılar için Streamer.bot günlüğüne bakın.", "Opslaan van settings.json mislukt. Controleer de Streamer.bot-logs.", "Nie udało się zapisać settings.json. Szczegóły w logach Streamer.bot." },

        // Tab 1
        ["subtab_general"] = new[] { "⚙️ Excel & Giveaway", "⚙️ Excel & Giveaway", "⚙️ Excel y Sorteo", "⚙️ Excel & Giveaway", "⚙️ Excel e Sorteio", "⚙️ Excel ve Çekiliş", "⚙️ Excel & Giveaway", "⚙️ Excel i Giveaway" },
        ["subtab_vars"] = new[] { "🔧 Erweitert (Variablen)", "🔧 Advanced (Variables)", "🔧 Avanzado (Variables)", "🔧 Avancé (Variables)", "🔧 Avançado (Variáveis)", "🔧 Gelişmiş (Değişkenler)", "🔧 Geavanceerd (Variabelen)", "🔧 Zaawansowane (Zmienne)" },
        ["t1_file_title"] = new[] { "📊 EXCEL-DATEI & TABELLENBLATT", "📊 EXCEL FILE & WORKSHEET", "📊 ARCHIVO EXCEL Y HOJA", "📊 FICHIER EXCEL & FEUILLE", "📊 ARQUIVO EXCEL E PLANILHA", "📊 EXCEL DOSYASI VE SAYFA", "📊 EXCEL-BESTAND & WERKBLAD", "📊 PLIK EXCEL I ARKUSZ" },
        ["t1_path_lbl"] = new[] { "Pfad zur Excel-Datei (.xlsx):", "Path to Excel file (.xlsx):", "Ruta al archivo Excel (.xlsx):", "Chemin du fichier Excel (.xlsx) :", "Caminho do arquivo Excel (.xlsx):", "Excel dosyası yolu (.xlsx):", "Pad naar Excel-bestand (.xlsx):", "Ścieżka do pliku Excel (.xlsx):" },
        ["t1_btn_browse"] = new[] { "📂 Durchsuchen", "📂 Browse", "📂 Examinar", "📂 Parcourir", "📂 Procurar", "📂 Gözat", "📂 Bladeren", "📂 Przeglądaj" },
        ["t1_sheet_lbl"] = new[] { "Tabellenblatt:", "Worksheet:", "Hoja:", "Feuille :", "Planilha:", "Sayfa:", "Werkblad:", "Arkusz:" },
        ["t1_hdr_lbl"] = new[] { "Header-Zeile:", "Header Row:", "Fila cabecera:", "Ligne d'en-tête :", "Linha cabeçalho:", "Başlık Satırı:", "Koprij:", "Wiersz nagł.:" },
        ["t1_bak_lbl"] = new[] { "XLSX-Backups:", "XLSX Backups:", "Copias XLSX:", "Backups XLSX :", "Backups XLSX:", "XLSX Yedekleri:", "XLSX-back-ups:", "Kopie XLSX:" },
        ["t1_btn_test"] = new[] { "🔍 Testen & Laden", "🔍 Test & Load", "🔍 Probar y Cargar", "🔍 Tester & Charger", "🔍 Testar e Carregar", "🔍 Test Et ve Yükle", "🔍 Testen & Laden", "🔍 Testuj i Załaduj" },
        ["t1_map_title"] = new[] { "🧩 SPALTEN-MAPPING (TABELLE 1)", "🧩 COLUMN MAPPING (SHEET 1)", "🧩 MAPEO DE COLUMNAS (HOJA 1)", "🧩 MAPPAGE DES COLONNES (FEUILLE 1)", "🧩 MAPEAMENTO DE COLUNAS (ABA 1)", "🧩 SÜTUN EŞLEŞTİRME (SAYFA 1)", "🧩 KOLOMKOPPELING (BLAD 1)", "🧩 MAPOWANIE KOLUMN (ARKUSZ 1)" },
        ["t1_chk_autohdr"] = new[] { "Spalten automatisch anhand der Überschriften erkennen (Keys, Game, Plattform, User, Used)", "Auto-detect columns from headers (Keys, Game, Platform, User, Used)", "Detectar columnas automáticamente por encabezados (Keys, Game, Platform, User, Used)", "Détecter les colonnes via les en-têtes (Keys, Game, Platform, User, Used)", "Detectar colunas automaticamente pelos cabeçalhos (Keys, Game, Platform, User, Used)", "Sütunları başlıklardan otomatik algıla (Keys, Game, Platform, User, Used)", "Kolommen automatisch herkennen via koppen (Keys, Game, Platform, User, Used)", "Automatycznie wykrywaj kolumny po nagłówkach (Keys, Game, Platform, User, Used)" },
        ["t1_col_keys"] = new[] { "Keys-Spalte:", "Keys Column:", "Col. Keys:", "Col. Keys :", "Col. Keys:", "Keys Sütunu:", "Keys-kolom:", "Kolumna Keys:" },
        ["t1_col_game"] = new[] { "Game-Spalte:", "Game Column:", "Col. Game:", "Col. Game :", "Col. Game:", "Game Sütunu:", "Game-kolom:", "Kolumna Game:" },
        ["t1_col_plat"] = new[] { "Plattform:", "Platform:", "Plataforma:", "Plateforme :", "Plataforma:", "Platform:", "Platform:", "Platforma:" },
        ["t1_col_user"] = new[] { "User-Spalte:", "User Column:", "Col. User:", "Col. User :", "Col. User:", "User Sütunu:", "User-kolom:", "Kolumna User:" },
        ["t1_col_used"] = new[] { "Used-Spalte:", "Used Column:", "Col. Used:", "Col. Used :", "Col. Used:", "Used Sütunu:", "Used-kolom:", "Kolumna Used:" },
        ["t1_used_mrk"] = new[] { "Used-Marker:", "Used Marker:", "Marca Used:", "Marqueur Used :", "Marca Used:", "Used İşareti:", "Used-markering:", "Znacznik Used:" },
        ["t1_gw_title"] = new[] { "🎁 GIVEAWAY & KEY-AUSWAHLMODUS", "🎁 GIVEAWAY & KEY SELECTION MODE", "🎁 SORTEO Y MODO DE SELECCIÓN", "🎁 GIVEAWAY & MODE DE SÉLECTION", "🎁 SORTEIO E MODO DE SELEÇÃO", "🎁 ÇEKİLİŞ VE ANAHTAR SEÇİM MODU", "🎁 GIVEAWAY & SLEUTELSELECTIEMODUS", "🎁 GIVEAWAY I TRYB WYBORU KLUCZA" },
        ["t1_mode_lbl"] = new[] { "Auswahlmodus beim Giveaway-Claim:", "Selection mode on giveaway claim:", "Modo de selección al reclamar:", "Mode de sélection lors du claim :", "Modo de seleção no resgate:", "Çekiliş kazanıldığında seçim modu:", "Selectiemodus bij giveaway-claim:", "Tryb wyboru przy odbiorze nagrody:" },
        ["t1_pick_cmd"] = new[] { "Number-Pick Command:", "Number-Pick Command:", "Comando Number-Pick:", "Commande Number-Pick :", "Comando Number-Pick:", "Sayı Seçme Komutu:", "Number-Pick commando:", "Komenda Number-Pick:" },
        ["t1_pick_to"] = new[] { "Timeout (Sek., 0=aus):", "Timeout (sec, 0=off):", "Tiempo (seg, 0=off):", "Délai (s, 0=off) :", "Timeout (seg, 0=off):", "Zaman aşımı (sn, 0=kapalı):", "Timeout (sec, 0=uit):", "Limit czasu (s, 0=wył.):" },
        ["t1_chk_to_rnd"] = new[] { "Bei Pick-Timeout automatisch zufälligen Key senden", "Automatically send a random key on pick timeout", "Enviar una clave aleatoria automáticamente al expirar el tiempo", "Envoyer une clé aléatoire automatiquement à l'expiration", "Enviar chave aleatória automaticamente ao expirar o tempo", "Süre dolduğunda otomatik rastgele anahtar gönder", "Stuur automatisch een willekeurige sleutel bij time-out", "Automatycznie wyślij losowy klucz po upływie czasu" },
        ["t1_chk_mod_ovr"] = new[] { "Mods/Broadcaster dürfen Number-Pick stellvertretend ausführen", "Allow mods/broadcaster to run number-pick on winner's behalf", "Permitir a mods/broadcaster elegir número por el ganador", "Autoriser mods/broadcaster à choisir pour le gagnant", "Permitir que mods/broadcaster escolham pelo vencedor", "Moderatör/yayıncı kazanan adına sayı seçebilir", "Mods/broadcaster mogen namens winnaar kiezen", "Moderatorzy/broadcaster mogą wybrać numer za zwycięzcę" },
        ["t1_wh_title"] = new[] { "💬 TWITCH WHISPER & SBOT_GIVEAWAY", "💬 TWITCH WHISPER & SBOT_GIVEAWAY", "💬 TWITCH WHISPER Y SBOT_GIVEAWAY", "💬 TWITCH WHISPER & SBOT_GIVEAWAY", "💬 TWITCH WHISPER E SBOT_GIVEAWAY", "💬 TWITCH WHISPER VE SBOT_GIVEAWAY", "💬 TWITCH WHISPER & SBOT_GIVEAWAY", "💬 TWITCH WHISPER I SBOT_GIVEAWAY" },
        ["t1_wh_acc"] = new[] { "Twitch-Account für Whisper-Versand (CPH.SendWhisper):", "Twitch account for sending whispers (CPH.SendWhisper):", "Cuenta de Twitch para enviar susurros (CPH.SendWhisper):", "Compte Twitch pour les chuchotements (CPH.SendWhisper) :", "Conta Twitch para envio de sussurros (CPH.SendWhisper):", "Fısıltı göndermek için Twitch hesabı (CPH.SendWhisper):", "Twitch-account voor whispers (CPH.SendWhisper):", "Konto Twitch do wysyłania szeptów (CPH.SendWhisper):" },
        ["t1_chk_chat"] = new[] { "Bestätigung im Twitch-Chat senden (ohne Key!)", "Send confirmation in Twitch chat (without key!)", "Enviar confirmación en el chat de Twitch (¡sin clave!)", "Envoyer une confirmation dans le chat Twitch (sans clé !)", "Enviar confirmação no chat da Twitch (sem a chave!)", "Twitch sohbetinde onay gönder (anahtar olmadan!)", "Bevestiging in Twitch-chat sturen (zonder sleutel!)", "Wyślij potwierdzenie na czacie Twitch (bez klucza!)" },
        ["t1_chk_mask"] = new[] { "Keys im Streamer.bot-Log maskieren (z. B. ABC*****XYZ)", "Mask keys in Streamer.bot log (e.g. ABC*****XYZ)", "Enmascarar claves en el registro de Streamer.bot (ej. ABC*****XYZ)", "Masquer les clés dans les logs Streamer.bot (ex. ABC*****XYZ)", "Mascarar chaves no log do Streamer.bot (ex. ABC*****XYZ)", "Streamer.bot günlüğünde anahtarları gizle (örn. ABC*****XYZ)", "Sleutels maskeren in Streamer.bot-log (bijv. ABC*****XYZ)", "Maskuj klucze w logach Streamer.bot (np. ABC*****XYZ)" },
        ["t1_chk_gw"] = new[] { "sbot_giveaway Begleit-Integration aktivieren", "Enable sbot_giveaway companion integration", "Activar integración con sbot_giveaway", "Activer l'intégration sbot_giveaway", "Ativar integração com sbot_giveaway", "sbot_giveaway entegrasyonunu etkinleştir", "sbot_giveaway-integratie inschakelen", "Włącz integrację z sbot_giveaway" },

        // Variables Sub-Tab
        ["var_btn_reload"] = new[] { "🔄 Live laden", "🔄 Reload Live", "🔄 Recargar", "🔄 Recharger", "🔄 Recarregar", "🔄 Yenile", "🔄 Herladen", "🔄 Odśwież" },
        ["var_list_title"] = new[] { "📋 STREAMER.BOT GLOBAL VARIABLES (LIVE)", "📋 STREAMER.BOT GLOBAL VARIABLES (LIVE)", "📋 VARIABLES GLOBALES DE STREAMER.BOT (LIVE)", "📋 VARIABLES GLOBALES STREAMER.BOT (LIVE)", "📋 VARIÁVEIS GLOBAIS DO STREAMER.BOT (LIVE)", "📋 STREAMER.BOT GENEL DEĞİŞKENLERİ (CANLI)", "📋 STREAMER.BOT GLOBALE VARIABELEN (LIVE)", "📋 ZMIENNE GLOBALNE STREAMER.BOT (LIVE)" },
        ["var_edit_title"] = new[] { "✏️ WERT KORRIGIEREN / LIVE SETZEN", "✏️ EDIT / SET LIVE VALUE", "✏️ EDITAR / ESTABLECER VALOR EN VIVO", "✏️ MODIFIER / DÉFINIR EN DIRECT", "✏️ EDITAR / DEFINIR VALOR AO VIVO", "✏️ DEĞERİ DÜZENLE / CANLI AYARLA", "✏️ WAARDE BEWERKEN / LIVE INSTELLEN", "✏️ EDYTUJ / USTAW NA ŻYWO" },
        ["var_int_lbl"] = new[] { "Ganzzahl-Wert:", "Integer Value:", "Valor entero:", "Valeur entière :", "Valor inteiro:", "Tam Sayı Değeri:", "Geheel getal:", "Wartość całkowita:" },
        ["var_bool_lbl"] = new[] { "Status (Boolean):", "Status (Boolean):", "Estado (Booleano):", "Statut (Booléen) :", "Status (Booleano):", "Durum (Boolean):", "Status (Boolean):", "Status (Boolean):" },
        ["var_str_lbl"] = new[] { "Text-Wert:", "Text Value:", "Valor de texto:", "Valeur texte :", "Valor de texto:", "Metin Değeri:", "Tekstwaarde:", "Wartość tekstowa:" },
        ["var_btn_apply"] = new[] { "✅ Live setzen", "✅ Set Live", "✅ Aplicar", "✅ Appliquer", "✅ Aplicar", "✅ Uygula", "✅ Toepassen", "✅ Zastosuj" },
        ["var_btn_reset"] = new[] { "↺ Standard", "↺ Default", "↺ Predet.", "↺ Défaut", "↺ Padrão", "↺ Varsayılan", "↺ Standaard", "↺ Domyślna" },
        ["var_custom_title"] = new[] { "➕ Freie Global-Variable setzen", "➕ Set Custom Global Variable", "➕ Establecer variable global libre", "➕ Définir une variable globale libre", "➕ Definir variável global livre", "➕ Özel Genel Değişken Ayarla", "➕ Vrije globale variabele instellen", "➕ Ustaw dowolną zmienną globalną" },
        ["var_custom_apply"] = new[] { "Setzen", "Set", "Fijar", "Définir", "Definir", "Ayarla", "Instellen", "Ustaw" },

        // Tab 2: Key Management
        ["t2_kpi_total"] = new[] { "GESAMT-KEYS", "TOTAL KEYS", "CLAVES TOTALES", "CLÉS TOTALES", "TOTAL DE CHAVES", "TOPLAM ANAHTAR", "TOTAAL SLEUTELS", "WSZYSTKIE KLUCZE" },
        ["t2_kpi_avail"] = new[] { "FREIE KEYS (1 BIS N)", "AVAILABLE KEYS (1 TO N)", "CLAVES LIBRES (1 A N)", "CLÉS LIBRES (1 À N)", "CHAVES LIVRES (1 A N)", "BOŞ ANAHTARLAR (1 - N)", "VRIJE SLEUTELS (1 TOT N)", "WOLNE KLUCZE (1 DO N)" },
        ["t2_kpi_used"] = new[] { "VERGEBENE KEYS", "CLAIMED KEYS", "CLAVES ENTREGADAS", "CLÉS ATTRIBUÉES", "CHAVES ENTREGUES", "VERİLEN ANAHTARLAR", "UITGEGEVEN SLEUTELS", "WYDANE KLUCZE" },
        ["t2_kpi_pend"] = new[] { "PENDING WRITES", "PENDING WRITES", "ESCRITURAS PENDIENTES", "ÉCRITURES EN ATTENTE", "GRAVAÇÕES PENDENTES", "BEKLEYEN YAZMALAR", "OPENSTAANDE WRITES", "OCZEKUJĄCE ZAPISY" },
        ["t2_chk_raw"] = new[] { "Keys sichtbar", "Show keys", "Mostrar claves", "Afficher clés", "Mostrar chaves", "Anahtarları göster", "Sleutels tonen", "Pokaż klucze" },
        ["t2_btn_reload"] = new[] { "🔄 Neu laden", "🔄 Reload", "🔄 Recargar", "🔄 Recharger", "🔄 Recarregar", "🔄 Yenile", "🔄 Herladen", "🔄 Przeładuj" },
        ["t2_btn_flush"] = new[] { "💾 Pending flushen", "💾 Flush Pending", "💾 Volcar pendientes", "💾 Vider la file", "💾 Gravar pendentes", "💾 Bekleyenleri Yaz", "💾 Pending flushen", "💾 Zapisz oczekujące" },
        ["t2_man_title"] = new[] { "🚀 MANUELLE AUSGABE & WHISPER", "🚀 MANUAL DELIVERY & WHISPER", "🚀 ENTREGA MANUAL Y SUSURRO", "🚀 ENVOI MANUEL & WHISPER", "🚀 ENTREGA MANUAL E SUSSURRO", "🚀 MANUEL TESLİM VE WHISPER", "🚀 HANDMATIGE UITGIFTE & WHISPER", "🚀 RĘCZNE WYDANIE I SZEPT" },
        ["t2_man_user"] = new[] { "Twitch-Username (Login) für manuelle Ausgabe:", "Twitch username (login) for manual delivery:", "Usuario de Twitch (login) para entrega manual:", "Nom d'utilisateur Twitch (login) pour envoi manuel :", "Usuário Twitch (login) para entrega manual:", "Manuel teslim için Twitch kullanıcı adı:", "Twitch-gebruikersnaam (login) voor handmatige uitgifte:", "Nazwa użytkownika Twitch (login) do wydania ręcznego:" },
        ["t2_btn_give"] = new[] { "🎁 Ausgewählten / Zufälligen Key whispern", "🎁 Whisper Selected / Random Key", "🎁 Susurrar clave seleccionada / aleatoria", "🎁 Chuchoter clé sélectionnée / aléatoire", "🎁 Sussurrar chave selecionada / aleatória", "🎁 Seçili / Rastgele Anahtarı Fısılda", "🎁 Geselecteerde / Willekeurige sleutel whisperen", "🎁 Wyślij szeptem wybrany / losowy klucz" },
        ["t2_act_title"] = new[] { "KEY-AKTIONEN & CLAIM-LOG", "KEY ACTIONS & CLAIM LOG", "ACCIONES DE CLAVE Y REGISTRO", "ACTIONS CLÉ & JOURNAL", "AÇÕES DE CHAVE E HISTÓRICO", "ANAHTAR İŞLEMLERİ VE KAYIT", "SLEUTELACTIES & CLAIM-LOG", "AKCJE KLUCZA I HISTORIA" },
        ["t2_btn_resend"] = new[] { "🔁 Whisper erneut senden (Claim-Log)", "🔁 Resend Whisper (Claim Log)", "🔁 Reenviar susurro (Registro)", "🔁 Renvoyer le whisper (Journal)", "🔁 Reenviar sussurro (Histórico)", "🔁 Fısıltıyı Yeniden Gönder", "🔁 Whisper opnieuw sturen (Claim-Log)", "🔁 Wyślij szept ponownie (Historia)" },
        ["t2_btn_release"] = new[] { "🔓 Key wieder freigeben", "🔓 Release Key Again", "🔓 Liberar clave", "🔓 Libérer la clé", "🔓 Liberar chave", "🔓 Anahtarı Serbest Bırak", "🔓 Sleutel weer vrijgeven", "🔓 Zwolnij klucz ponownie" },
        ["t2_btn_reraffle"] = new[] { "🎲 Key erneut verlosen", "🎲 Re-raffle Key", "🎲 Volver a sortear clave", "🎲 Remettre en jeu la clé", "🎲 Sortear chave novamente", "🎲 Anahtarı Yeniden Çek", "🎲 Sleutel opnieuw verloten", "🎲 Rozlosuj klucz ponownie" },
        ["t2_log_hint"] = new[] { "Hinweis: Alle ausgegebenen Keys werden lokal in claim_history.json protokolliert.", "Note: All delivered keys are logged locally in claim_history.json.", "Nota: Todas las claves entregadas se guardan en claim_history.json.", "Note : Toutes les clés envoyées sont journalisées dans claim_history.json.", "Nota: Todas as chaves entregues são registradas em claim_history.json.", "Not: Verilen tüm anahtarlar claim_history.json dosyasına kaydedilir.", "Let op: Alle uitgegeven sleutels worden lokaal opgeslagen in claim_history.json.", "Uwaga: Wszystkie wydane klucze są zapisywane w claim_history.json." },

        // Tab 3: Language & Texts
        ["lang_lbl"] = new[] { "Sprache (excelLanguage):", "Language (excelLanguage):", "Idioma (excelLanguage):", "Langue (excelLanguage) :", "Idioma (excelLanguage):", "Dil (excelLanguage):", "Taal (excelLanguage):", "Język (excelLanguage):" },
        ["lang_btn_tpl"] = new[] { "📋 Vorlage übernehmen", "📋 Copy Template", "📋 Copiar plantilla", "📋 Copier le modèle", "📋 Copiar modelo", "📋 Şablonu Kopyala", "📋 Sjabloon kopiëren", "📋 Kopiuj szablon" },
        ["lang_btn_reset"] = new[] { "↺ Custom-Texte leeren", "↺ Clear Custom Texts", "↺ Limpiar textos custom", "↺ Effacer textes custom", "↺ Limpar textos custom", "↺ Özel Metinleri Temizle", "↺ Eigen teksten wissen", "↺ Wyczyść własne teksty" },
        ["lang_keys_title"] = new[] { "📂 NACHRICHTEN-KEYS", "📂 MESSAGE KEYS", "📂 CLAVES DE MENSAJE", "📂 CLÉS DE MESSAGE", "📂 CHAVES DE MENSAGEM", "📂 MESAJ ANAHTARLARI", "📂 BERICHTSLEUTELS", "📂 KLUCZE WIADOMOŚCI" },
        ["lang_placeholders_hint"] = new[] { "Klickbare Platzhalter (fügt an Cursor-Position ein):", "Clickable placeholders (inserts at cursor position):", "Marcadores clicables (inserta en el cursor):", "Variables cliquables (insère au curseur) :", "Marcadores clicáveis (insere no cursor):", "Tıklanabilir yer tutucular (imleç konumuna ekler):", "Klikbare tijdelijke aanduidingen (voegt in bij cursor):", "Klikalne znaczniki (wstawia w pozycji kursora):" },
        ["lang_preview_hdr"] = new[] { "💬 Live-Vorschau:\n", "💬 Live Preview:\n", "💬 Vista previa:\n", "💬 Aperçu en direct :\n", "💬 Prévia ao vivo:\n", "💬 Canlı Önizleme:\n", "💬 Live voorbeeld:\n", "💬 Podgląd na żywo:\n" },
        ["lang_tpl_loaded"] = new[] { "Vorlage aus '{0}' in Custom-Texte übernommen.", "Template from '{0}' copied to custom texts.", "Plantilla de '{0}' copiada a textos personalizados.", "Modèle de '{0}' copié dans les textes personnalisés.", "Modelo de '{0}' copiado para textos personalizados.", "'{0}' şablonu özel metinlere kopyalandı.", "Sjabloon van '{0}' gekopieerd naar eigen teksten.", "Szablon z '{0}' skopiowany do własnych tekstów." },
        ["lang_custom_cleared"] = new[] { "Custom-Texte geleert (Standard-Sprachtexte aktiv).", "Custom texts cleared (built-in texts active).", "Textos personalizados borrados (textos integrados activos).", "Textes personnalisés effacés (textes intégrés actifs).", "Textos personalizados limpos (textos padrão ativos).", "Özel metinler temizlendi (yerleşik metinler aktif).", "Eigen teksten gewist (standaardteksten actief).", "Wyczyszczono własne teksty (aktywne wbudowane)." },

        // Tab 4: Update & Channel
        ["upd_chan_title"] = new[] { "📡 UPDATE-KANAL & AUTOMATIK", "📡 UPDATE CHANNEL & AUTOMATION", "📡 CANAL DE ACTUALIZACIÓN Y AUTOMATIZACIÓN", "📡 CANAL DE MISE À JOUR & AUTOMATISATION", "📡 CANAL DE ATUALIZAÇÃO E AUTOMAÇÃO", "📡 GÜNCELLEME KANALI VE OTOMASYON", "📡 UPDATEKANAAL & AUTOMATISERING", "📡 KANAŁ AKTUALIZACJI I AUTOMATYZACJA" },
        ["upd_stable_radio"] = new[] { "📦 Stable (GitHub-Releases)", "📦 Stable (GitHub Releases)", "📦 Stable (Lanzamientos de GitHub)", "📦 Stable (Releases GitHub)", "📦 Stable (Releases do GitHub)", "📦 Stable (GitHub Sürümleri)", "📦 Stable (GitHub Releases)", "📦 Stable (Wydania GitHub)" },
        ["upd_stable_hint"] = new[] { "Stabile Releases von main.", "Stable releases from main.", "Versiones estables desde main.", "Versions stables depuis main.", "Versões estáveis do branch main.", "main dalından kararlı sürümler.", "Stabiele releases van main.", "Stabilne wydania z gałęzi main." },
        ["upd_dev_radio"] = new[] { "🧪 Dev / Beta (dev-Branch)", "🧪 Dev / Beta (dev branch)", "🧪 Dev / Beta (rama dev)", "🧪 Dev / Bêta (branche dev)", "🧪 Dev / Beta (branch dev)", "🧪 Dev / Beta (dev dalı)", "🧪 Dev / Beta (dev-branch)", "🧪 Dev / Beta (gałąź dev)" },
        ["upd_dev_hint"] = new[] { "Neueste Builds direkt vom dev-Branch.", "Latest builds directly from the dev branch.", "Últimas compilaciones directamente de la rama dev.", "Dernières versions directement depuis la branche dev.", "Compilações mais recentes diretamente do branch dev.", "Doğrudan dev dalından en yeni derlemeler.", "Nieuwste builds direct van de dev-branch.", "Najnowsze kompilacje bezpośrednio z gałęzi dev." },
        ["upd_auto_chk"] = new[] { "Automatisch auf Updates prüfen (alle 24h)", "Automatically check for updates (every 24h)", "Comprobar actualizaciones automáticamente (cada 24h)", "Vérifier automatiquement les mises à jour (toutes les 24h)", "Verificar atualizações automaticamente (a cada 24h)", "Güncellemeleri otomatik kontrol et (her 24 saatte)", "Automatisch controleren op updates (elke 24u)", "Automatycznie sprawdzaj aktualizacje (co 24h)" },
        ["upd_notify_chk"] = new[] { "Bei neuem Update im Twitch-Chat benachrichtigen", "Notify in Twitch chat when an update is available", "Notificar en el chat de Twitch si hay actualización", "Notifier dans le chat Twitch en cas de mise à jour", "Notificar no chat da Twitch quando houver atualização", "Yeni güncellemede Twitch sohbetinde bildir", "Melden in Twitch-chat bij een nieuwe update", "Powiadamiaj na czacie Twitch o nowej aktualizacji" },
        ["upd_tok_title"] = new[] { "🔑 GITHUB-TOKEN (OPTIONAL, DPAPI-VERSCHLÜSSELT)", "🔑 GITHUB TOKEN (OPTIONAL, DPAPI-ENCRYPTED)", "🔑 TOKEN DE GITHUB (OPCIONAL, CIFRADO DPAPI)", "🔑 JETON GITHUB (OPTIONNEL, CHIFFRÉ DPAPI)", "🔑 TOKEN GITHUB (OPCIONAL, CRIPTOGRAFADO DPAPI)", "🔑 GITHUB TOKENİ (İSTEĞE BAĞLI, DPAPI ŞİFRELİ)", "🔑 GITHUB-TOKEN (OPTIONEEL, DPAPI-VERSLEUTELD)", "🔑 TOKEN GITHUB (OPCJONALNY, SZYFROWANY DPAPI)" },
        ["upd_tok_save"] = new[] { "🔒 Token verschlüsselt speichern", "🔒 Save Encrypted Token", "🔒 Guardar token cifrado", "🔒 Enregistrer le jeton chiffré", "🔒 Salvar token criptografado", "🔒 Şifreli Tokeni Kaydet", "🔒 Token versleuteld opslaan", "🔒 Zapisz zaszyfrowany token" },
        ["upd_tok_clear"] = new[] { "🗑️ Entfernen", "🗑️ Remove", "🗑️ Eliminar", "🗑️ Supprimer", "🗑️ Remover", "🗑️ Kaldır", "🗑️ Verwijderen", "🗑️ Usuń" },
        ["upd_ctrl_title"] = new[] { "🚀 UPDATE-STEUERUNG", "🚀 UPDATE CONTROLS", "🚀 CONTROL DE ACTUALIZACIONES", "🚀 CONTRÔLE DES MISES À JOUR", "🚀 CONTROLE DE ATUALIZAÇÕES", "🚀 GÜNCELLEME KONTROLÜ", "🚀 UPDATEBEHEER", "🚀 STEROWANIE AKTUALIZACJĄ" },
        ["upd_installed_lbl"] = new[] { "Installierte Version:", "Installed Version:", "Versión instalada:", "Version installée :", "Versão instalada:", "Yüklü Sürüm:", "Geïnstalleerde versie:", "Zainstalowana wersja:" },
        ["upd_btn_check"] = new[] { "🔍 Jetzt auf Updates prüfen", "🔍 Check for Updates Now", "🔍 Comprobar actualizaciones ahora", "🔍 Vérifier les mises à jour", "🔍 Verificar atualizações agora", "🔍 Şimdi Güncellemeleri Kontrol Et", "🔍 Nu op updates controleren", "🔍 Sprawdź aktualizacje teraz" },
        ["upd_btn_dl"] = new[] { "⬇️ Update herunterladen (update.sb)", "⬇️ Download Update (update.sb)", "⬇️ Descargar actualización (update.sb)", "⬇️ Télécharger la mise à jour (update.sb)", "⬇️ Baixar atualização (update.sb)", "⬇️ Güncellemeyi İndir (update.sb)", "⬇️ Update downloaden (update.sb)", "⬇️ Pobierz aktualizację (update.sb)" },
        ["upd_btn_rb"] = new[] { "⏪ Rollback auf letztes Stable-Release", "⏪ Rollback to Latest Stable Release", "⏪ Volver a la última versión Stable", "⏪ Revenir à la dernière version Stable", "⏪ Reverter para a última Stable", "⏪ Son Kararlı Sürüme Geri Dön", "⏪ Terugzetten naar laatste Stable", "⏪ Przywróć ostatnią wersję Stable" },
        ["upd_btn_open"] = new[] { "📂 Update-Ordner öffnen", "📂 Open Updates Folder", "📂 Abrir carpeta de actualizaciones", "📂 Ouvrir le dossier des mises à jour", "📂 Abrir pasta de atualizações", "📂 Güncelleme Klasörünü Aç", "📂 Updatemap openen", "📂 Otwórz folder aktualizacji" },

        // Tab 5: System & Status
        ["sys_live_title"] = new[] { "📡 LIVE-STATUS & WARTUNG (3s AUTO-REFRESH)", "📡 LIVE STATUS & MAINTENANCE (3s AUTO-REFRESH)", "📡 ESTADO EN VIVO Y MANTENIMIENTO (3s AUTO)", "📡 STATUT EN DIRECT & MAINTENANCE (3s AUTO)", "📡 STATUS AO VIVO E MANUTENÇÃO (3s AUTO)", "📡 CANLI DURUM VE BAKIM (3sn OTOMATİK)", "📡 LIVE STATUS & ONDERHOUD (3s AUTO)", "📡 STATUS NA ŻYWO I KONSERWACJA (3s AUTO)" },
        ["sys_badge_ready"] = new[] { "BEREIT", "READY", "LISTO", "PRÊT", "PRONTO", "HAZIR", "GEREED", "GOTOWE" },
        ["sys_badge_debug"] = new[] { "DEBUG AKTIV", "DEBUG ACTIVE", "DEBUG ACTIVO", "DEBUG ACTIF", "DEBUG ATIVO", "DEBUG AKTİF", "DEBUG ACTIEF", "DEBUG AKTYWNY" },
        ["sys_btn_reload"] = new[] { "🔄 settings.json von Disk neu laden", "🔄 Reload settings.json from Disk", "🔄 Recargar settings.json del disco", "🔄 Recharger settings.json du disque", "🔄 Recarregar settings.json do disco", "🔄 settings.json Dosyasını Yeniden Yükle", "🔄 settings.json opnieuw laden van schijf", "🔄 Przeładuj settings.json z dysku" },
        ["sys_btn_github"] = new[] { "🌐 GitHub-Repository öffnen", "🌐 Open GitHub Repository", "🌐 Abrir repositorio en GitHub", "🌐 Ouvrir le dépôt GitHub", "🌐 Abrir repositório no GitHub", "🌐 GitHub Deposunu Aç", "🌐 GitHub-repository openen", "🌐 Otwórz repozytorium GitHub" },
        ["sys_save_hint"] = new[] { "Hinweis: Änderungen werden nach Klick auf „Speichern“ sofort von allen laufenden Actions übernommen.", "Note: Changes take effect immediately for all running actions after clicking 'Save'.", "Nota: Los cambios se aplican inmediatamente tras hacer clic en 'Guardar'.", "Note : Les modifications s'appliquent immédiatement après avoir cliqué sur 'Enregistrer'.", "Nota: As alterações entram em vigor imediatamente após clicar em 'Salvar'.", "Not: Değişiklikler 'Kaydet'e tıkladıktan sonra tüm eylemlerde hemen geçerli olur.", "Let op: Wijzigingen worden direct actief na klikken op 'Opslaan'.", "Uwaga: Zmiany działają natychmiast po kliknięciu 'Zapisz'." },
        ["sys_diag_title"] = new[] { "🛠️ DIAGNOSE, DEBUG & ABLAGE", "🛠️ DIAGNOSTICS, DEBUG & STORAGE", "🛠️ DIAGNÓSTICO, DEBUG Y ALMACENAMIENTO", "🛠️ DIAGNOSTIC, DEBUG & STOCKAGE", "🛠️ DIAGNÓSTICO, DEBUG E ARMAZENAMENTO", "🛠️ TANILAMA, HATA AYIKLAMA VE DEPOLAMA", "🛠️ DIAGNOSE, DEBUG & OPSLAG", "🛠️ DIAGNOSTYKA, DEBUG I PLIKI" },
        ["sys_debug_chk"] = new[] { "Erweitertes Debug-Logging im Streamer.bot-Log aktivieren", "Enable verbose debug logging in Streamer.bot log", "Activar registro de depuración detallado en Streamer.bot", "Activer les logs de débogage détaillés dans Streamer.bot", "Ativar log de depuração detalhado no Streamer.bot", "Streamer.bot günlüğünde ayrıntılı hata ayıklamayı etkinleştir", "Uitgebreide debug-logging in Streamer.bot-log inschakelen", "Włącz szczegółowe logowanie debugowania w Streamer.bot" },
        ["sys_btn_plugin_dir"] = new[] { "📂 Plugin-Ordner", "📂 Plugin Folder", "📂 Carpeta Plugin", "📂 Dossier Plugin", "📂 Pasta do Plugin", "📂 Eklenti Klasörü", "📂 Pluginmap", "📂 Folder wtyczki" },
        ["sys_btn_data_dir"] = new[] { "📁 Data-Ordner", "📁 Data Folder", "📁 Carpeta Data", "📁 Dossier Data", "📁 Pasta Data", "📁 Veri Klasörü", "📁 Datamap", "📁 Folder Data" },
        ["sys_btn_backups_dir"] = new[] { "🗂️ Backups-Ordner", "🗂️ Backups Folder", "🗂️ Carpeta Backups", "🗂️ Dossier Backups", "🗂️ Pasta Backups", "🗂️ Yedekler Klasörü", "🗂️ Back-upmap", "🗂️ Folder kopii" },
        ["sys_btn_migrate"] = new[] { "📋 Legacy-Migration", "📋 Legacy Migration", "📋 Migración Legacy", "📋 Migration Legacy", "📋 Migração Legacy", "📋 Eski Veri Aktarımı", "📋 Legacy-migratie", "📋 Migracja Legacy" },

        // Tab 6: Changelog
        ["chg_title"] = new[] { "📜 LETZTE FIXES & ÄNDERUNGEN (GITHUB)", "📜 LATEST FIXES & CHANGES (GITHUB)", "📜 ÚLTIMOS CAMBIOS Y CORRECCIONES (GITHUB)", "📜 DERNIERS CORRECTIFS & CHANGEMENTS (GITHUB)", "📜 ÚLTIMAS CORREÇÕES E ALTERAÇÕES (GITHUB)", "📜 SON DÜZELTMELER VE DEĞİŞİKLİKLER (GITHUB)", "📜 LAATSTE FIXES & WIJZIGINGEN (GITHUB)", "📜 OSTATNIE POPRAWKI I ZMIANY (GITHUB)" },
        ["chg_btn_dev"] = new[] { "🧪 Dev-Commits", "🧪 Dev Commits", "🧪 Commits Dev", "🧪 Commits Dev", "🧪 Commits Dev", "🧪 Dev Commitleri", "🧪 Dev-commits", "🧪 Commity Dev" },
        ["chg_btn_stable"] = new[] { "📦 Releases", "📦 Releases", "📦 Releases", "📦 Releases", "📦 Releases", "📦 Sürümler", "📦 Releases", "📦 Wydania" },
        ["chg_btn_refresh"] = new[] { "🔄 Aktualisieren", "🔄 Refresh", "🔄 Actualizar", "🔄 Actualiser", "🔄 Atualizar", "🔄 Yenile", "🔄 Vernieuwen", "🔄 Odśwież" },
        ["chg_btn_github"] = new[] { "🌐 Auf GitHub öffnen", "🌐 Open on GitHub", "🌐 Abrir en GitHub", "🌐 Ouvrir sur GitHub", "🌐 Abrir no GitHub", "🌐 GitHub'da Aç", "🌐 Openen op GitHub", "🌐 Otwórz na GitHub" },
        ["chg_meta_init"] = new[] { "Klicke auf „Aktualisieren“ oder wechsle die Ansicht, um die letzten Fixes aus GitHub zu laden.", "Click 'Refresh' or switch view to load the latest changes from GitHub.", "Haz clic en 'Actualizar' o cambia la vista para cargar cambios de GitHub.", "Cliquez sur 'Actualiser' ou changez de vue pour charger les changements GitHub.", "Clique em 'Atualizar' ou mude a visualização para carregar do GitHub.", "GitHub'dan son değişiklikleri yüklemek için 'Yenile'ye tıklayın.", "Klik op 'Vernieuwen' of wissel van weergave om GitHub-wijzigingen te laden.", "Kliknij 'Odśwież' lub zmień widok, aby załadować zmiany z GitHub." }
    };

    protected string UiText(string key, string lang)
    {
        if (string.IsNullOrEmpty(key)) return "";
        int idx = GetGuiLangIndex(ResolveGuiLanguage(lang));
        string[] row;
        if (GuiTexts.TryGetValue(key, out row) && row != null)
        {
            if (idx >= 0 && idx < row.Length && !string.IsNullOrEmpty(row[idx])) return row[idx];
            if (row.Length > 1 && !string.IsNullOrEmpty(row[1])) return row[1];
            if (row.Length > 0 && !string.IsNullOrEmpty(row[0])) return row[0];
        }
        return key;
    }

    protected string UiTextFmt(string key, string lang, params object[] args)
    {
        string tpl = UiText(key, lang);
        if (args == null || args.Length == 0) return tpl;
        try { return string.Format(CultureInfo.InvariantCulture, tpl, args); }
        catch { return tpl; }
    }

    private void ApplyGuiLanguageToTree(DependencyObject root, string uiLang)
    {
        if (root == null) return;
        FrameworkElement fe = root as FrameworkElement;
        if (fe != null && fe.Tag is string tagStr && tagStr.StartsWith("i18n:", StringComparison.Ordinal))
        {
            string spec = tagStr.Substring(5);
            string textKey = spec;
            string tipKey = null;
            int sep = spec.IndexOf("|tip:", StringComparison.Ordinal);
            if (sep >= 0)
            {
                textKey = spec.Substring(0, sep);
                tipKey = spec.Substring(sep + 5);
            }
            if (!string.IsNullOrEmpty(textKey))
            {
                string localized = UiText(textKey, uiLang);
                TextBlock tb = fe as TextBlock;
                if (tb != null) tb.Text = localized;
                else
                {
                    ContentControl cc = fe as ContentControl;
                    if (cc != null) cc.Content = localized;
                }
            }
            if (!string.IsNullOrEmpty(tipKey))
                fe.ToolTip = UiText(tipKey, uiLang);
        }

        foreach (object child in LogicalTreeHelper.GetChildren(root))
        {
            DependencyObject dep = child as DependencyObject;
            if (dep != null)
                ApplyGuiLanguageToTree(dep, uiLang);
        }
    }

    private string GetLanguage()
    {
        string argLang = GetArgString("excelLanguage");
        if (!string.IsNullOrEmpty(argLang))
        {
            string normalizedArg = NormalizeLanguage(argLang);
            SetVar(VarLanguage, normalizedArg);
            return normalizedArg;
        }
        return GetStoredLanguageFast();
    }

    private string GetStoredLanguageFast()
    {
        if (HasSettingsFile())
        {
            PluginSettings settings = LoadSettings();
            if (settings != null && !string.IsNullOrEmpty(settings.Language))
                return NormalizeLanguage(settings.Language);
        }
        string globalLang = GetGlobalStringRaw(VarLanguage);
        return !string.IsNullOrEmpty(globalLang) ? NormalizeLanguage(globalLang) : DetectSystemLanguage();
    }

    private string NormalizeLanguage(string raw)
    {
        if (string.IsNullOrEmpty(raw)) return DetectSystemLanguage();
        string s = raw.Trim().ToLowerInvariant().Replace("_", "-");
        switch (s)
        {
            case "custom": case "eigen": case "benutzerdefiniert": return "custom";
            case "de": case "german": case "deutsch": case "deu": return "de";
            case "en": case "english": case "eng": return "en";
            case "es": case "spanish": case "espanol": case "español": case "esp": return "es";
            case "fr": case "french": case "francais": case "français": case "fra": return "fr";
            case "pt": case "pt-br": case "ptbr": case "portuguese": case "portugues": case "português": case "por": return "pt-br";
            case "tr": case "turkish": case "turkce": case "türkçe": case "tur": return "tr";
            case "nl": case "dutch": case "nederlands": case "nld": return "nl";
            case "pl": case "polish": case "polski": case "pol": return "pl";
            default: return "en";
        }
    }

    private string Msg(string key, string lang)
    {
        string normalized = NormalizeLanguage(lang);
        if (normalized == "custom")
        {
            string argVal = GetArgStringRaw(key);
            if (!string.IsNullOrEmpty(argVal))
            {
                SetVar(GlobalPrefix + key, argVal);
                return argVal;
            }
            if (HasSettingsFile())
            {
                PluginSettings settings = LoadSettings();
                if (settings != null && settings.CustomMessages != null &&
                    settings.CustomMessages.TryGetValue(key, out string jsonVal) &&
                    !string.IsNullOrEmpty(jsonVal))
                {
                    return jsonVal;
                }
            }
            string savedVal = GetGlobalStringPreserveSpaces(GlobalPrefix + key);
            if (!string.IsNullOrEmpty(savedVal))
                return savedVal;

            return GetBuiltInMessage(key, "en");
        }
        return GetBuiltInMessage(key, normalized);
    }

    private string GetBuiltInMessage(string key, string lang)
    {
        switch (lang)
        {
            case "de": return GetStandardMessagesDe(key);
            case "es": return GetStandardMessagesEs(key);
            case "fr": return GetStandardMessagesFr(key);
            case "pt-br": return GetStandardMessagesPtBr(key);
            case "tr": return GetStandardMessagesTr(key);
            case "nl": return GetStandardMessagesNl(key);
            case "pl": return GetStandardMessagesPl(key);
            default: return GetStandardMessagesEn(key);
        }
    }

    private string FormatTemplateWithFallback(string template, string placeholder, string value, string fallbackSuffix)
    {
        if (string.IsNullOrEmpty(template)) return value;
        if (template.IndexOf(placeholder, StringComparison.Ordinal) >= 0)
            return template.Replace(placeholder, value);
        return template.TrimEnd() + fallbackSuffix;
    }

    private string GetStandardMessagesDe(string key)
    {
        switch (key)
        {
            case "excelMsgWhisperKey": return "🎉 Glückwunsch %user%! Dein Gewinn (%game% — %platform%): %key%";
            case "excelMsgChatDelivered": return "✅ @%user%, dein Gewinn (%game% | %platform%) wurde dir per Whisper zugesendet! (Noch %remaining% Keys verfügbar)";
            case "excelMsgChatWhisperFailed": return "⚠️ @%user%, dein Gewinn (%game%) wurde reserviert, aber der Whisper konnte nicht zugestellt werden. Bitte melde dich beim Broadcaster!";
            case "excelMsgPickPrompt": return "🎉 Glückwunsch @%user%! Wähle deine Zahl von 1 bis %max% mit %pickCommand% <Zahl> (Zeit: %seconds%s).";
            case "excelMsgPickPromptNoTimeout": return "🎉 Glückwunsch @%user%! Wähle deine Zahl von 1 bis %max% mit %pickCommand% <Zahl>.";
            case "excelMsgPickInvalidRange": return "❌ @%user%, bitte wähle eine gültige Zahl zwischen 1 und %max%!";
            case "excelMsgPickNotWinner": return "❌ @%user%, aktuell darf nur @%winner% eine Zahl wählen!";
            case "excelMsgPickNoActive": return "ℹ️ Aktuell ist keine Key-Zahlenauswahl aktiv.";
            case "excelMsgPickTimeoutRandom": return "⏰ Zeit abgelaufen für @%user%! Es wurde automatisch ein zufälliger Key gezogen und per Whisper gesendet.";
            case "excelMsgPickTimeoutCancel": return "⏰ Zeit abgelaufen für @%user%! Die Zahlenauswahl wurde beendet.";
            case "excelMsgNoKeysAvailable": return "⚠️ Keine freien Keys mehr in der Excel-Liste verfügbar!";
            case "excelMsgPermissionDenied": return "❌ %user%, du hast keine Berechtigung für diesen Befehl! (Nur Moderatoren/Broadcaster)";
            case "excelMsgUpdateAvailable": return "🔔 Excel Key Manager-Update verfügbar! Aktuell: v%currentVersion% → Neu: v%latestVersion% | %url%";
            case "excelMsgUpdateUpToDate": return "✅ Excel Key Manager ist auf dem neuesten Stand (v%currentVersion%).";
            case "excelMsgUpdateCheckFailed": return "⚠️ Update-Prüfung fehlgeschlagen (aktuell: v%currentVersion%). Details im Streamer.bot-Log.";
            case "excelMsgUpdateDenied": return "❌ %user%, nur der Broadcaster darf den Update-Check ausführen!";
            case "excelMsgUpdateDownloadSuccess": return "📦 Update v%latestVersion% gespeichert (%filePath%) & in die Zwischenablage kopiert! In Streamer.bot: Import → Strg+V → Import.";
            case "excelMsgUpdateDownloadFileOnly": return "📦 Update v%latestVersion% gespeichert unter: %filePath% (Inhalt kopieren → Streamer.bot → Import).";
            case "excelMsgUpdateDownloadFailed": return "❌ Download von Update v%latestVersion% fehlgeschlagen. Details im Streamer.bot-Log.";
            case "excelMsgUpdateDownloadDenied": return "❌ %user%, nur der Broadcaster darf das Update herunterladen!";
            default: return "";
        }
    }

    private string GetStandardMessagesEn(string key)
    {
        switch (key)
        {
            case "excelMsgWhisperKey": return "🎉 Congrats %user%! Your prize (%game% — %platform%): %key%";
            case "excelMsgChatDelivered": return "✅ @%user%, your prize (%game% | %platform%) has been sent via Whisper! (%remaining% keys remaining)";
            case "excelMsgChatWhisperFailed": return "⚠️ @%user%, your prize (%game%) has been reserved, but the Whisper could not be delivered. Please contact the broadcaster!";
            case "excelMsgPickPrompt": return "🎉 Congrats @%user%! Pick a number from 1 to %max% using %pickCommand% <number> (Time: %seconds%s).";
            case "excelMsgPickPromptNoTimeout": return "🎉 Congrats @%user%! Pick a number from 1 to %max% using %pickCommand% <number>.";
            case "excelMsgPickInvalidRange": return "❌ @%user%, please pick a valid number between 1 and %max%!";
            case "excelMsgPickNotWinner": return "❌ @%user%, only @%winner% can pick a number right now!";
            case "excelMsgPickNoActive": return "ℹ️ There is no active key number selection right now.";
            case "excelMsgPickTimeoutRandom": return "⏰ Time expired for @%user%! A random key was automatically picked and sent via Whisper.";
            case "excelMsgPickTimeoutCancel": return "⏰ Time expired for @%user%! The number selection was cancelled.";
            case "excelMsgNoKeysAvailable": return "⚠️ No unused keys left in the Excel list!";
            case "excelMsgPermissionDenied": return "❌ %user%, you don't have permission to use this command! (Moderators/Broadcaster only)";
            case "excelMsgUpdateAvailable": return "🔔 Excel Key Manager update available! Current: v%currentVersion% → Latest: v%latestVersion% | %url%";
            case "excelMsgUpdateUpToDate": return "✅ Excel Key Manager is up to date (v%currentVersion%).";
            case "excelMsgUpdateCheckFailed": return "⚠️ Update check failed (current: v%currentVersion%). Check Streamer.bot logs for details.";
            case "excelMsgUpdateDenied": return "❌ %user%, only the broadcaster can run the update check!";
            case "excelMsgUpdateDownloadSuccess": return "📦 Update v%latestVersion% saved (%filePath%) & copied to clipboard! In Streamer.bot: Import → Ctrl+V → Import.";
            case "excelMsgUpdateDownloadFileOnly": return "📦 Update v%latestVersion% saved to: %filePath% (copy contents → Streamer.bot → Import).";
            case "excelMsgUpdateDownloadFailed": return "❌ Failed to download update v%latestVersion%. Check Streamer.bot logs for details.";
            case "excelMsgUpdateDownloadDenied": return "❌ %user%, only the broadcaster can download updates!";
            default: return GetStandardMessagesDe(key);
        }
    }

    private string GetStandardMessagesEs(string key)
    {
        switch (key)
        {
            case "excelMsgWhisperKey": return "🎉 ¡Felicidades %user%! Tu premio (%game% — %platform%): %key%";
            case "excelMsgChatDelivered": return "✅ @%user%, ¡tu premio (%game% | %platform%) fue enviado por susurro! (Quedan %remaining% claves)";
            case "excelMsgChatWhisperFailed": return "⚠️ @%user%, tu premio (%game%) está reservado, pero no se pudo enviar el susurro. ¡Contacta con el broadcaster!";
            case "excelMsgPickPrompt": return "🎉 ¡Felicidades @%user%! Elige un número del 1 al %max% con %pickCommand% <número> (Tiempo: %seconds%s).";
            case "excelMsgPickPromptNoTimeout": return "🎉 ¡Felicidades @%user%! Elige un número del 1 al %max% con %pickCommand% <número>.";
            case "excelMsgPickInvalidRange": return "❌ @%user%, ¡elige un número válido entre 1 y %max%!";
            case "excelMsgPickNotWinner": return "❌ @%user%, ¡solo @%winner% puede elegir un número ahora!";
            case "excelMsgPickNoActive": return "ℹ️ No hay ninguna selección de número activa.";
            case "excelMsgPickTimeoutRandom": return "⏰ ¡Tiempo agotado para @%user%! Se eligió una clave aleatoria y se envió por susurro.";
            case "excelMsgPickTimeoutCancel": return "⏰ ¡Tiempo agotado para @%user%! Se canceló la selección.";
            case "excelMsgNoKeysAvailable": return "⚠️ ¡No quedan claves disponibles en el archivo Excel!";
            case "excelMsgPermissionDenied": return "❌ %user%, no tienes permiso para usar este comando. (Solo Moderadores/Broadcaster)";
            case "excelMsgUpdateAvailable": return "🔔 ¡Actualización de Excel Key Manager disponible! Actual: v%currentVersion% → Nueva: v%latestVersion% | %url%";
            case "excelMsgUpdateUpToDate": return "✅ Excel Key Manager está actualizado (v%currentVersion%).";
            case "excelMsgUpdateCheckFailed": return "⚠️ Error al comprobar actualizaciones (actual: v%currentVersion%).";
            case "excelMsgUpdateDenied": return "❌ %user%, ¡solo el broadcaster puede comprobar actualizaciones!";
            case "excelMsgUpdateDownloadSuccess": return "📦 ¡Actualización v%latestVersion% guardada (%filePath%) y copiada al portapapeles!";
            case "excelMsgUpdateDownloadFileOnly": return "📦 Actualización v%latestVersion% guardada en: %filePath%";
            case "excelMsgUpdateDownloadFailed": return "❌ Error al descargar la actualización v%latestVersion%.";
            case "excelMsgUpdateDownloadDenied": return "❌ %user%, ¡solo el broadcaster puede descargar actualizaciones!";
            default: return GetStandardMessagesEn(key);
        }
    }

    private string GetStandardMessagesFr(string key)
    {
        switch (key)
        {
            case "excelMsgWhisperKey": return "🎉 Félicitations %user% ! Votre gain (%game% — %platform%) : %key%";
            case "excelMsgChatDelivered": return "✅ @%user%, votre gain (%game% | %platform%) a été envoyé par chuchotement ! (%remaining% clés restantes)";
            case "excelMsgChatWhisperFailed": return "⚠️ @%user%, votre gain (%game%) est réservé, mais le chuchotement a échoué. Contactez le streamer !";
            case "excelMsgPickPrompt": return "🎉 Félicitations @%user% ! Choisissez un numéro de 1 à %max% avec %pickCommand% <numéro> (%seconds%s).";
            case "excelMsgPickPromptNoTimeout": return "🎉 Félicitations @%user% ! Choisissez un numéro de 1 à %max% avec %pickCommand% <numéro>.";
            case "excelMsgPickInvalidRange": return "❌ @%user%, choisissez un numéro valide entre 1 et %max% !";
            case "excelMsgPickNotWinner": return "❌ @%user%, seul @%winner% peut choisir un numéro actuellement !";
            case "excelMsgPickNoActive": return "ℹ️ Aucune sélection de numéro n'est active.";
            case "excelMsgPickTimeoutRandom": return "⏰ Temps écoulé pour @%user% ! Une clé aléatoire a été envoyée par chuchotement.";
            case "excelMsgPickTimeoutCancel": return "⏰ Temps écoulé pour @%user% ! Sélection annulée.";
            case "excelMsgNoKeysAvailable": return "⚠️ Plus aucune clé disponible dans le fichier Excel !";
            case "excelMsgPermissionDenied": return "❌ %user%, vous n'avez pas la permission d'utiliser cette commande !";
            case "excelMsgUpdateAvailable": return "🔔 Mise à jour Excel Key Manager disponible ! Actuelle : v%currentVersion% → Nouvelle : v%latestVersion% | %url%";
            case "excelMsgUpdateUpToDate": return "✅ Excel Key Manager est à jour (v%currentVersion%).";
            case "excelMsgUpdateCheckFailed": return "⚠️ Échec de la vérification de mise à jour (actuelle : v%currentVersion%).";
            case "excelMsgUpdateDenied": return "❌ %user%, seul le broadcaster peut vérifier les mises à jour !";
            case "excelMsgUpdateDownloadSuccess": return "📦 Mise à jour v%latestVersion% enregistrée (%filePath%) et copiée !";
            case "excelMsgUpdateDownloadFileOnly": return "📦 Mise à jour v%latestVersion% enregistrée dans : %filePath%";
            case "excelMsgUpdateDownloadFailed": return "❌ Échec du téléchargement de la mise à jour v%latestVersion%.";
            case "excelMsgUpdateDownloadDenied": return "❌ %user%, seul le broadcaster peut télécharger les mises à jour !";
            default: return GetStandardMessagesEn(key);
        }
    }

    private string GetStandardMessagesPtBr(string key)
    {
        switch (key)
        {
            case "excelMsgWhisperKey": return "🎉 Parabéns %user%! Seu prêmio (%game% — %platform%): %key%";
            case "excelMsgChatDelivered": return "✅ @%user%, seu prêmio (%game% | %platform%) foi enviado por sussurro! (%remaining% chaves restantes)";
            case "excelMsgChatWhisperFailed": return "⚠️ @%user%, seu prêmio (%game%) foi reservado, mas o sussurro falhou. Fale com o streamer!";
            case "excelMsgPickPrompt": return "🎉 Parabéns @%user%! Escolha um número de 1 a %max% com %pickCommand% <número> (%seconds%s).";
            case "excelMsgPickPromptNoTimeout": return "🎉 Parabéns @%user%! Escolha um número de 1 a %max% com %pickCommand% <número>.";
            case "excelMsgPickInvalidRange": return "❌ @%user%, escolha um número válido entre 1 e %max%!";
            case "excelMsgPickNotWinner": return "❌ @%user%, apenas @%winner% pode escolher um número agora!";
            case "excelMsgPickNoActive": return "ℹ️ Nenhuma seleção de número ativa no momento.";
            case "excelMsgPickTimeoutRandom": return "⏰ Tempo esgotado para @%user%! Uma chave aleatória foi enviada por sussurro.";
            case "excelMsgPickTimeoutCancel": return "⏰ Tempo esgotado para @%user%! Seleção cancelada.";
            case "excelMsgNoKeysAvailable": return "⚠️ Nenhuma chave disponível no arquivo Excel!";
            case "excelMsgPermissionDenied": return "❌ %user%, você não tem permissão para usar este comando!";
            case "excelMsgUpdateAvailable": return "🔔 Atualização de Excel Key Manager disponível! Atual: v%currentVersion% → Nova: v%latestVersion% | %url%";
            case "excelMsgUpdateUpToDate": return "✅ Excel Key Manager está atualizado (v%currentVersion%).";
            case "excelMsgUpdateCheckFailed": return "⚠️ Falha ao verificar atualizações (atual: v%currentVersion%).";
            case "excelMsgUpdateDenied": return "❌ %user%, apenas o broadcaster pode verificar atualizações!";
            case "excelMsgUpdateDownloadSuccess": return "📦 Atualização v%latestVersion% salva (%filePath%) e copiada!";
            case "excelMsgUpdateDownloadFileOnly": return "📦 Atualização v%latestVersion% salva em: %filePath%";
            case "excelMsgUpdateDownloadFailed": return "❌ Falha ao baixar a atualização v%latestVersion%.";
            case "excelMsgUpdateDownloadDenied": return "❌ %user%, apenas o broadcaster pode baixar atualizações!";
            default: return GetStandardMessagesEn(key);
        }
    }

    private string GetStandardMessagesTr(string key)
    {
        switch (key)
        {
            case "excelMsgWhisperKey": return "🎉 Tebrikler %user%! Ödülün (%game% — %platform%): %key%";
            case "excelMsgChatDelivered": return "✅ @%user%, ödülün (%game% | %platform%) fısıltı ile gönderildi! (%remaining% anahtar kaldı)";
            case "excelMsgChatWhisperFailed": return "⚠️ @%user%, ödülün (%game%) ayrıldı ancak fısıltı gönderilemedi. Lütfen yayıncıya ulaş!";
            case "excelMsgPickPrompt": return "🎉 Tebrikler @%user%! %pickCommand% <sayı> ile 1 ile %max% arasında bir sayı seç (%seconds%s).";
            case "excelMsgPickPromptNoTimeout": return "🎉 Tebrikler @%user%! %pickCommand% <sayı> ile 1 ile %max% arasında bir sayı seç.";
            case "excelMsgPickInvalidRange": return "❌ @%user%, lütfen 1 ile %max% arasında geçerli bir sayı seç!";
            case "excelMsgPickNotWinner": return "❌ @%user%, şu anda sadece @%winner% sayı seçebilir!";
            case "excelMsgPickNoActive": return "ℹ️ Şu anda aktif bir sayı seçimi yok.";
            case "excelMsgPickTimeoutRandom": return "⏰ @%user% için süre doldu! Rastgele bir anahtar fısıltı ile gönderildi.";
            case "excelMsgPickTimeoutCancel": return "⏰ @%user% için süre doldu! Seçim iptal edildi.";
            case "excelMsgNoKeysAvailable": return "⚠️ Excel listesinde kullanılabilir anahtar kalmadı!";
            case "excelMsgPermissionDenied": return "❌ %user%, bu komutu kullanma yetkiniz yok!";
            case "excelMsgUpdateAvailable": return "🔔 Excel Key Manager güncellemesi mevcut! Mevcut: v%currentVersion% → Yeni: v%latestVersion% | %url%";
            case "excelMsgUpdateUpToDate": return "✅ Excel Key Manager güncel (v%currentVersion%).";
            case "excelMsgUpdateCheckFailed": return "⚠️ Güncelleme kontrolü başarısız (mevcut: v%currentVersion%).";
            case "excelMsgUpdateDenied": return "❌ %user%, güncelleme kontrolünü sadece yayıncı çalıştırabilir!";
            case "excelMsgUpdateDownloadSuccess": return "📦 v%latestVersion% güncellemesi kaydedildi (%filePath%) ve kopyalandı!";
            case "excelMsgUpdateDownloadFileOnly": return "📦 v%latestVersion% güncellemesi kaydedildi: %filePath%";
            case "excelMsgUpdateDownloadFailed": return "❌ v%latestVersion% güncellemesi indirilemedi.";
            case "excelMsgUpdateDownloadDenied": return "❌ %user%, güncellemeleri sadece yayıncı indirebilir!";
            default: return GetStandardMessagesEn(key);
        }
    }

    private string GetStandardMessagesNl(string key)
    {
        switch (key)
        {
            case "excelMsgWhisperKey": return "🎉 Gefeliciteerd %user%! Jouw prijs (%game% — %platform%): %key%";
            case "excelMsgChatDelivered": return "✅ @%user%, jouw prijs (%game% | %platform%) is via fluisterbericht verzonden! (%remaining% keys over)";
            case "excelMsgChatWhisperFailed": return "⚠️ @%user%, jouw prijs (%game%) is gereserveerd, maar het fluisterbericht mislukte. Neem contact op met de streamer!";
            case "excelMsgPickPrompt": return "🎉 Gefeliciteerd @%user%! Kies een getal van 1 t/m %max% met %pickCommand% <getal> (%seconds%s).";
            case "excelMsgPickPromptNoTimeout": return "🎉 Gefeliciteerd @%user%! Kies een getal van 1 t/m %max% met %pickCommand% <getal>.";
            case "excelMsgPickInvalidRange": return "❌ @%user%, kies een geldig getal tussen 1 en %max%!";
            case "excelMsgPickNotWinner": return "❌ @%user%, alleen @%winner% mag nu een getal kiezen!";
            case "excelMsgPickNoActive": return "ℹ️ Er is momenteel geen actieve getalkeuze.";
            case "excelMsgPickTimeoutRandom": return "⏰ Tijd verlopen voor @%user%! Er is automatisch een willekeurige key gefluisterd.";
            case "excelMsgPickTimeoutCancel": return "⏰ Tijd verlopen voor @%user%! De keuze is geannuleerd.";
            case "excelMsgNoKeysAvailable": return "⚠️ Geen vrije keys meer beschikbaar in de Excel-lijst!";
            case "excelMsgPermissionDenied": return "❌ %user%, je hebt geen rechten voor dit commando!";
            case "excelMsgUpdateAvailable": return "🔔 Excel Key Manager-update beschikbaar! Huidig: v%currentVersion% → Nieuw: v%latestVersion% | %url%";
            case "excelMsgUpdateUpToDate": return "✅ Excel Key Manager is up-to-date (v%currentVersion%).";
            case "excelMsgUpdateCheckFailed": return "⚠️ Update-controle mislukt (huidig: v%currentVersion%).";
            case "excelMsgUpdateDenied": return "❌ %user%, alleen de broadcaster mag op updates controleren!";
            case "excelMsgUpdateDownloadSuccess": return "📦 Update v%latestVersion% opgeslagen (%filePath%) & gekopieerd!";
            case "excelMsgUpdateDownloadFileOnly": return "📦 Update v%latestVersion% opgeslagen in: %filePath%";
            case "excelMsgUpdateDownloadFailed": return "❌ Downloaden van update v%latestVersion% mislukt.";
            case "excelMsgUpdateDownloadDenied": return "❌ %user%, alleen de broadcaster mag updates downloaden!";
            default: return GetStandardMessagesEn(key);
        }
    }

    private string GetStandardMessagesPl(string key)
    {
        switch (key)
        {
            case "excelMsgWhisperKey": return "🎉 Gratulacje %user%! Twoja nagroda (%game% — %platform%): %key%";
            case "excelMsgChatDelivered": return "✅ @%user%, Twoja nagroda (%game% | %platform%) została wysłana szeptem! (Pozostało %remaining% kluczy)";
            case "excelMsgChatWhisperFailed": return "⚠️ @%user%, Twoja nagroda (%game%) została zarezerwowana, ale szept nie dotarł. Skontaktuj się ze streamerem!";
            case "excelMsgPickPrompt": return "🎉 Gratulacje @%user%! Wybierz liczbę od 1 do %max% za pomocą %pickCommand% <liczba> (%seconds%s).";
            case "excelMsgPickPromptNoTimeout": return "🎉 Gratulacje @%user%! Wybierz liczbę od 1 do %max% za pomocą %pickCommand% <liczba>.";
            case "excelMsgPickInvalidRange": return "❌ @%user%, wybierz poprawną liczbę od 1 do %max%!";
            case "excelMsgPickNotWinner": return "❌ @%user%, teraz tylko @%winner% może wybrać liczbę!";
            case "excelMsgPickNoActive": return "ℹ️ Obecnie nie ma aktywnego wyboru liczby.";
            case "excelMsgPickTimeoutRandom": return "⏰ Czas minął dla @%user%! Losowy klucz został wysłany szeptem.";
            case "excelMsgPickTimeoutCancel": return "⏰ Czas minął dla @%user%! Wybór został anulowany.";
            case "excelMsgNoKeysAvailable": return "⚠️ Brak wolnych kluczy w pliku Excel!";
            case "excelMsgPermissionDenied": return "❌ %user%, nie masz uprawnień do użycia tej komendy!";
            case "excelMsgUpdateAvailable": return "🔔 Dostępna aktualizacja Excel Key Manager! Obecna: v%currentVersion% → Nowa: v%latestVersion% | %url%";
            case "excelMsgUpdateUpToDate": return "✅ Excel Key Manager jest aktualny (v%currentVersion%).";
            case "excelMsgUpdateCheckFailed": return "⚠️ Sprawdzanie aktualizacji nie powiodło się (obecna: v%currentVersion%).";
            case "excelMsgUpdateDenied": return "❌ %user%, tylko streamer może sprawdzać aktualizacje!";
            case "excelMsgUpdateDownloadSuccess": return "📦 Aktualizacja v%latestVersion% zapisana (%filePath%) i skopiowana!";
            case "excelMsgUpdateDownloadFileOnly": return "📦 Aktualizacja v%latestVersion% zapisana w: %filePath%";
            case "excelMsgUpdateDownloadFailed": return "❌ Pobieranie aktualizacji v%latestVersion% nie powiodło się.";
            case "excelMsgUpdateDownloadDenied": return "❌ %user%, tylko streamer może pobierać aktualizacje!";
            default: return GetStandardMessagesEn(key);
        }
    }

    // =========================================================================
    // 06 - DUAL-CHANNEL GITHUB UPDATER, SECURITY & CORE HELPERS
    // =========================================================================
    private bool IsCurrentUserBroadcaster()
    {
        if (IsArgTrue("isFromSharedChatGuest"))
            return false;

        if (IsArgTrue("isBroadcaster") || IsArgTrue("isOwner") || IsArgTrue("isChannelOwner") || IsArgTrue("isTwitchBroadcaster"))
            return true;

        string role = GetArgString("role");
        if (role == "4" || string.Equals(role, "broadcaster", StringComparison.OrdinalIgnoreCase))
            return true;

        string userId = GetArgString("userId");
        string userLogin = GetArgString("userName");
        string userDisplay = GetArgString("user");
        string effectiveLogin = !string.IsNullOrEmpty(userLogin) ? userLogin : userDisplay;

        string bcId = GetArgString("broadcastUserId");
        string bcLogin = GetArgString("broadcastUserName");
        string bcDisplay = GetArgString("broadcastUser");

        if (!string.IsNullOrEmpty(userId) && !string.IsNullOrEmpty(bcId))
            return string.Equals(userId, bcId, StringComparison.OrdinalIgnoreCase);

        if (!string.IsNullOrEmpty(effectiveLogin) && !string.IsNullOrEmpty(bcLogin))
            return string.Equals(effectiveLogin, bcLogin, StringComparison.OrdinalIgnoreCase);

        if (!string.IsNullOrEmpty(userDisplay) && !string.IsNullOrEmpty(bcDisplay))
            return string.Equals(userDisplay, bcDisplay, StringComparison.OrdinalIgnoreCase);

        return IsConnectedTwitchBroadcaster(userId, effectiveLogin, userDisplay);
    }

    protected virtual bool IsConnectedTwitchBroadcaster(string userId, string userLogin, string userDisplay)
    {
        try
        {
            string source = GetArgString("commandSource").ToLowerInvariant();
            if (!string.IsNullOrEmpty(source) && source != "twitch" && source != "twitchwhisper" && source != "whisper")
                return false;

            var bc = CPH.TwitchGetBroadcaster();
            if (bc == null) return false;

            if (!string.IsNullOrEmpty(userId) && !string.IsNullOrEmpty(bc.UserId))
                return string.Equals(userId, bc.UserId, StringComparison.OrdinalIgnoreCase);

            if (!string.IsNullOrEmpty(userLogin) && !string.IsNullOrEmpty(bc.UserLogin))
                return string.Equals(userLogin, bc.UserLogin, StringComparison.OrdinalIgnoreCase);

            if (!string.IsNullOrEmpty(userDisplay) && !string.IsNullOrEmpty(bc.UserName))
                return string.Equals(userDisplay, bc.UserName, StringComparison.OrdinalIgnoreCase);
        }
        catch (Exception ex)
        {
            CPH.LogWarn($"{LogTag} TwitchGetBroadcaster fallback failed: {SanitizeLogText(ex.Message)}");
        }
        return false;
    }

    private bool IsCurrentUserMod()
    {
        if (IsArgTrue("isFromSharedChatGuest"))
            return false;

        if (IsArgTrue("isMod") || IsArgTrue("isModerator"))
            return true;

        string role = GetArgString("role");
        return role == "3" ||
               string.Equals(role, "moderator", StringComparison.OrdinalIgnoreCase) ||
               string.Equals(role, "mod", StringComparison.OrdinalIgnoreCase);
    }

    private bool HasBroadcasterPermission(out string userName)
    {
        userName = GetArgString("user");
        if (string.IsNullOrEmpty(userName))
            userName = GetArgString("userName");
        return IsCurrentUserBroadcaster();
    }

    private bool HasAdminPermission(out string userName)
    {
        userName = GetArgString("user");
        if (string.IsNullOrEmpty(userName))
            userName = GetArgString("userName");
        return IsCurrentUserBroadcaster() || IsCurrentUserMod();
    }

    public bool CheckForUpdate()
    {
        try
        {
            EnsurePluginDirectoryAndReadmeLink();
            PluginSettings settings = LoadSettings();
            string lang = GetLanguage();
            if (!IsConfigBoolTrue("excelCheckForUpdates", VarCheckForUpdates, settings.CheckForUpdates))
                return true;

            RunUpdateCheck(lang, isManualCommand: false, channelOverride: null);
        }
        catch (Exception ex)
        {
            CPH.LogError($"{LogTag} Error in CheckForUpdate: {SanitizeLogText(ex.Message)}");
        }
        return true;
    }

    public bool CheckUpdateManual()
    {
        try
        {
            string lang = GetLanguage();
            string rawInput = GetArgString("rawInput");
            string lowerInput = rawInput.ToLowerInvariant();
            string[] tokens = lowerInput.Split(new char[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
            if (tokens.Length > 0 && (tokens[0] == "get" || tokens[0] == "getupdate" || tokens[0] == "download"))
            {
                ParseUpdateDownloadFlags(rawInput, out bool forceDownload, out bool fullImport, out string dlChannel);
                bool allowDowngrade = string.Equals(dlChannel, "stable", StringComparison.OrdinalIgnoreCase);
                HandleGetUpdateCommand(lang, forceDownload, fullImport, dlChannel, allowDowngrade);
                return true;
            }

            if (!HasBroadcasterPermission(out string userName))
            {
                SafeSendMessage(Msg("excelMsgUpdateDenied", lang).Replace("%user%", SanitizeUserName(userName)));
                return true;
            }

            if (IsManualUpdateRateLimited())
            {
                CPH.LogInfo($"{LogTag} Manual update check throttled (cooldown active).");
                return true;
            }

            ParseUpdateDownloadFlags(rawInput, out bool _, out bool _, out string channelOverride);
            SetVar(VarLastManualUpdateIso, GetUtcNow().ToString("o", CultureInfo.InvariantCulture));
            RunUpdateCheck(lang, isManualCommand: true, channelOverride: channelOverride);
        }
        catch (Exception ex)
        {
            CPH.LogError($"{LogTag} Error in CheckUpdateManual: {SanitizeLogText(ex.Message)}");
        }
        return true;
    }

    public bool DownloadUpdate()
    {
        try
        {
            string lang = GetLanguage();
            ParseUpdateDownloadFlags(GetArgString("rawInput"), out bool forceDownload, out bool fullImport, out string channelOverride);
            bool allowDowngrade = string.Equals(channelOverride, "stable", StringComparison.OrdinalIgnoreCase);
            HandleGetUpdateCommand(lang, forceDownload, fullImport, channelOverride, allowDowngrade);
        }
        catch (Exception ex)
        {
            CPH.LogError($"{LogTag} Error in DownloadUpdate: {SanitizeLogText(ex.Message)}");
        }
        return true;
    }

    private string NormalizeUpdateChannel(string raw)
    {
        if (string.IsNullOrWhiteSpace(raw)) return DefaultUpdateChannel;
        string s = raw.Trim().ToLowerInvariant();
        if (s == "stable" || s == "release" || s == "main") return "stable";
        if (s == "dev" || s == "beta") return "dev";
        return DefaultUpdateChannel;
    }

    private string GetEffectiveUpdateChannel(string channelOverride = null)
    {
        if (!string.IsNullOrWhiteSpace(channelOverride))
            return NormalizeUpdateChannel(channelOverride);

        string argChan = GetArgString("excelUpdateChannel");
        if (!string.IsNullOrWhiteSpace(argChan))
            return NormalizeUpdateChannel(argChan);

        PluginSettings settings = LoadSettings();
        if (HasSettingsFile())
            return NormalizeUpdateChannel(settings.UpdateChannel);

        string globalChan = GetGlobalStringRaw(VarUpdateChannel);
        if (!string.IsNullOrWhiteSpace(globalChan))
            return NormalizeUpdateChannel(globalChan);

        return NormalizeUpdateChannel(settings.UpdateChannel);
    }

    private void ParseUpdateDownloadFlags(string rawInput, out bool forceDownload, out bool fullImport, out string channelOverride)
    {
        forceDownload = false;
        fullImport = false;
        channelOverride = null;
        if (string.IsNullOrWhiteSpace(rawInput)) return;

        string[] parts = rawInput.ToLowerInvariant().Split(new char[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
        for (int i = 0; i < parts.Length; i++)
        {
            string p = parts[i];
            if (p == "force") forceDownload = true;
            else if (p == "full" || p == "all" || p == "init" || p == "initial") fullImport = true;
            else if (p == "stable" || p == "dev") channelOverride = p;
        }
    }

    private class UpdateCheckResult
    {
        public bool Success;
        public string Channel = DefaultUpdateChannel;
        public bool UpdateAvailable;
        public string LatestVersion = "";
        public string DisplayVersion = "";
        public string RefForRaw = "";
        public string FolderName = "";
        public string ReleaseUrl = "";
        public string ShortSha = "";
        public string ErrorMessage = "";
    }

    private UpdateCheckResult QueryUpdateInfo(string channelOverride = null)
    {
        string channel = GetEffectiveUpdateChannel(channelOverride);
        var res = new UpdateCheckResult { Channel = channel };

        try
        {
            if (channel == "dev")
            {
                string json = FetchLatestReleaseJson(GitHubDevCommitUrl, UpdateCheckTimeoutMs);
                if (string.IsNullOrEmpty(json))
                {
                    res.ErrorMessage = "Keine Antwort von GitHub (dev-Branch).";
                    return res;
                }

                JObject obj = JObject.Parse(json);
                string fullSha = obj["sha"] != null ? obj["sha"].ToString().Trim() : "";
                if (!IsSafeCommitSha(fullSha))
                {
                    res.ErrorMessage = "Ungültige Commit-SHA vom dev-Branch erhalten: '" + SanitizeLogText(fullSha) + "'.";
                    return res;
                }

                string shortSha = fullSha.Substring(0, 7).ToLowerInvariant();
                string htmlUrl = ValidateReleaseUrl(obj["html_url"] != null ? obj["html_url"].ToString().Trim() : "");
                if (htmlUrl == GitHubReleasesFallbackUrl)
                    htmlUrl = GitHubDevBranchUrl;

                string installedSha = GetGlobalStringRaw(VarInstalledDevSha).Trim().ToLowerInvariant();
                if (installedSha.StartsWith("dev-", StringComparison.Ordinal)) installedSha = installedSha.Substring(4).Trim();
                installedSha = ResolveInstalledDevShaWithFolderFallback(installedSha);
                bool isCurrentlyDev = ScriptVersion.IndexOf("-dev", StringComparison.OrdinalIgnoreCase) >= 0;
                bool updateAvailable = !isCurrentlyDev ||
                                       string.IsNullOrEmpty(installedSha) ||
                                       !string.Equals(installedSha, shortSha, StringComparison.OrdinalIgnoreCase);

                res.Success = true;
                res.UpdateAvailable = updateAvailable;
                res.LatestVersion = "dev-" + shortSha;
                res.DisplayVersion = ScriptVersion + " (" + shortSha + ")";
                res.RefForRaw = fullSha; // Skript und SHA256SUMS aus demselben Commit
                res.FolderName = "dev-" + shortSha;
                res.ShortSha = shortSha;
                res.ReleaseUrl = htmlUrl;

                SetVar(VarScriptVersion, ScriptVersion);
                SetVar(VarLatestDevSha, shortSha);
                SetVar(VarLatestVersion, "dev-" + shortSha);
                SetVar(VarUpdateAvailable, updateAvailable ? "true" : "false");
                SetVar(VarLastUpdateCheckIso, GetUtcNow().ToString("o", CultureInfo.InvariantCulture));
                return res;
            }
            else
            {
                string json = FetchLatestReleaseJson(GitHubLatestReleaseUrl, UpdateCheckTimeoutMs);
                if (string.IsNullOrEmpty(json))
                {
                    res.ErrorMessage = "Keine Antwort von GitHub Releases.";
                    return res;
                }

                JObject obj = JObject.Parse(json);
                string tagName = obj["tag_name"] != null ? obj["tag_name"].ToString().Trim() : "";
                string releaseUrl = ValidateReleaseUrl(obj["html_url"] != null ? obj["html_url"].ToString().Trim() : "");
                string cleanLatest = NormalizeVersionString(tagName);

                if (!IsSafeTagName(tagName) || !IsSafeCleanVersion(cleanLatest))
                {
                    res.ErrorMessage = "Ungültiges tag_name '" + SanitizeLogText(tagName) + "'.";
                    return res;
                }

                bool updateAvailable = IsNewerVersion(ScriptVersion, tagName);

                res.Success = true;
                res.UpdateAvailable = updateAvailable;
                res.LatestVersion = cleanLatest;
                res.DisplayVersion = cleanLatest;
                res.RefForRaw = tagName;
                res.FolderName = cleanLatest;
                res.ReleaseUrl = releaseUrl;

                SetVar(VarScriptVersion, ScriptVersion);
                SetVar(VarLatestVersion, cleanLatest);
                SetVar(VarUpdateAvailable, updateAvailable ? "true" : "false");
                SetVar(VarLastUpdateCheckIso, GetUtcNow().ToString("o", CultureInfo.InvariantCulture));
                return res;
            }
        }
        catch (Exception ex)
        {
            res.ErrorMessage = SanitizeLogText(ex.Message);
            return res;
        }
    }

    private class UpdateDownloadResult
    {
        public bool Success;
        public bool UpToDate;
        public bool CopiedToClipboard;
        public string Channel = DefaultUpdateChannel;
        public string FilePath = "";
        public string DisplayVersion = "";
        public string ReleaseUrl = "";
        public string ErrorMessage = "";
    }

    private UpdateDownloadResult ExecuteUpdateDownload(bool forceDownload, bool fullImport, string channelOverride, bool allowDowngrade)
    {
        var dl = new UpdateDownloadResult();
        UpdateCheckResult info = QueryUpdateInfo(channelOverride);
        dl.Channel = info.Channel;
        if (!info.Success)
        {
            dl.ErrorMessage = info.ErrorMessage;
            return dl;
        }

        dl.DisplayVersion = info.DisplayVersion;
        dl.ReleaseUrl = info.ReleaseUrl;

        if (!info.UpdateAvailable && !forceDownload && !allowDowngrade)
        {
            dl.UpToDate = true;
            return dl;
        }

        if (!StrictUpdateFolderNameRegex.IsMatch(info.FolderName))
        {
            dl.ErrorMessage = "Unsicherer Update-Ordnername.";
            return dl;
        }

        string targetFileKind = fullImport ? "import" : "update";
        string rawUrl = string.Format(CultureInfo.InvariantCulture, GitHubRawFileUrlTemplate, Uri.EscapeDataString(info.RefForRaw), targetFileKind + ".sb");
        string importContent = DownloadImportString(rawUrl, UpdateDownloadTimeoutMs);

        if (string.IsNullOrEmpty(importContent) && !fullImport)
        {
            CPH.LogInfo($"{LogTag} No update.sb found for {SanitizeLogText(info.RefForRaw)}, falling back to full import.sb.");
            targetFileKind = "import";
            rawUrl = string.Format(CultureInfo.InvariantCulture, GitHubRawFileUrlTemplate, Uri.EscapeDataString(info.RefForRaw), "import.sb");
            importContent = DownloadImportString(rawUrl, UpdateDownloadTimeoutMs);
        }

        if (string.IsNullOrEmpty(importContent))
        {
            dl.ErrorMessage = "Download von " + targetFileKind + ".sb fehlgeschlagen.";
            return dl;
        }

        importContent = importContent.Trim();
        if (!ValidateStreamerBotImportPayload(importContent, out string validationError))
        {
            dl.ErrorMessage = "Integritätsprüfung fehlgeschlagen: " + validationError;
            return dl;
        }

        if (RequireSha256Verification)
        {
            string shaFileName = targetFileKind == "update" ? "update.sb" : "import.sb";
            string sumsUrl = string.Format(CultureInfo.InvariantCulture, GitHubRawFileUrlTemplate, Uri.EscapeDataString(info.RefForRaw), Sha256SumsFileName);
            string sumsContent = HttpGetBounded(sumsUrl, "raw.githubusercontent.com", "text/plain", UpdateCheckTimeoutMs, MaxSha256SumsBytes);
            if (!VerifyPayloadSha256(importContent, shaFileName, sumsContent, out string shaError))
            {
                dl.ErrorMessage = "SHA-256-Prüfung fehlgeschlagen: " + shaError;
                return dl;
            }
        }

        EnsurePluginDirectoryAndReadmeLink();

        string updatesBaseDir = Path.GetFullPath(GetUpdateOutputDirectory());
        string versionDir = Path.GetFullPath(GetUpdateVersionDirectory(info.FolderName));
        string updatesBasePrefix = updatesBaseDir.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal)
            ? updatesBaseDir
            : updatesBaseDir + Path.DirectorySeparatorChar;
        if (!versionDir.StartsWith(updatesBasePrefix, StringComparison.OrdinalIgnoreCase))
        {
            dl.ErrorMessage = "Zielordner außerhalb des Update-Verzeichnisses.";
            return dl;
        }

        Directory.CreateDirectory(versionDir);
        string fileName = targetFileKind == "update" ? "update.sb" : "import.sb";
        string filePath = Path.GetFullPath(Path.Combine(versionDir, fileName));

        string expectedPrefix = versionDir.EndsWith(Path.DirectorySeparatorChar.ToString(), StringComparison.Ordinal)
            ? versionDir
            : versionDir + Path.DirectorySeparatorChar;
        if (!filePath.StartsWith(expectedPrefix, StringComparison.OrdinalIgnoreCase))
        {
            dl.ErrorMessage = "Zieldateipfad außerhalb des Versions-Verzeichnisses.";
            return dl;
        }

        File.WriteAllText(filePath, importContent, Encoding.ASCII);

        if (info.Channel == "dev" && info.FolderName.StartsWith("dev-", StringComparison.OrdinalIgnoreCase))
            SetVar(VarInstalledDevSha, info.FolderName.Substring(4));

        dl.CopiedToClipboard = TryCopyToClipboard(importContent);
        dl.FilePath = filePath;
        dl.Success = true;
        CPH.LogInfo($"{LogTag} Downloaded {info.DisplayVersion} {targetFileKind}.sb to '{SanitizeLogText(filePath)}' (clipboard: {dl.CopiedToClipboard}).");
        return dl;
    }

    private void HandleGetUpdateCommand(string lang, bool forceDownload, bool fullImport = false, string channelOverride = null, bool allowDowngrade = false)
    {
        if (!HasBroadcasterPermission(out string userName))
        {
            SafeSendMessage(Msg("excelMsgUpdateDownloadDenied", lang).Replace("%user%", SanitizeUserName(userName)));
            return;
        }

        string displayLatest = ScriptVersion;
        try
        {
            UpdateDownloadResult dl = ExecuteUpdateDownload(forceDownload, fullImport, channelOverride, allowDowngrade);
            if (!string.IsNullOrEmpty(dl.DisplayVersion))
                displayLatest = dl.DisplayVersion;

            if (dl.UpToDate)
            {
                SafeSendMessage(Msg("excelMsgUpdateUpToDate", lang)
                    .Replace("%currentVersion%", ScriptVersion)
                    .Replace("%latestVersion%", displayLatest)
                    .Replace("%url%", dl.ReleaseUrl));
                return;
            }

            if (!dl.Success)
            {
                CPH.LogError($"{LogTag} Update download failed: {SanitizeLogText(dl.ErrorMessage)}");
                SafeSendMessage(Msg("excelMsgUpdateDownloadFailed", lang)
                    .Replace("%latestVersion%", displayLatest)
                    .Replace("%currentVersion%", ScriptVersion));
                return;
            }

            string templateKey = dl.CopiedToClipboard ? "excelMsgUpdateDownloadSuccess" : "excelMsgUpdateDownloadFileOnly";
            string safePath = FormatChatSafePath(dl.FilePath, false);
            string downloadMsg = Msg(templateKey, lang)
                .Replace("%latestVersion%", displayLatest)
                .Replace("%currentVersion%", ScriptVersion)
                .Replace("%url%", dl.ReleaseUrl);
            downloadMsg = FormatTemplateWithFallback(downloadMsg, "%filePath%", safePath, " (" + safePath + ")");
            SafeSendMessage(downloadMsg);
        }
        catch (Exception ex)
        {
            CPH.LogError($"{LogTag} Update download error: {SanitizeLogText(ex.Message)}");
            SafeSendMessage(Msg("excelMsgUpdateDownloadFailed", lang)
                .Replace("%latestVersion%", displayLatest)
                .Replace("%currentVersion%", ScriptVersion));
        }
    }

    private void TryRunScheduledUpdateCheck(string lang)
    {
        try
        {
            PluginSettings settings = LoadSettings();
            if (!IsConfigBoolTrue("excelCheckForUpdates", VarCheckForUpdates, settings.CheckForUpdates))
                return;

            string rawLastCheck = GetGlobalStringRaw(VarLastUpdateCheckIso);
            if (TryParseIsoUtc(rawLastCheck, out DateTime lastCheckUtc))
            {
                if ((GetUtcNow() - lastCheckUtc).TotalHours < UpdateCheckIntervalHours)
                    return;
            }

            RunUpdateCheck(lang, isManualCommand: false, channelOverride: null);
        }
        catch (Exception ex)
        {
            CPH.LogWarn($"{LogTag} Scheduled update check skipped: {SanitizeLogText(ex.Message)}");
        }
    }

    private void RunUpdateCheck(string lang, bool isManualCommand, string channelOverride = null)
    {
        SetVar(VarScriptVersion, ScriptVersion);
        SetVar(VarLastUpdateCheckIso, GetUtcNow().ToString("o", CultureInfo.InvariantCulture));

        try
        {
            UpdateCheckResult info = QueryUpdateInfo(channelOverride);
            if (!info.Success)
            {
                CPH.LogWarn($"{LogTag} Update check failed ({SanitizeLogText(info.ErrorMessage)}). Current: v{ScriptVersion}");
                if (isManualCommand)
                    SafeSendMessage(Msg("excelMsgUpdateCheckFailed", lang).Replace("%currentVersion%", ScriptVersion));
                return;
            }

            if (info.UpdateAvailable)
            {
                CPH.LogWarn($"{LogTag} Update available ({info.Channel})! Current: v{ScriptVersion} -> Latest: v{info.DisplayVersion} | {info.ReleaseUrl}");
                PluginSettings settings = LoadSettings();
                if (isManualCommand || IsConfigBoolTrue("excelUpdateNotifyChat", VarUpdateNotifyChat, settings.UpdateNotifyChat))
                {
                    string updateMsg = Msg("excelMsgUpdateAvailable", lang)
                        .Replace("%currentVersion%", ScriptVersion)
                        .Replace("%latestVersion%", info.DisplayVersion);
                    updateMsg = FormatTemplateWithFallback(updateMsg, "%url%", info.ReleaseUrl, " | " + info.ReleaseUrl);
                    SafeSendMessage(updateMsg);
                }
            }
            else
            {
                CPH.LogInfo($"{LogTag} Up to date ({info.Channel}, v{ScriptVersion}, latest: v{info.DisplayVersion}).");
                if (isManualCommand)
                {
                    SafeSendMessage(Msg("excelMsgUpdateUpToDate", lang)
                        .Replace("%currentVersion%", ScriptVersion)
                        .Replace("%latestVersion%", info.DisplayVersion)
                        .Replace("%url%", info.ReleaseUrl));
                }
            }
        }
        catch (Exception ex)
        {
            CPH.LogWarn($"{LogTag} Update check failed: {SanitizeLogText(ex.Message)}");
            if (isManualCommand)
                SafeSendMessage(Msg("excelMsgUpdateCheckFailed", lang).Replace("%currentVersion%", ScriptVersion));
        }
    }

    protected virtual DateTime GetUtcNow() { return DateTime.UtcNow; }
    protected virtual string FetchLatestReleaseJson(string apiUrl, int timeoutMs)
    {
        return HttpGetBounded(apiUrl, "api.github.com", "application/vnd.github+json", timeoutMs, MaxReleaseJsonBytes);
    }
    protected virtual string DownloadImportString(string rawUrl, int timeoutMs)
    {
        return HttpGetBounded(rawUrl, "raw.githubusercontent.com", "text/plain", timeoutMs, MaxImportDownloadBytes);
    }
    protected virtual string FetchChangelogJson(string apiUrl, int timeoutMs)
    {
        return HttpGetBounded(apiUrl, "api.github.com", "application/vnd.github+json", timeoutMs, MaxChangelogJsonBytes);
    }
    protected virtual string GetBaseDirectory() { return AppDomain.CurrentDomain.BaseDirectory; }
    protected virtual string GetPluginRootDirectory() { return Path.Combine(Path.Combine(GetBaseDirectory(), PluginsRootFolderName), GitHubRepoName); }
    protected virtual string GetUpdateOutputDirectory() { return Path.Combine(GetPluginRootDirectory(), PluginUpdatesFolderName); }
    protected virtual string GetUpdateVersionDirectory(string folderName) { return Path.Combine(GetUpdateOutputDirectory(), folderName); }
    protected virtual string GetDataDirectory() { return Path.Combine(GetPluginRootDirectory(), PluginDataFolderName); }

    private void EnsurePluginDirectoryAndReadmeLink()
    {
        try
        {
            string pluginRoot = Path.GetFullPath(GetPluginRootDirectory());
            Directory.CreateDirectory(pluginRoot);

            string lnkPath = Path.Combine(pluginRoot, PluginReadmeLinkFileName);
            if (File.Exists(lnkPath)) return;

            if (TryCreatePluginReadmeShortcut(pluginRoot, GitHubRepoUrl)) return;

            string urlFallbackPath = Path.Combine(pluginRoot, PluginReadmeUrlFallbackFileName);
            if (!File.Exists(urlFallbackPath))
            {
                string content = "[InternetShortcut]\r\nURL=" + GitHubRepoUrl + "\r\n";
                File.WriteAllText(urlFallbackPath, content, new UTF8Encoding(false));
            }
        }
        catch (Exception ex)
        {
            CPH.LogWarn($"{LogTag} Could not create plugin readme link: {SanitizeLogText(ex.Message)}");
        }
    }

    protected virtual bool TryCreatePluginReadmeShortcut(string pluginRoot, string repoUrl)
    {
        try
        {
            if (string.IsNullOrWhiteSpace(pluginRoot) || string.IsNullOrWhiteSpace(repoUrl)) return false;
            if (!repoUrl.StartsWith("https://github.com/", StringComparison.OrdinalIgnoreCase)) return false;

            string lnkPath = Path.Combine(pluginRoot, PluginReadmeLinkFileName);
            string systemDir = Environment.GetFolderPath(Environment.SpecialFolder.System);
            if (string.IsNullOrEmpty(systemDir)) return false;

            string psPath = Path.Combine(Path.Combine(Path.Combine(systemDir, "WindowsPowerShell"), "v1.0"), "powershell.exe");
            if (!File.Exists(psPath)) return false;

            var startInfo = new ProcessStartInfo
            {
                FileName = psPath,
                Arguments = "-NoProfile -NonInteractive -ExecutionPolicy Bypass -Command \"$w = New-Object -ComObject WScript.Shell; $s = $w.CreateShortcut($env:SBOT_LNK_PATH); $s.TargetPath = Join-Path $env:SystemRoot 'explorer.exe'; $s.Arguments = $env:SBOT_LNK_URL; $s.Description = $env:SBOT_LNK_URL; $s.Save()\"",
                UseShellExecute = false,
                CreateNoWindow = true
            };
            startInfo.EnvironmentVariables["SBOT_LNK_PATH"] = lnkPath;
            startInfo.EnvironmentVariables["SBOT_LNK_URL"] = repoUrl;

            using (var process = Process.Start(startInfo))
            {
                if (process == null) return false;
                if (!process.WaitForExit(3000))
                {
                    try { process.Kill(); } catch { }
                    return false;
                }
                return process.ExitCode == 0 && File.Exists(lnkPath);
            }
        }
        catch { return false; }
    }

    private const string DpapiSecretPrefix = "dpapi:";

    private static bool ResolveProtectedDataTypes(out Type pdType, out Type scopeType)
    {
        pdType = Type.GetType("System.Security.Cryptography.ProtectedData, System.Security, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b03f5f7f11d50a3a", false)
            ?? Type.GetType("System.Security.Cryptography.ProtectedData, System.Security.Cryptography.ProtectedData", false)
            ?? Type.GetType("System.Security.Cryptography.ProtectedData, System.Security", false);
        scopeType = Type.GetType("System.Security.Cryptography.DataProtectionScope, System.Security, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b03f5f7f11d50a3a", false)
            ?? Type.GetType("System.Security.Cryptography.DataProtectionScope, System.Security.Cryptography.ProtectedData", false)
            ?? Type.GetType("System.Security.Cryptography.DataProtectionScope, System.Security", false);
        if (pdType == null || scopeType == null)
        {
            try
            {
                System.Reflection.Assembly asm = System.Reflection.Assembly.Load("System.Security, Version=4.0.0.0, Culture=neutral, PublicKeyToken=b03f5f7f11d50a3a");
                if (asm != null)
                {
                    pdType = asm.GetType("System.Security.Cryptography.ProtectedData", false);
                    scopeType = asm.GetType("System.Security.Cryptography.DataProtectionScope", false);
                }
            }
            catch { }
        }
        return pdType != null && scopeType != null;
    }

    private static bool TryProtectSecretDpapi(string plainText, out string protectedText)
    {
        protectedText = null;
        try
        {
            if (!ResolveProtectedDataTypes(out Type pdType, out Type scopeType))
                return false;

            object currentUserScope = Enum.Parse(scopeType, "CurrentUser");
            var method = pdType.GetMethod("Protect", new Type[] { typeof(byte[]), typeof(byte[]), scopeType });
            if (method == null)
                return false;

            byte[] plainBytes = new UTF8Encoding(false).GetBytes(plainText);
            byte[] cipherBytes = (byte[])method.Invoke(null, new object[] { plainBytes, null, currentUserScope });
            if (cipherBytes == null || cipherBytes.Length == 0)
                return false;

            protectedText = DpapiSecretPrefix + Convert.ToBase64String(cipherBytes);
            return true;
        }
        catch
        {
            return false;
        }
    }

    private static bool TryUnprotectSecretDpapi(string storedText, out string plainText)
    {
        plainText = null;
        try
        {
            if (string.IsNullOrEmpty(storedText) || !storedText.StartsWith(DpapiSecretPrefix, StringComparison.Ordinal))
                return false;

            if (!ResolveProtectedDataTypes(out Type pdType, out Type scopeType))
                return false;

            object currentUserScope = Enum.Parse(scopeType, "CurrentUser");
            var method = pdType.GetMethod("Unprotect", new Type[] { typeof(byte[]), typeof(byte[]), scopeType });
            if (method == null)
                return false;

            byte[] cipherBytes = Convert.FromBase64String(storedText.Substring(DpapiSecretPrefix.Length).Trim());
            byte[] plainBytes = (byte[])method.Invoke(null, new object[] { cipherBytes, null, currentUserScope });
            if (plainBytes == null)
                return false;

            plainText = new UTF8Encoding(false).GetString(plainBytes);
            return true;
        }
        catch
        {
            return false;
        }
    }

    protected string ReadSecretFile(string fileName)
    {
        try
        {
            string safeName = Path.GetFileName(fileName ?? "");
            if (string.IsNullOrEmpty(safeName)) return "";
            string dataDir = GetDataDirectory();
            if (string.IsNullOrEmpty(dataDir)) return "";
            string path = Path.Combine(dataDir, safeName);
            if (!File.Exists(path)) return "";
            string raw = StripControlChars(File.ReadAllText(path, Encoding.UTF8)).Trim();
            if (raw.StartsWith(DpapiSecretPrefix, StringComparison.Ordinal))
            {
                return TryUnprotectSecretDpapi(raw, out string decrypted)
                    ? StripControlChars(decrypted).Trim()
                    : "";
            }
            if (!string.IsNullOrEmpty(raw))
            {
                try { SaveSecretFile(safeName, raw); } catch { }
            }
            return raw;
        }
        catch
        {
            return "";
        }
    }

    protected bool SaveSecretFile(string fileName, string secretValue)
    {
        try
        {
            string safeName = Path.GetFileName(fileName ?? "");
            if (string.IsNullOrEmpty(safeName)) return false;
            string dataDir = GetDataDirectory();
            if (string.IsNullOrEmpty(dataDir)) return false;
            Directory.CreateDirectory(dataDir);
            string path = Path.Combine(dataDir, safeName);
            string cleaned = StripControlChars(secretValue ?? "").Trim();
            if (string.IsNullOrEmpty(cleaned))
            {
                if (File.Exists(path)) File.Delete(path);
                return true;
            }
            if (!TryProtectSecretDpapi(cleaned, out string toWrite) || string.IsNullOrEmpty(toWrite) || !toWrite.StartsWith(DpapiSecretPrefix, StringComparison.Ordinal))
            {
                CPH.LogWarn($"{LogTag} DPAPI nicht verfügbar - Secret wurde NICHT gespeichert (kein Klartext-Fallback).");
                return false;
            }
            string tmpPath = path + ".tmp";
            File.WriteAllText(tmpPath, toWrite, new UTF8Encoding(false));
            if (File.Exists(path))
                File.Replace(tmpPath, path, null);
            else
                File.Move(tmpPath, path);
            return true;
        }
        catch (Exception ex)
        {
            CPH.LogWarn($"{LogTag} Failed to save secret file: {SanitizeLogText(ex.Message)}");
            return false;
        }
    }

    protected virtual string GetOptionalGitHubToken()
    {
        string fileToken = ReadSecretFile(GitHubTokenFileName);
        if (!string.IsNullOrEmpty(fileToken)) return fileToken;

        try
        {
            string envToken = Environment.GetEnvironmentVariable(GitHubTokenEnvVar);
            string cleaned = StripControlChars(envToken).Trim();
            if (!string.IsNullOrEmpty(cleaned)) return cleaned;
        }
        catch { }

        return "";
    }

    private string FormatChatSafePath(string fullPath, bool isDirectory)
    {
        if (string.IsNullOrWhiteSpace(fullPath)) return isDirectory ? ".\\" : "";
        try
        {
            string normalizedTarget = Path.GetFullPath(fullPath).TrimEnd('\\', '/');
            string baseDirRaw = GetBaseDirectory();
            if (!string.IsNullOrWhiteSpace(baseDirRaw))
            {
                string baseDir = Path.GetFullPath(baseDirRaw).TrimEnd('\\', '/');
                string basePrefix = baseDir + Path.DirectorySeparatorChar;
                if (normalizedTarget.StartsWith(basePrefix, StringComparison.OrdinalIgnoreCase))
                {
                    string rel = normalizedTarget.Substring(basePrefix.Length).Replace('/', '\\').Trim('\\');
                    string baseFolderName = Path.GetFileName(baseDir);
                    string combined = !string.IsNullOrEmpty(baseFolderName) ? ".\\" + baseFolderName + "\\" + rel : ".\\" + rel;
                    return isDirectory ? combined + "\\" : combined;
                }
            }
            string fileName = Path.GetFileName(normalizedTarget);
            return !string.IsNullOrEmpty(fileName) ? ".\\" + fileName : ".\\";
        }
        catch { return isDirectory ? ".\\" + PluginsRootFolderName + "\\" + GitHubRepoName + "\\" : "update.sb"; }
    }

    protected virtual bool TryCopyToClipboard(string text)
    {
        if (string.IsNullOrEmpty(text)) return false;
        try
        {
            string systemDir = Environment.GetFolderPath(Environment.SpecialFolder.System);
            string clipPath = !string.IsNullOrEmpty(systemDir) ? Path.Combine(systemDir, "clip.exe") : "clip.exe";
            if (!File.Exists(clipPath)) return false;

            var startInfo = new ProcessStartInfo
            {
                FileName = clipPath,
                UseShellExecute = false,
                RedirectStandardInput = true,
                CreateNoWindow = true
            };
            using (var process = Process.Start(startInfo))
            {
                if (process == null) return false;
                using (StreamWriter writer = process.StandardInput) { writer.Write(text); }
                if (!process.WaitForExit(3000))
                {
                    try { process.Kill(); } catch { }
                    return false;
                }
                return process.ExitCode == 0;
            }
        }
        catch { return false; }
    }

    private string HttpGetBounded(string url, string expectedHost, string acceptHeader, int timeoutMs, int maxBytes)
    {
        try
        {
            if (!Uri.TryCreate(url, UriKind.Absolute, out Uri parsedUri) ||
                !string.Equals(parsedUri.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase) ||
                !string.Equals(parsedUri.Host, expectedHost, StringComparison.OrdinalIgnoreCase))
            {
                CPH.LogError($"{LogTag} Blocked unexpected URL/host: '{SanitizeLogText(url)}'");
                return null;
            }

            try { ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12; } catch { }

            var request = (HttpWebRequest)WebRequest.Create(parsedUri);
            request.Method = "GET";
            if (!string.IsNullOrEmpty(acceptHeader)) request.Accept = acceptHeader;
            request.UserAgent = "Streamer.bot-" + GitHubRepoName + "/" + ScriptVersion;
            request.Timeout = timeoutMs;
            request.ReadWriteTimeout = timeoutMs;

            if (string.Equals(parsedUri.Host, "api.github.com", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(parsedUri.Host, "raw.githubusercontent.com", StringComparison.OrdinalIgnoreCase))
            {
                string token = GetOptionalGitHubToken();
                if (!string.IsNullOrEmpty(token))
                    request.Headers["Authorization"] = "Bearer " + token;
            }

            using (var response = (HttpWebResponse)request.GetResponse())
            {
                Uri finalUri = response.ResponseUri;
                if (finalUri == null ||
                    !string.Equals(finalUri.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase) ||
                    (!string.Equals(finalUri.Host, expectedHost, StringComparison.OrdinalIgnoreCase) &&
                     !finalUri.Host.EndsWith(".githubusercontent.com", StringComparison.OrdinalIgnoreCase)))
                {
                    CPH.LogError($"{LogTag} Blocked unexpected HTTP redirect target.");
                    return null;
                }

                using (var responseStream = response.GetResponseStream())
                {
                    return responseStream == null ? "" : ReadStreamBoundedUtf8(responseStream, maxBytes);
                }
            }
        }
        catch (Exception ex)
        {
            CPH.LogWarn($"{LogTag} HTTP GET failed for '{expectedHost}': {SanitizeLogText(ex.Message)}");
            return null;
        }
    }

    private string ReadStreamBoundedUtf8(Stream stream, int maxBytes)
    {
        using (var ms = new MemoryStream())
        {
            byte[] buffer = new byte[8192];
            int totalRead = 0;
            int read;
            while ((read = stream.Read(buffer, 0, buffer.Length)) > 0)
            {
                totalRead += read;
                if (totalRead > maxBytes)
                    throw new InvalidOperationException("HTTP response exceeded maximum allowed size.");
                ms.Write(buffer, 0, read);
            }
            return Encoding.UTF8.GetString(ms.ToArray());
        }
    }

    private bool VerifyPayloadSha256(string payloadText, string expectedFileName, string sha256SumsContent, out string error)
    {
        error = null;
        if (string.IsNullOrWhiteSpace(sha256SumsContent))
        {
            error = "SHA256SUMS fehlt oder konnte nicht geladen werden.";
            return false;
        }

        string expectedHash = null;
        string[] lines = sha256SumsContent.Split(new char[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
        for (int i = 0; i < lines.Length; i++)
        {
            string line = lines[i].Trim();
            if (line.Length == 0 || line.StartsWith("#", StringComparison.Ordinal))
                continue;

            int sep = line.IndexOfAny(new char[] { ' ', '\t' });
            if (sep <= 0)
                continue;

            string hashPart = line.Substring(0, sep).Trim().ToLowerInvariant();
            string namePart = line.Substring(sep).Trim().TrimStart('*');
            if (string.Equals(Path.GetFileName(namePart), expectedFileName, StringComparison.OrdinalIgnoreCase) &&
                hashPart.Length == 64)
            {
                expectedHash = hashPart;
                break;
            }
        }

        if (string.IsNullOrEmpty(expectedHash))
        {
            error = "Kein SHA-256-Eintrag für '" + expectedFileName + "' in SHA256SUMS gefunden.";
            return false;
        }

        using (var sha = SHA256.Create())
        {
            Func<string, string> computeHex = delegate (string txt)
            {
                byte[] h = sha.ComputeHash(new UTF8Encoding(false).GetBytes(txt ?? ""));
                var hex = new StringBuilder(64);
                for (int i = 0; i < h.Length; i++)
                    hex.Append(h[i].ToString("x2", CultureInfo.InvariantCulture));
                return hex.ToString();
            };
            string rawPayload = payloadText ?? "";
            string actualHash = computeHex(rawPayload);
            bool matched = string.Equals(actualHash, expectedHash, StringComparison.OrdinalIgnoreCase);
            if (!matched && !rawPayload.EndsWith("\n", StringComparison.Ordinal))
                matched = string.Equals(computeHex(rawPayload + "\n"), expectedHash, StringComparison.OrdinalIgnoreCase);
            if (!matched)
            {
                string trimmedPayload = rawPayload.Trim();
                if (trimmedPayload.Length != rawPayload.Length)
                    matched = string.Equals(computeHex(trimmedPayload), expectedHash, StringComparison.OrdinalIgnoreCase);
            }

            if (!matched)
            {
                error = "Hash-Abweichung für '" + expectedFileName + "' (erwartet: " + expectedHash.Substring(0, 12) + "..., erhalten: " + actualHash.Substring(0, 12) + "...).";
                return false;
            }
        }
        return true;
    }

    private bool ValidateStreamerBotImportPayload(string importContent, out string error)
    {
        error = null;
        if (string.IsNullOrEmpty(importContent) || !importContent.StartsWith("U0JBRR", StringComparison.Ordinal))
        {
            error = "Missing Streamer.bot SBAE header.";
            return false;
        }
        if (importContent.Length > MaxImportDownloadBytes)
        {
            error = "Import string exceeds maximum allowed length.";
            return false;
        }
        try
        {
            byte[] rawBytes = Convert.FromBase64String(importContent);
            if (rawBytes.Length < 14 ||
                rawBytes[0] != (byte)'S' || rawBytes[1] != (byte)'B' ||
                rawBytes[2] != (byte)'A' || rawBytes[3] != (byte)'E' ||
                rawBytes[4] != 0x1F || rawBytes[5] != 0x8B)
            {
                error = "Invalid SBAE/GZip binary header.";
                return false;
            }
            string jsonText;
            using (var inputMs = new MemoryStream(rawBytes, 4, rawBytes.Length - 4))
            using (var gzip = new GZipStream(inputMs, CompressionMode.Decompress))
            {
                jsonText = ReadStreamBoundedUtf8(gzip, MaxImportDecompressedBytes);
            }
            JObject parsed = JObject.Parse(jsonText);
            if (parsed["version"] == null || parsed["meta"] == null || parsed["data"] == null)
            {
                error = "Decompressed JSON missing required 'version', 'meta', or 'data' fields.";
                return false;
            }
            return true;
        }
        catch (Exception ex)
        {
            error = ex.Message;
            return false;
        }
    }

    private string ValidateReleaseUrl(string rawUrl)
    {
        if (!string.IsNullOrEmpty(rawUrl) &&
            rawUrl.StartsWith(GitHubReleaseUrlPrefix, StringComparison.OrdinalIgnoreCase) &&
            Uri.TryCreate(rawUrl, UriKind.Absolute, out Uri uri) &&
            string.Equals(uri.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase))
        {
            return rawUrl;
        }
        return GitHubReleasesFallbackUrl;
    }

    private bool IsSafeTagName(string tagName) =>
        !string.IsNullOrEmpty(tagName) && tagName.Length <= 32 && StrictTagNameRegex.IsMatch(tagName);

    private bool IsSafeCleanVersion(string cleanVersion) =>
        !string.IsNullOrEmpty(cleanVersion) && cleanVersion.Length <= 24 && StrictCleanVersionRegex.IsMatch(cleanVersion);

    private bool IsSafeCommitSha(string sha) =>
        !string.IsNullOrEmpty(sha) && sha.Length <= 64 && StrictCommitShaRegex.IsMatch(sha);

    private bool IsManualUpdateRateLimited()
    {
        string raw = GetGlobalStringRaw(VarLastManualUpdateIso);
        if (TryParseIsoUtc(raw, out DateTime lastUtc))
        {
            double delta = (GetUtcNow() - lastUtc).TotalSeconds;
            return delta >= 0 && delta < ManualUpdateCooldownSeconds;
        }
        return false;
    }

    private string NormalizeVersionString(string raw)
    {
        if (string.IsNullOrEmpty(raw)) return "";
        string s = raw.Trim();
        if (s.StartsWith("v", StringComparison.OrdinalIgnoreCase)) s = s.Substring(1);
        int idx = s.IndexOfAny(new char[] { '-', '+' });
        if (idx >= 0) s = s.Substring(0, idx);
        return s.Trim();
    }

    private bool IsNewerVersion(string currentRaw, string latestRaw)
    {
        if (!Version.TryParse(NormalizeVersionString(currentRaw), out Version cur) ||
            !Version.TryParse(NormalizeVersionString(latestRaw), out Version lat))
        {
            return false;
        }
        if (lat > cur) return true;
        if (lat == cur)
        {
            bool currentIsPre = !string.IsNullOrEmpty(currentRaw) && currentRaw.IndexOf("-", StringComparison.Ordinal) >= 0;
            bool latestIsPre = !string.IsNullOrEmpty(latestRaw) && latestRaw.IndexOf("-", StringComparison.Ordinal) >= 0;
            if (currentIsPre && !latestIsPre) return true;
        }
        return false;
    }

    private void SafeSendMessage(string message)
    {
        if (string.IsNullOrEmpty(message)) return;
        string sanitized = StripControlChars(message).Trim();
        if (string.IsNullOrEmpty(sanitized)) return;
        if (sanitized.StartsWith("/", StringComparison.Ordinal) || sanitized.StartsWith(".", StringComparison.Ordinal))
            sanitized = LogTag + " " + sanitized;
        if (sanitized.Length > MaxChatMessageLength)
            sanitized = sanitized.Substring(0, MaxChatMessageLength);
        try { CPH.SendMessage(sanitized, true); }
        catch (Exception ex) { CPH.LogWarn($"{LogTag} SendMessage failed: {SanitizeLogText(ex.Message)}"); }
    }

    // -------------------------------------------------------------------------
    // ARG, GLOBAL VAR & SANITIZATION HELPERS
    // -------------------------------------------------------------------------
    private string GetArgString(string key)
    {
        if (CPH.TryGetArg(key, out object raw) && raw != null)
            return StripControlChars(raw.ToString()).Trim();
        return "";
    }

    private string GetArgStringRaw(string key)
    {
        if (CPH.TryGetArg(key, out object raw) && raw != null)
            return raw.ToString();
        return "";
    }

    private bool IsArgTrue(string key)
    {
        if (CPH.TryGetArg(key, out object raw) && raw != null)
            return ParseBoolLoose(raw.ToString(), false);
        return false;
    }

    private bool IsConfigBoolTrue(string argKey, string globalKey, bool defaultVal)
    {
        string argVal = GetArgString(argKey);
        if (!string.IsNullOrEmpty(argVal)) return ParseBoolLoose(argVal, defaultVal);
        if (HasSettingsFile()) return defaultVal;
        string globalVal = GetGlobalStringRaw(globalKey);
        if (!string.IsNullOrEmpty(globalVal)) return ParseBoolLoose(globalVal, defaultVal);
        return defaultVal;
    }

    private static bool ParseBoolLoose(string raw, bool defaultVal)
    {
        if (string.IsNullOrWhiteSpace(raw)) return defaultVal;
        string s = raw.Trim().ToLowerInvariant();
        if (s == "true" || s == "1" || s == "yes" || s == "on" || s == "ja") return true;
        if (s == "false" || s == "0" || s == "no" || s == "off" || s == "nein") return false;
        return defaultVal;
    }

    private void SetVar(string key, string value)
    {
        try
        {
            string next = value ?? "";
            object current = CPH.GetGlobalVar<object>(key, true);
            if (current != null && string.Equals(current.ToString(), next, StringComparison.Ordinal))
                return;
            CPH.SetGlobalVar(key, next, true);
        }
        catch { }
    }

    private string GetGlobalStringRaw(string key)
    {
        try
        {
            object raw = CPH.GetGlobalVar<object>(key, true);
            return raw != null ? StripControlChars(raw.ToString()).Trim() : "";
        }
        catch { return ""; }
    }

    private string GetGlobalStringPreserveSpaces(string key)
    {
        try
        {
            object raw = CPH.GetGlobalVar<object>(key, true);
            return raw != null ? raw.ToString() : "";
        }
        catch { return ""; }
    }

    private static bool TryParseIsoUtc(string raw, out DateTime dtUtc)
    {
        dtUtc = DateTime.MinValue;
        if (string.IsNullOrWhiteSpace(raw)) return false;
        return DateTime.TryParse(raw.Trim(), CultureInfo.InvariantCulture, DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out dtUtc);
    }

    private static string StripControlChars(string input)
    {
        if (string.IsNullOrEmpty(input)) return "";
        StringBuilder sb = new StringBuilder(input.Length);
        for (int i = 0; i < input.Length; i++)
        {
            char c = input[i];
            if (!char.IsControl(c)) sb.Append(c);
        }
        return sb.ToString();
    }

    private static string SanitizeLogText(string input)
    {
        if (string.IsNullOrEmpty(input)) return "";
        return StripControlChars(input).Replace("\r", " ").Replace("\n", " ").Trim();
    }

    private static string SanitizeUserName(string user)
    {
        string clean = StripControlChars(user ?? "").Trim();
        return string.IsNullOrEmpty(clean) ? "User" : clean;
    }

    // =========================================================================
    // 07 - NATIVE WPF + XAML DARK-MODE SETTINGS GUI (6 TABS)
    // =========================================================================
    public bool OpenSettingsGui()
    {
        try
        {
            EnsurePluginDirectoryAndReadmeLink();
            LoadSettings();

            lock (UiLock)
            {
                if (ActiveSettingsWindow != null)
                {
                    try
                    {
                        ActiveSettingsWindow.Dispatcher.Invoke((Action)delegate
                        {
                            if (ActiveSettingsWindow.WindowState == WindowState.Minimized)
                                ActiveSettingsWindow.WindowState = WindowState.Normal;
                            ActiveSettingsWindow.Activate();
                            ActiveSettingsWindow.Topmost = true;
                            ActiveSettingsWindow.Topmost = false;
                        });
                        return true;
                    }
                    catch
                    {
                        ActiveSettingsWindow = null;
                    }
                }
            }

            var uiThread = new Thread(RunSettingsGuiThread);
            uiThread.SetApartmentState(ApartmentState.STA);
            uiThread.IsBackground = true;
            uiThread.Start();
        }
        catch (Exception ex)
        {
            CPH.LogError($"{LogTag} Error opening Settings GUI: {SanitizeLogText(ex.Message)}");
        }
        return true;
    }

    private class ChangelogEntry
    {
        public string Badge { get; set; }
        public string RefCode { get; set; }
        public string DateText { get; set; }
        public string Title { get; set; }
        public string Details { get; set; }
        public string Url { get; set; }
    }

    private string FormatIsoLocalShort(string rawIso)
    {
        if (TryParseIsoUtc(rawIso, out DateTime dt))
            return dt.ToLocalTime().ToString("dd.MM.yyyy HH:mm", CultureInfo.InvariantCulture);
        return !string.IsNullOrEmpty(rawIso) && rawIso.Length >= 10 ? rawIso.Substring(0, 10) : "";
    }

    private List<ChangelogEntry> FetchRepositoryChangelog(string mode, bool forceRefresh, out string errorMsg)
    {
        errorMsg = "";
        bool isDev = !string.Equals(mode, "stable", StringComparison.OrdinalIgnoreCase);
        string cacheKey = isDev ? "dev" : "stable";

        lock (StateLock)
        {
            if (!forceRefresh && ChangelogCache.TryGetValue(cacheKey, out List<ChangelogEntry> cached) && cached != null)
                return cached;
        }

        var items = new List<ChangelogEntry>();
        string apiUrl = isDev ? GitHubDevCommitsListUrl : GitHubReleasesListUrl;

        try
        {
            string json = FetchChangelogJson(apiUrl, UpdateDownloadTimeoutMs);
            if (string.IsNullOrEmpty(json))
            {
                errorMsg = "Keine Antwort von GitHub.";
                return items;
            }

            JArray arr = JArray.Parse(json);
            for (int i = 0; i < arr.Count; i++)
            {
                JObject obj = arr[i] as JObject;
                if (obj == null) continue;

                if (isDev)
                {
                    string sha = (obj["sha"] != null ? obj["sha"].ToString() : "").Trim();
                    string shortSha = sha.Length >= 7 ? sha.Substring(0, 7) : sha;
                    string htmlUrl = ValidateReleaseUrl(obj["html_url"] != null ? obj["html_url"].ToString().Trim() : "");
                    if (htmlUrl == GitHubReleasesFallbackUrl)
                        htmlUrl = GitHubDevCommitsWebUrl;

                    JObject commitObj = obj["commit"] as JObject;
                    string rawMsg = commitObj != null && commitObj["message"] != null ? commitObj["message"].ToString() : "";
                    string dateRaw = "";
                    if (commitObj != null)
                    {
                        JObject authorObj = commitObj["author"] as JObject;
                        if (authorObj != null && authorObj["date"] != null)
                            dateRaw = authorObj["date"].ToString();
                    }

                    string[] lines = rawMsg.Replace("\r\n", "\n").Split('\n');
                    string title = lines.Length > 0 ? lines[0].Trim() : "(ohne Nachricht)";
                    StringBuilder detailSb = new StringBuilder();
                    for (int l = 1; l < lines.Length; l++)
                    {
                        string ln = lines[l].Trim();
                        if (ln.Length == 0) continue;
                        if (detailSb.Length > 0) detailSb.Append("\n");
                        detailSb.Append(ln);
                        if (detailSb.Length >= 280) break;
                    }

                    string badge = "CHORE";
                    string lowerTitle = title.ToLowerInvariant();
                    if (lowerTitle.StartsWith("fix", StringComparison.Ordinal) || lowerTitle.IndexOf("bugfix", StringComparison.Ordinal) >= 0) badge = "FIX";
                    else if (lowerTitle.StartsWith("feat", StringComparison.Ordinal) || lowerTitle.StartsWith("add ", StringComparison.Ordinal)) badge = "FEAT";
                    else if (lowerTitle.StartsWith("refactor", StringComparison.Ordinal) || lowerTitle.StartsWith("perf", StringComparison.Ordinal) || lowerTitle.StartsWith("improve", StringComparison.Ordinal)) badge = "IMPROVE";
                    else if (lowerTitle.StartsWith("docs", StringComparison.Ordinal)) badge = "DOCS";
                    else if (lowerTitle.StartsWith("release", StringComparison.Ordinal)) badge = "RELEASE";

                    items.Add(new ChangelogEntry
                    {
                        Badge = badge,
                        RefCode = shortSha,
                        DateText = FormatIsoLocalShort(dateRaw),
                        Title = title,
                        Details = detailSb.ToString(),
                        Url = htmlUrl
                    });
                }
                else
                {
                    bool isDraft = obj["draft"] != null && obj["draft"].Value<bool>();
                    if (isDraft) continue;

                    string tag = (obj["tag_name"] != null ? obj["tag_name"].ToString() : "").Trim();
                    string name = (obj["name"] != null ? obj["name"].ToString() : "").Trim();
                    if (string.IsNullOrEmpty(name)) name = tag;
                    string published = obj["published_at"] != null ? obj["published_at"].ToString() : "";
                    string body = (obj["body"] != null ? obj["body"].ToString() : "").Replace("\r\n", "\n").Trim();
                    if (body.Length > 420) body = body.Substring(0, 417).TrimEnd() + "...";
                    string htmlUrl = ValidateReleaseUrl(obj["html_url"] != null ? obj["html_url"].ToString() : "");
                    if (htmlUrl == GitHubReleasesFallbackUrl)
                        htmlUrl = GitHubReleasesWebUrl;

                    items.Add(new ChangelogEntry
                    {
                        Badge = "RELEASE",
                        RefCode = tag,
                        DateText = FormatIsoLocalShort(published),
                        Title = name,
                        Details = body,
                        Url = htmlUrl
                    });
                }
            }

            lock (StateLock) { ChangelogCache[cacheKey] = items; }
        }
        catch (Exception ex)
        {
            errorMsg = SanitizeLogText(ex.Message);
        }

        return items;
    }

    [DllImport("dwmapi.dll", PreserveSig = true)]
    private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

    private static void TryEnableDarkTitleBar(IntPtr handle)
    {
        try
        {
            if (handle == IntPtr.Zero) return;
            int useDark = 1;
            if (DwmSetWindowAttribute(handle, 20, ref useDark, sizeof(int)) != 0)
                DwmSetWindowAttribute(handle, 19, ref useDark, sizeof(int));
        }
        catch { }
    }

    private ImageSource CreatePluginWindowIcon()
    {
        try
        {
            var visual = new DrawingVisual();
            using (DrawingContext dc = visual.RenderOpen())
            {
                // Dark rounded sheet tile with Excel green border & purple key accent
                var bodyBrush = new SolidColorBrush(Color.FromRgb(22, 34, 28));
                var greenPen = new Pen(new SolidColorBrush(Color.FromRgb(34, 197, 94)), 2.2);
                dc.DrawRoundedRectangle(bodyBrush, greenPen, new Rect(2, 2, 28, 28), 5, 5);

                // Grid lines
                var gridPen = new Pen(new SolidColorBrush(Color.FromRgb(74, 222, 128)), 1.2);
                dc.DrawLine(gridPen, new Point(6, 12), new Point(26, 12));
                dc.DrawLine(gridPen, new Point(6, 19), new Point(26, 19));
                dc.DrawLine(gridPen, new Point(14, 6), new Point(14, 26));

                // Purple key badge bottom-right
                dc.DrawEllipse(new SolidColorBrush(Color.FromRgb(145, 70, 255)), new Pen(Brushes.White, 1.0), new Point(22, 22), 5.5, 5.5);
            }

            var bmp = new RenderTargetBitmap(32, 32, 96, 96, PixelFormats.Pbgra32);
            bmp.Render(visual);
            bmp.Freeze();
            return bmp;
        }
        catch { return null; }
    }

    private void OpenDirectoryInExplorer(string dirPath)
    {
        try
        {
            if (string.IsNullOrWhiteSpace(dirPath)) return;
            Directory.CreateDirectory(dirPath);
            Process.Start(new ProcessStartInfo { FileName = dirPath, UseShellExecute = true });
        }
        catch (Exception ex)
        {
            CPH.LogWarn($"{LogTag} Could not open directory: {SanitizeLogText(ex.Message)}");
        }
    }

    private void RunSettingsGuiThread()
    {
        try
        {
            Window win = BuildSettingsWindow();
            lock (UiLock) { ActiveSettingsWindow = win; }

            win.Closed += delegate
            {
                lock (UiLock)
                {
                    if (ActiveSettingsWindow == win)
                        ActiveSettingsWindow = null;
                }
                Dispatcher.CurrentDispatcher.InvokeShutdown();
            };

            win.Show();
            Dispatcher.Run();
        }
        catch (Exception ex)
        {
            CPH.LogError($"{LogTag} WPF Settings GUI error: {SanitizeLogText(ex.Message)}");
        }
    }

    private class PluginVarDescriptor
    {
        public string Key { get; set; }
        public string Category { get; set; }
        public string Type { get; set; }
        public string DefaultValue { get; set; }
        public string Description { get; set; }
        public bool Persisted { get; set; }

        public PluginVarDescriptor(string key, string category, string type, string defaultValue, string description, bool persisted = true)
        {
            Key = key;
            Category = category;
            Type = type;
            DefaultValue = defaultValue;
            Description = description;
            Persisted = persisted;
        }
    }

    private PluginVarDescriptor[] GetKnownPluginVariables()
    {
        return new PluginVarDescriptor[]
        {
            new PluginVarDescriptor(VarExcelFilePath, "Excel & Keys", "string", "", "Konfigurierter Pfad zur .xlsx-Datei"),
            new PluginVarDescriptor(VarExcelSheetName, "Excel & Keys", "string", "Tabelle1", "Aktives Tabellenblatt"),
            new PluginVarDescriptor(VarSelectionMode, "Excel & Keys", "string", "auto_match_random", "Auswahlmodus (auto_match_random / auto_match_fifo / winner_pick_number)"),
            new PluginVarDescriptor(VarAvailableKeysCount, "Live-Status", "string", "0", "Anzahl aktuell freier Keys (1 bis N)"),
            new PluginVarDescriptor(VarUsedKeysCount, "Live-Status", "string", "0", "Anzahl bereits vergebener Keys"),
            new PluginVarDescriptor(VarPendingWritesCount, "Live-Status", "string", "0", "Anzahl ausstehender Excel-Schreibvorgänge"),
            new PluginVarDescriptor(VarNextPrize, "Giveaway", "string", "", "Zuletzt per PrepareNextPrize gezogener Spielname"),
            new PluginVarDescriptor(VarLastWinner, "Giveaway", "string", "", "Letzter Gewinner mit ausgegebenem Key"),
            new PluginVarDescriptor(VarLastGame, "Giveaway", "string", "", "Zuletzt ausgegebenes Spiel"),
            new PluginVarDescriptor(VarPickActive, "Giveaway", "string", "false", "Number-Pick-Runde aktiv (true / false)"),
            new PluginVarDescriptor(VarPickWinner, "Giveaway", "string", "", "Aktueller Gewinner der Number-Pick-Runde"),
            new PluginVarDescriptor(VarPickMax, "Giveaway", "string", "0", "Obergrenze N der aktiven Number-Pick-Runde"),
            new PluginVarDescriptor(VarLanguage, "Konfiguration", "string", "de", "Gespeicherte Sprache"),
            new PluginVarDescriptor(VarCheckForUpdates, "Updater & System", "bool", "true", "Automatische Update-Prüfung aktiv"),
            new PluginVarDescriptor(VarUpdateNotifyChat, "Updater & System", "bool", "true", "Update-Benachrichtigung im Chat"),
            new PluginVarDescriptor(VarUpdateChannel, "Updater & System", "string", DefaultUpdateChannel, "Aktiver Update-Kanal (stable / dev)"),
            new PluginVarDescriptor(VarScriptVersion, "Updater & System", "string", ScriptVersion, "Installierte Script-Version"),
            new PluginVarDescriptor(VarLatestVersion, "Updater & System", "string", "", "Zuletzt ermittelte Zielversion auf GitHub"),
            new PluginVarDescriptor(VarUpdateAvailable, "Updater & System", "string", "false", "Update verfügbar (true / false)"),
            new PluginVarDescriptor(VarLastUpdateCheckIso, "Updater & System", "string", "", "Zeitpunkt der letzten Update-Prüfung (ISO-8601 UTC)"),
            new PluginVarDescriptor(VarLastManualUpdateIso, "Updater & System", "string", "", "Zeitpunkt der letzten manuellen Update-Prüfung"),
            new PluginVarDescriptor(VarInstalledDevSha, "Updater & System", "string", "", "Installierter Dev-Commit-SHA"),
            new PluginVarDescriptor(VarLatestDevSha, "Updater & System", "string", "", "Aktuellster Dev-Commit-SHA auf GitHub")
        };
    }

    private string ReadLivePluginVariable(string key, string type, bool persisted)
    {
        if (string.IsNullOrWhiteSpace(key)) return "";
        try
        {
            if (string.Equals(type, "int", StringComparison.OrdinalIgnoreCase))
                return CPH.GetGlobalVar<int>(key, persisted).ToString(CultureInfo.InvariantCulture);
            if (string.Equals(type, "long", StringComparison.OrdinalIgnoreCase))
                return CPH.GetGlobalVar<long>(key, persisted).ToString(CultureInfo.InvariantCulture);
            if (string.Equals(type, "bool", StringComparison.OrdinalIgnoreCase))
                return CPH.GetGlobalVar<bool>(key, persisted) ? "true" : "false";
            object rawObj = CPH.GetGlobalVar<object>(key, persisted);
            return rawObj != null ? rawObj.ToString() : "";
        }
        catch { return ""; }
    }

    private bool WriteLivePluginVariable(string key, string type, string rawValue, bool persisted, out string error)
    {
        error = "";
        if (string.IsNullOrWhiteSpace(key))
        {
            error = "Variablenname darf nicht leer sein.";
            return false;
        }
        string cleanKey = key.Trim();
        try
        {
            if (string.Equals(type, "int", StringComparison.OrdinalIgnoreCase))
            {
                int parsedInt;
                if (!int.TryParse((rawValue ?? "").Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out parsedInt))
                {
                    error = "Ungültige Ganzzahl für '" + cleanKey + "'.";
                    return false;
                }
                CPH.SetGlobalVar(cleanKey, parsedInt, persisted);
                return true;
            }
            if (string.Equals(type, "long", StringComparison.OrdinalIgnoreCase))
            {
                long parsedLong;
                if (!long.TryParse((rawValue ?? "").Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out parsedLong))
                {
                    error = "Ungültige Ganzzahl (long) für '" + cleanKey + "'.";
                    return false;
                }
                CPH.SetGlobalVar(cleanKey, parsedLong, persisted);
                return true;
            }
            if (string.Equals(type, "bool", StringComparison.OrdinalIgnoreCase))
            {
                bool parsedBool = ParseBoolLoose(rawValue, false);
                CPH.SetGlobalVar(cleanKey, parsedBool, persisted);
                return true;
            }
            CPH.SetGlobalVar(cleanKey, rawValue ?? "", persisted);
            return true;
        }
        catch (Exception ex)
        {
            error = SanitizeLogText(ex.Message);
            return false;
        }
    }

    protected virtual string BuildSettingsXaml()
    {
        return @"<Window
  xmlns=""http://schemas.microsoft.com/winfx/2006/xaml/presentation""
  xmlns:x=""http://schemas.microsoft.com/winfx/2006/xaml""
  Title=""Excel Key Manager Settings""
  Width=""1040"" Height=""740"" MinWidth=""880"" MinHeight=""640""
  WindowStartupLocation=""CenterScreen""
  Background=""#1C1C23"" Foreground=""#F0F0F8"" FontFamily=""Segoe UI"" FontSize=""13""
  UseLayoutRounding=""True"" SnapsToDevicePixels=""True"">

  <Window.Resources>
    <SolidColorBrush x:Key=""BgWindow"" Color=""#1C1C23""/>
    <SolidColorBrush x:Key=""BgBar"" Color=""#16161C""/>
    <SolidColorBrush x:Key=""BgNav"" Color=""#191920""/>
    <SolidColorBrush x:Key=""BgCard"" Color=""#23232D""/>
    <SolidColorBrush x:Key=""BgInput"" Color=""#17171E""/>
    <SolidColorBrush x:Key=""BorderSubtle"" Color=""#323242""/>
    <SolidColorBrush x:Key=""BorderInput"" Color=""#3A3A4C""/>
    <SolidColorBrush x:Key=""AccentPurple"" Color=""#9146FF""/>
    <SolidColorBrush x:Key=""AccentPurpleHover"" Color=""#A970FF""/>
    <SolidColorBrush x:Key=""TextPrimary"" Color=""#F0F0F8""/>
    <SolidColorBrush x:Key=""TextMuted"" Color=""#9A9AB0""/>

    <Style x:Key=""CardStyle"" TargetType=""Border"">
      <Setter Property=""Background"" Value=""{StaticResource BgCard}""/>
      <Setter Property=""BorderBrush"" Value=""{StaticResource BorderSubtle}""/>
      <Setter Property=""BorderThickness"" Value=""1""/>
      <Setter Property=""CornerRadius"" Value=""8""/>
      <Setter Property=""Padding"" Value=""16,14""/>
    </Style>

    <Style x:Key=""CardTitleStyle"" TargetType=""TextBlock"">
      <Setter Property=""Foreground"" Value=""#D7C2FF""/>
      <Setter Property=""FontWeight"" Value=""Bold""/>
      <Setter Property=""FontSize"" Value=""12.5""/>
      <Setter Property=""Margin"" Value=""0,0,0,8""/>
    </Style>

    <Style x:Key=""HintStyle"" TargetType=""TextBlock"">
      <Setter Property=""Foreground"" Value=""{StaticResource TextMuted}""/>
      <Setter Property=""FontSize"" Value=""11""/>
      <Setter Property=""TextWrapping"" Value=""Wrap""/>
    </Style>

    <Style x:Key=""DarkTextBox"" TargetType=""TextBox"">
      <Setter Property=""Background"" Value=""{StaticResource BgInput}""/>
      <Setter Property=""Foreground"" Value=""{StaticResource TextPrimary}""/>
      <Setter Property=""CaretBrush"" Value=""#A970FF""/>
      <Setter Property=""BorderBrush"" Value=""{StaticResource BorderInput}""/>
      <Setter Property=""BorderThickness"" Value=""1""/>
      <Setter Property=""Padding"" Value=""8,5""/>
      <Setter Property=""MinHeight"" Value=""32""/>
      <Setter Property=""VerticalContentAlignment"" Value=""Center""/>
      <Setter Property=""Template"">
        <Setter.Value>
          <ControlTemplate TargetType=""TextBox"">
            <Border x:Name=""bd"" Background=""{TemplateBinding Background}"" BorderBrush=""{TemplateBinding BorderBrush}"" BorderThickness=""{TemplateBinding BorderThickness}"" CornerRadius=""5"">
              <ScrollViewer x:Name=""PART_ContentHost"" Margin=""0""/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property=""IsFocused"" Value=""True"">
                <Setter TargetName=""bd"" Property=""BorderBrush"" Value=""#9146FF""/>
              </Trigger>
              <Trigger Property=""IsEnabled"" Value=""False"">
                <Setter TargetName=""bd"" Property=""Opacity"" Value=""0.45""/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style x:Key=""DarkPasswordBox"" TargetType=""PasswordBox"">
      <Setter Property=""Background"" Value=""{StaticResource BgInput}""/>
      <Setter Property=""Foreground"" Value=""{StaticResource TextPrimary}""/>
      <Setter Property=""CaretBrush"" Value=""#A970FF""/>
      <Setter Property=""BorderBrush"" Value=""{StaticResource BorderInput}""/>
      <Setter Property=""BorderThickness"" Value=""1""/>
      <Setter Property=""Padding"" Value=""8,5""/>
      <Setter Property=""MinHeight"" Value=""32""/>
      <Setter Property=""VerticalContentAlignment"" Value=""Center""/>
      <Setter Property=""Template"">
        <Setter.Value>
          <ControlTemplate TargetType=""PasswordBox"">
            <Border x:Name=""bd"" Background=""{TemplateBinding Background}"" BorderBrush=""{TemplateBinding BorderBrush}"" BorderThickness=""{TemplateBinding BorderThickness}"" CornerRadius=""5"">
              <ScrollViewer x:Name=""PART_ContentHost"" Margin=""0""/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property=""IsFocused"" Value=""True"">
                <Setter TargetName=""bd"" Property=""BorderBrush"" Value=""#9146FF""/>
              </Trigger>
              <Trigger Property=""IsEnabled"" Value=""False"">
                <Setter TargetName=""bd"" Property=""Opacity"" Value=""0.45""/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style x:Key=""DarkButton"" TargetType=""Button"">
      <Setter Property=""Background"" Value=""#272733""/>
      <Setter Property=""Foreground"" Value=""#E8E8F4""/>
      <Setter Property=""BorderBrush"" Value=""#3C3C4E""/>
      <Setter Property=""BorderThickness"" Value=""1""/>
      <Setter Property=""Padding"" Value=""14,7""/>
      <Setter Property=""FontWeight"" Value=""SemiBold""/>
      <Setter Property=""FontSize"" Value=""12.5""/>
      <Setter Property=""Cursor"" Value=""Hand""/>
      <Setter Property=""Template"">
        <Setter.Value>
          <ControlTemplate TargetType=""Button"">
            <Border x:Name=""bd"" Background=""{TemplateBinding Background}"" BorderBrush=""{TemplateBinding BorderBrush}"" BorderThickness=""{TemplateBinding BorderThickness}"" CornerRadius=""6"" Padding=""{TemplateBinding Padding}"">
              <ContentPresenter HorizontalAlignment=""Center"" VerticalAlignment=""Center""/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property=""IsMouseOver"" Value=""True"">
                <Setter TargetName=""bd"" Property=""Background"" Value=""#333344""/>
              </Trigger>
              <Trigger Property=""IsPressed"" Value=""True"">
                <Setter TargetName=""bd"" Property=""Opacity"" Value=""0.85""/>
              </Trigger>
              <Trigger Property=""IsEnabled"" Value=""False"">
                <Setter TargetName=""bd"" Property=""Opacity"" Value=""0.45""/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style x:Key=""PrimaryButton"" TargetType=""Button"" BasedOn=""{StaticResource DarkButton}"">
      <Setter Property=""Background"" Value=""#9146FF""/>
      <Setter Property=""BorderBrush"" Value=""#A970FF""/>
      <Setter Property=""Foreground"" Value=""#FFFFFF""/>
      <Setter Property=""Template"">
        <Setter.Value>
          <ControlTemplate TargetType=""Button"">
            <Border x:Name=""bd"" Background=""{TemplateBinding Background}"" BorderBrush=""{TemplateBinding BorderBrush}"" BorderThickness=""1"" CornerRadius=""6"" Padding=""{TemplateBinding Padding}"">
              <ContentPresenter HorizontalAlignment=""Center"" VerticalAlignment=""Center""/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property=""IsMouseOver"" Value=""True"">
                <Setter TargetName=""bd"" Property=""Background"" Value=""#A970FF""/>
              </Trigger>
              <Trigger Property=""IsPressed"" Value=""True"">
                <Setter TargetName=""bd"" Property=""Background"" Value=""#772CE8""/>
              </Trigger>
              <Trigger Property=""IsEnabled"" Value=""False"">
                <Setter TargetName=""bd"" Property=""Opacity"" Value=""0.45""/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style x:Key=""GreenButton"" TargetType=""Button"" BasedOn=""{StaticResource DarkButton}"">
      <Setter Property=""Background"" Value=""#143222""/>
      <Setter Property=""BorderBrush"" Value=""#22C55E""/>
      <Setter Property=""Foreground"" Value=""#86EFAC""/>
    </Style>

    <Style x:Key=""AmberButton"" TargetType=""Button"" BasedOn=""{StaticResource DarkButton}"">
      <Setter Property=""Background"" Value=""#2E2414""/>
      <Setter Property=""BorderBrush"" Value=""#F59E0B""/>
      <Setter Property=""Foreground"" Value=""#FCD34D""/>
    </Style>

    <Style x:Key=""DangerButton"" TargetType=""Button"" BasedOn=""{StaticResource DarkButton}"">
      <Setter Property=""Background"" Value=""#331A1D""/>
      <Setter Property=""BorderBrush"" Value=""#EF4444""/>
      <Setter Property=""Foreground"" Value=""#FCA5A5""/>
    </Style>

    <Style x:Key=""NavButton"" TargetType=""Button"">
      <Setter Property=""Background"" Value=""Transparent""/>
      <Setter Property=""Foreground"" Value=""#9A9AB0""/>
      <Setter Property=""BorderThickness"" Value=""0,0,0,2""/>
      <Setter Property=""BorderBrush"" Value=""Transparent""/>
      <Setter Property=""Padding"" Value=""14,10""/>
      <Setter Property=""FontSize"" Value=""13""/>
      <Setter Property=""FontWeight"" Value=""Medium""/>
      <Setter Property=""Cursor"" Value=""Hand""/>
      <Setter Property=""Template"">
        <Setter.Value>
          <ControlTemplate TargetType=""Button"">
            <Border x:Name=""bd"" Background=""{TemplateBinding Background}"" BorderBrush=""{TemplateBinding BorderBrush}"" BorderThickness=""{TemplateBinding BorderThickness}"" Padding=""{TemplateBinding Padding}"">
              <ContentPresenter HorizontalAlignment=""Center"" VerticalAlignment=""Center""/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property=""IsMouseOver"" Value=""True"">
                <Setter TargetName=""bd"" Property=""Background"" Value=""#22222C""/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style x:Key=""DarkCheckBox"" TargetType=""CheckBox"">
      <Setter Property=""Foreground"" Value=""#E0E0F0""/>
      <Setter Property=""FontSize"" Value=""13""/>
      <Setter Property=""Cursor"" Value=""Hand""/>
      <Setter Property=""Template"">
        <Setter.Value>
          <ControlTemplate TargetType=""CheckBox"">
            <StackPanel Orientation=""Horizontal"" VerticalAlignment=""Center"">
              <Border x:Name=""box"" Width=""17"" Height=""17"" CornerRadius=""4"" Background=""#16161D"" BorderBrush=""#52526B"" BorderThickness=""1.5"" Margin=""0,0,9,0"" VerticalAlignment=""Center"">
                <TextBlock x:Name=""chk"" Text=""✓"" Foreground=""#FFFFFF"" FontSize=""11"" FontWeight=""Bold"" HorizontalAlignment=""Center"" VerticalAlignment=""Center"" Visibility=""Collapsed""/>
              </Border>
              <ContentPresenter VerticalAlignment=""Center""/>
            </StackPanel>
            <ControlTemplate.Triggers>
              <Trigger Property=""IsChecked"" Value=""True"">
                <Setter TargetName=""box"" Property=""Background"" Value=""#9146FF""/>
                <Setter TargetName=""box"" Property=""BorderBrush"" Value=""#A970FF""/>
                <Setter TargetName=""chk"" Property=""Visibility"" Value=""Visible""/>
              </Trigger>
              <Trigger Property=""IsMouseOver"" Value=""True"">
                <Setter TargetName=""box"" Property=""BorderBrush"" Value=""#A970FF""/>
              </Trigger>
              <Trigger Property=""IsEnabled"" Value=""False"">
                <Setter TargetName=""box"" Property=""Opacity"" Value=""0.45""/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style x:Key=""DarkRadio"" TargetType=""RadioButton"">
      <Setter Property=""Foreground"" Value=""#F0F0F8""/>
      <Setter Property=""FontWeight"" Value=""SemiBold""/>
      <Setter Property=""FontSize"" Value=""13""/>
      <Setter Property=""Cursor"" Value=""Hand""/>
      <Setter Property=""Template"">
        <Setter.Value>
          <ControlTemplate TargetType=""RadioButton"">
            <StackPanel Orientation=""Horizontal"" VerticalAlignment=""Center"">
              <Border x:Name=""outer"" Width=""16"" Height=""16"" CornerRadius=""8"" Background=""#16161D"" BorderBrush=""#6A6A84"" BorderThickness=""2"" Margin=""0,0,9,0"" VerticalAlignment=""Center"">
                <Ellipse x:Name=""dot"" Width=""7"" Height=""7"" Fill=""#A970FF"" Visibility=""Collapsed""/>
              </Border>
              <ContentPresenter VerticalAlignment=""Center""/>
            </StackPanel>
            <ControlTemplate.Triggers>
              <Trigger Property=""IsChecked"" Value=""True"">
                <Setter TargetName=""outer"" Property=""BorderBrush"" Value=""#A970FF""/>
                <Setter TargetName=""dot"" Property=""Visibility"" Value=""Visible""/>
              </Trigger>
              <Trigger Property=""IsMouseOver"" Value=""True"">
                <Setter TargetName=""outer"" Property=""BorderBrush"" Value=""#A970FF""/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style TargetType=""ComboBoxItem"">
      <Setter Property=""Background"" Value=""#1C1C23""/>
      <Setter Property=""Foreground"" Value=""#F0F0F8""/>
      <Setter Property=""Padding"" Value=""10,6""/>
      <Setter Property=""Cursor"" Value=""Hand""/>
      <Setter Property=""Template"">
        <Setter.Value>
          <ControlTemplate TargetType=""ComboBoxItem"">
            <Border x:Name=""bd"" Background=""{TemplateBinding Background}"" Padding=""{TemplateBinding Padding}"">
              <ContentPresenter/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property=""IsHighlighted"" Value=""True"">
                <Setter TargetName=""bd"" Property=""Background"" Value=""#3A285C""/>
              </Trigger>
              <Trigger Property=""IsSelected"" Value=""True"">
                <Setter TargetName=""bd"" Property=""Background"" Value=""#4D3182""/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style x:Key=""DarkComboBox"" TargetType=""ComboBox"">
      <Setter Property=""Background"" Value=""#17171E""/>
      <Setter Property=""Foreground"" Value=""#F0F0F8""/>
      <Setter Property=""BorderBrush"" Value=""#3A3A4C""/>
      <Setter Property=""BorderThickness"" Value=""1""/>
      <Setter Property=""MinHeight"" Value=""32""/>
      <Setter Property=""Padding"" Value=""10,5""/>
      <Setter Property=""Cursor"" Value=""Hand""/>
      <Setter Property=""Template"">
        <Setter.Value>
          <ControlTemplate TargetType=""ComboBox"">
            <Grid MinHeight=""32"">
              <ToggleButton x:Name=""ToggleButton"" Focusable=""False"" IsChecked=""{Binding IsDropDownOpen, Mode=TwoWay, RelativeSource={RelativeSource TemplatedParent}}"" ClickMode=""Press"">
                <ToggleButton.Template>
                  <ControlTemplate TargetType=""ToggleButton"">
                    <Border x:Name=""bd"" MinHeight=""30"" Background=""#17171E"" BorderBrush=""#3A3A4C"" BorderThickness=""1"" CornerRadius=""5"">
                      <Grid>
                        <Grid.ColumnDefinitions><ColumnDefinition Width=""*""/><ColumnDefinition Width=""28""/></Grid.ColumnDefinitions>
                        <TextBlock Grid.Column=""1"" Text=""▾"" Foreground=""#A8A8C0"" HorizontalAlignment=""Center"" VerticalAlignment=""Center"" FontSize=""12""/>
                      </Grid>
                    </Border>
                    <ControlTemplate.Triggers>
                      <Trigger Property=""IsMouseOver"" Value=""True"">
                        <Setter TargetName=""bd"" Property=""BorderBrush"" Value=""#9146FF""/>
                      </Trigger>
                      <Trigger Property=""IsChecked"" Value=""True"">
                        <Setter TargetName=""bd"" Property=""BorderBrush"" Value=""#9146FF""/>
                      </Trigger>
                    </ControlTemplate.Triggers>
                  </ControlTemplate>
                </ToggleButton.Template>
              </ToggleButton>
              <ContentPresenter IsHitTestVisible=""False"" Content=""{TemplateBinding SelectionBoxItem}"" ContentTemplate=""{TemplateBinding SelectionBoxItemTemplate}"" Margin=""10,4,26,4"" VerticalAlignment=""Center"" HorizontalAlignment=""Left""/>
              <Popup IsOpen=""{TemplateBinding IsDropDownOpen}"" Placement=""Bottom"" AllowsTransparency=""True"" Focusable=""False"" PopupAnimation=""Slide"">
                <Border MinWidth=""{TemplateBinding ActualWidth}"" MaxHeight=""240"" Background=""#1C1C23"" BorderBrush=""#52526B"" BorderThickness=""1"" CornerRadius=""6"" Margin=""0,2,0,0"" Padding=""2"">
                  <ScrollViewer VerticalScrollBarVisibility=""Auto"">
                    <ItemsPresenter/>
                  </ScrollViewer>
                </Border>
              </Popup>
            </Grid>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style TargetType=""ListBoxItem"">
      <Setter Property=""Foreground"" Value=""#D4D4E4""/>
      <Setter Property=""Padding"" Value=""8,5""/>
      <Setter Property=""Cursor"" Value=""Hand""/>
      <Setter Property=""Template"">
        <Setter.Value>
          <ControlTemplate TargetType=""ListBoxItem"">
            <Border x:Name=""bd"" Background=""Transparent"" CornerRadius=""4"" Padding=""{TemplateBinding Padding}"" Margin=""0,1"">
              <ContentPresenter/>
            </Border>
            <ControlTemplate.Triggers>
              <Trigger Property=""IsMouseOver"" Value=""True"">
                <Setter TargetName=""bd"" Property=""Background"" Value=""#282836""/>
              </Trigger>
              <Trigger Property=""IsSelected"" Value=""True"">
                <Setter TargetName=""bd"" Property=""Background"" Value=""#3A285C""/>
                <Setter Property=""Foreground"" Value=""#FFFFFF""/>
                <Setter Property=""FontWeight"" Value=""SemiBold""/>
              </Trigger>
            </ControlTemplate.Triggers>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>

    <Style TargetType=""ScrollBar"">
      <Setter Property=""Width"" Value=""8""/>
      <Setter Property=""MinWidth"" Value=""8""/>
      <Setter Property=""Background"" Value=""#15151C""/>
      <Setter Property=""Template"">
        <Setter.Value>
          <ControlTemplate TargetType=""ScrollBar"">
            <Border Background=""#15151C"" CornerRadius=""4"" Margin=""2,0,0,0"">
              <Track x:Name=""PART_Track"" IsDirectionReversed=""True"">
                <Track.Thumb>
                  <Thumb>
                    <Thumb.Template>
                      <ControlTemplate TargetType=""Thumb"">
                        <Border x:Name=""thumbBd"" Background=""#3A3A4E"" CornerRadius=""4""/>
                        <ControlTemplate.Triggers>
                          <Trigger Property=""IsMouseOver"" Value=""True"">
                            <Setter TargetName=""thumbBd"" Property=""Background"" Value=""#9146FF""/>
                          </Trigger>
                        </ControlTemplate.Triggers>
                      </ControlTemplate>
                    </Thumb.Template>
                  </Thumb>
                </Track.Thumb>
              </Track>
            </Border>
          </ControlTemplate>
        </Setter.Value>
      </Setter>
    </Style>
  </Window.Resources>

  <DockPanel LastChildFill=""True"">
    <!-- HEADER -->
    <Border DockPanel.Dock=""Top"" Background=""{StaticResource BgBar}"" BorderBrush=""{StaticResource BorderSubtle}"" BorderThickness=""0,0,0,1"" Padding=""18,10"">
      <StackPanel Orientation=""Horizontal"" VerticalAlignment=""Center"">
        <TextBlock Text=""📊 Excel Key Manager Settings"" Tag=""i18n:hdr_title"" FontSize=""15"" FontWeight=""Bold"" Foreground=""#F5F5FF"" VerticalAlignment=""Center""/>
        <Border Background=""#2E2248"" BorderBrush=""#6B3FA0"" BorderThickness=""1"" CornerRadius=""10"" Padding=""9,2"" Margin=""12,0,0,0"" VerticalAlignment=""Center"">
          <TextBlock x:Name=""TxtVerBadge"" Text=""v1.0.0-dev"" Foreground=""#C49BFF"" FontSize=""11"" FontWeight=""Bold""/>
        </Border>
        <Border x:Name=""BdChanBadge"" Background=""#3A2B12"" BorderBrush=""#B47409"" BorderThickness=""1"" CornerRadius=""10"" Padding=""9,2"" Margin=""8,0,0,0"" VerticalAlignment=""Center"">
          <TextBlock x:Name=""TxtChanBadge"" Text=""CHANNEL: DEV"" Foreground=""#FBBF24"" FontSize=""11"" FontWeight=""Bold""/>
        </Border>
      </StackPanel>
    </Border>

    <!-- NAV TABS -->
    <Border DockPanel.Dock=""Top"" Background=""{StaticResource BgNav}"" BorderBrush=""{StaticResource BorderSubtle}"" BorderThickness=""0,0,0,1"" Padding=""12,0"">
      <StackPanel Orientation=""Horizontal"">
        <Button x:Name=""NavBtn0"" Content=""1. Excel &amp; Giveaway"" Tag=""i18n:nav_0"" Style=""{StaticResource NavButton}""/>
        <Button x:Name=""NavBtn1"" Content=""2. Key-Verwaltung"" Tag=""i18n:nav_1"" Style=""{StaticResource NavButton}""/>
        <Button x:Name=""NavBtn2"" Content=""3. Sprache &amp; Texte"" Tag=""i18n:nav_2"" Style=""{StaticResource NavButton}""/>
        <Button x:Name=""NavBtn3"" Content=""4. Update &amp; Kanal"" Tag=""i18n:nav_3"" Style=""{StaticResource NavButton}""/>
        <Button x:Name=""NavBtn4"" Content=""5. System &amp; Status"" Tag=""i18n:nav_4"" Style=""{StaticResource NavButton}""/>
        <Button x:Name=""NavBtn5"" Content=""6. Changelog"" Tag=""i18n:nav_5"" Style=""{StaticResource NavButton}""/>
      </StackPanel>
    </Border>

    <!-- FOOTER -->
    <Border DockPanel.Dock=""Bottom"" Background=""{StaticResource BgBar}"" BorderBrush=""{StaticResource BorderSubtle}"" BorderThickness=""0,1,0,0"" Padding=""18,10"">
      <Grid>
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width=""*""/>
          <ColumnDefinition Width=""Auto""/>
        </Grid.ColumnDefinitions>
        <StackPanel Orientation=""Horizontal"" VerticalAlignment=""Center"">
          <Ellipse x:Name=""EllStatusDot"" Width=""8"" Height=""8"" Fill=""#22C55E"" Margin=""0,0,8,0""/>
          <TextBlock x:Name=""TxtStatus"" Text=""settings.json geladen"" Tag=""i18n:status_loaded"" Foreground=""{StaticResource TextMuted}"" FontSize=""12"" VerticalAlignment=""Center""/>
        </StackPanel>
        <StackPanel Grid.Column=""1"" Orientation=""Horizontal"">
          <Button x:Name=""BtnDefaults"" Content=""↺ Standardwerte"" Tag=""i18n:btn_defaults"" Style=""{StaticResource DarkButton}"" Margin=""0,0,8,0"" MinWidth=""125""/>
          <Button x:Name=""BtnCancel"" Content=""Schließen"" Tag=""i18n:btn_close"" Style=""{StaticResource DarkButton}"" Margin=""0,0,8,0""/>
          <Button x:Name=""BtnSave"" Content=""💾 Speichern"" Tag=""i18n:btn_save"" Style=""{StaticResource PrimaryButton}"" MinWidth=""125""/>
        </StackPanel>
      </Grid>
    </Border>

    <!-- TAB CONTENT AREA -->
    <Grid Margin=""18,16"">

      <!-- TAB 1: EXCEL & GIVEAWAY + ERWEITERT (VARIABLEN) -->
      <Grid x:Name=""TabPanel0"" Visibility=""Visible"">
        <Grid.RowDefinitions>
          <RowDefinition Height=""Auto""/>
          <RowDefinition Height=""12""/>
          <RowDefinition Height=""*""/>
        </Grid.RowDefinitions>

        <Border Grid.Row=""0"" Style=""{StaticResource CardStyle}"" Padding=""12,8"">
          <WrapPanel>
            <Button x:Name=""Tab1SubBtn0"" Content=""⚙️ Excel &amp; Giveaway"" Tag=""i18n:subtab_general"" Style=""{StaticResource DarkButton}"" Margin=""0,0,8,0"" Padding=""14,6""/>
            <Button x:Name=""Tab1SubBtn1"" Content=""🔧 Erweitert (Variablen)"" Tag=""i18n:subtab_vars"" Style=""{StaticResource DarkButton}"" Padding=""14,6""/>
          </WrapPanel>
        </Border>

        <!-- TAB 1 SUBMENÜ 0: 100%-FLUID-KACHELN -->
        <ScrollViewer x:Name=""Tab1SubPanel0"" Grid.Row=""2"" Visibility=""Visible"" VerticalScrollBarVisibility=""Auto"" HorizontalScrollBarVisibility=""Disabled"">
          <WrapPanel x:Name=""Tab1Wrap0"">
            <!-- CARD 1: EXCEL-DATEI -->
            <Border Style=""{StaticResource CardStyle}"" VerticalAlignment=""Top"">
              <StackPanel>
                <TextBlock Text=""📊 EXCEL-DATEI &amp; TABELLENBLATT"" Tag=""i18n:t1_file_title"" Style=""{StaticResource CardTitleStyle}""/>
                <Border Height=""1"" Background=""#30303E"" Margin=""0,0,0,10""/>

                <TextBlock Text=""Pfad zur Excel-Datei (.xlsx):"" Tag=""i18n:t1_path_lbl"" Style=""{StaticResource HintStyle}"" Margin=""0,0,0,4""/>
                <Grid Margin=""0,0,0,10"">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width=""*""/>
                    <ColumnDefinition Width=""8""/>
                    <ColumnDefinition Width=""Auto""/>
                  </Grid.ColumnDefinitions>
                  <TextBox x:Name=""TxtExcelPath"" Grid.Column=""0"" Style=""{StaticResource DarkTextBox}""/>
                  <Button x:Name=""BtnBrowseExcel"" Grid.Column=""2"" Content=""📂 Durchsuchen"" Tag=""i18n:t1_btn_browse"" Style=""{StaticResource DarkButton}"" Padding=""10,6""/>
                </Grid>

                <Grid Margin=""0,0,0,10"">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width=""*""/>
                    <ColumnDefinition Width=""10""/>
                    <ColumnDefinition Width=""90""/>
                    <ColumnDefinition Width=""10""/>
                    <ColumnDefinition Width=""100""/>
                  </Grid.ColumnDefinitions>
                  <StackPanel Grid.Column=""0"">
                    <TextBlock Text=""Tabellenblatt:"" Tag=""i18n:t1_sheet_lbl"" Style=""{StaticResource HintStyle}"" Margin=""0,0,0,4""/>
                    <TextBox x:Name=""TxtSheetName"" Style=""{StaticResource DarkTextBox}""/>
                  </StackPanel>
                  <StackPanel Grid.Column=""2"">
                    <TextBlock Text=""Header-Zeile:"" Tag=""i18n:t1_hdr_lbl"" Style=""{StaticResource HintStyle}"" Margin=""0,0,0,4""/>
                    <TextBox x:Name=""TxtHeaderRow"" Style=""{StaticResource DarkTextBox}""/>
                  </StackPanel>
                  <StackPanel Grid.Column=""4"">
                    <TextBlock Text=""XLSX-Backups:"" Tag=""i18n:t1_bak_lbl"" Style=""{StaticResource HintStyle}"" Margin=""0,0,0,4""/>
                    <TextBox x:Name=""TxtMaxXlsxBackups"" Style=""{StaticResource DarkTextBox}""/>
                  </StackPanel>
                </Grid>

                <Grid>
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width=""Auto""/>
                    <ColumnDefinition Width=""10""/>
                    <ColumnDefinition Width=""*""/>
                  </Grid.ColumnDefinitions>
                  <Button x:Name=""BtnTestExcel"" Grid.Column=""0"" Content=""🔍 Testen &amp; Laden"" Tag=""i18n:t1_btn_test"" Style=""{StaticResource GreenButton}"" Padding=""12,6""/>
                  <TextBlock x:Name=""TxtExcelTestResult"" Grid.Column=""2"" Text=""Noch nicht getestet."" Style=""{StaticResource HintStyle}"" VerticalAlignment=""Center""/>
                </Grid>
              </StackPanel>
            </Border>

            <!-- CARD 2: SPALTEN-MAPPING -->
            <Border Style=""{StaticResource CardStyle}"" VerticalAlignment=""Top"">
              <StackPanel>
                <TextBlock Text=""🧩 SPALTEN-MAPPING (TABELLE 1)"" Tag=""i18n:t1_map_title"" Style=""{StaticResource CardTitleStyle}""/>
                <Border Height=""1"" Background=""#30303E"" Margin=""0,0,0,10""/>

                <CheckBox x:Name=""ChkAutoHeader"" Content=""Spalten automatisch anhand der Überschriften erkennen (Keys, Game, Plattform, User, Used)"" Tag=""i18n:t1_chk_autohdr"" Style=""{StaticResource DarkCheckBox}"" Margin=""0,0,0,10""/>

                <Grid Margin=""0,0,0,10"">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width=""*""/>
                    <ColumnDefinition Width=""8""/>
                    <ColumnDefinition Width=""*""/>
                    <ColumnDefinition Width=""8""/>
                    <ColumnDefinition Width=""*""/>
                  </Grid.ColumnDefinitions>
                  <StackPanel Grid.Column=""0"">
                    <TextBlock Text=""Keys-Spalte:"" Tag=""i18n:t1_col_keys"" Style=""{StaticResource HintStyle}"" Margin=""0,0,0,3""/>
                    <TextBox x:Name=""TxtColKeys"" Style=""{StaticResource DarkTextBox}""/>
                  </StackPanel>
                  <StackPanel Grid.Column=""2"">
                    <TextBlock Text=""Game-Spalte:"" Tag=""i18n:t1_col_game"" Style=""{StaticResource HintStyle}"" Margin=""0,0,0,3""/>
                    <TextBox x:Name=""TxtColGame"" Style=""{StaticResource DarkTextBox}""/>
                  </StackPanel>
                  <StackPanel Grid.Column=""4"">
                    <TextBlock Text=""Plattform:"" Tag=""i18n:t1_col_plat"" Style=""{StaticResource HintStyle}"" Margin=""0,0,0,3""/>
                    <TextBox x:Name=""TxtColPlatform"" Style=""{StaticResource DarkTextBox}""/>
                  </StackPanel>
                </Grid>

                <Grid>
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width=""*""/>
                    <ColumnDefinition Width=""8""/>
                    <ColumnDefinition Width=""*""/>
                    <ColumnDefinition Width=""8""/>
                    <ColumnDefinition Width=""*""/>
                  </Grid.ColumnDefinitions>
                  <StackPanel Grid.Column=""0"">
                    <TextBlock Text=""User-Spalte:"" Tag=""i18n:t1_col_user"" Style=""{StaticResource HintStyle}"" Margin=""0,0,0,3""/>
                    <TextBox x:Name=""TxtColUser"" Style=""{StaticResource DarkTextBox}""/>
                  </StackPanel>
                  <StackPanel Grid.Column=""2"">
                    <TextBlock Text=""Used-Spalte:"" Tag=""i18n:t1_col_used"" Style=""{StaticResource HintStyle}"" Margin=""0,0,0,3""/>
                    <TextBox x:Name=""TxtColUsed"" Style=""{StaticResource DarkTextBox}""/>
                  </StackPanel>
                  <StackPanel Grid.Column=""4"">
                    <TextBlock Text=""Used-Marker:"" Tag=""i18n:t1_used_mrk"" Style=""{StaticResource HintStyle}"" Margin=""0,0,0,3""/>
                    <TextBox x:Name=""TxtUsedMarker"" Style=""{StaticResource DarkTextBox}""/>
                  </StackPanel>
                </Grid>
              </StackPanel>
            </Border>

            <!-- CARD 3: GIVEAWAY & AUSWAHLMODUS -->
            <Border Style=""{StaticResource CardStyle}"" VerticalAlignment=""Top"">
              <StackPanel>
                <TextBlock Text=""🎁 GIVEAWAY &amp; KEY-AUSWAHLMODUS"" Tag=""i18n:t1_gw_title"" Style=""{StaticResource CardTitleStyle}""/>
                <Border Height=""1"" Background=""#30303E"" Margin=""0,0,0,10""/>

                <TextBlock Text=""Auswahlmodus beim Giveaway-Claim:"" Tag=""i18n:t1_mode_lbl"" Style=""{StaticResource HintStyle}"" Margin=""0,0,0,4""/>
                <ComboBox x:Name=""CmbSelectionMode"" Style=""{StaticResource DarkComboBox}"" Margin=""0,0,0,10""/>

                <Grid Margin=""0,0,0,10"">
                  <Grid.ColumnDefinitions>
                    <ColumnDefinition Width=""*""/>
                    <ColumnDefinition Width=""10""/>
                    <ColumnDefinition Width=""120""/>
                  </Grid.ColumnDefinitions>
                  <StackPanel Grid.Column=""0"">
                    <TextBlock Text=""Number-Pick Command:"" Tag=""i18n:t1_pick_cmd"" Style=""{StaticResource HintStyle}"" Margin=""0,0,0,4""/>
                    <TextBox x:Name=""TxtPickCommand"" Style=""{StaticResource DarkTextBox}""/>
                  </StackPanel>
                  <StackPanel Grid.Column=""2"">
                    <TextBlock Text=""Timeout (Sek., 0=aus):"" Tag=""i18n:t1_pick_to"" Style=""{StaticResource HintStyle}"" Margin=""0,0,0,4""/>
                    <TextBox x:Name=""TxtPickTimeout"" Style=""{StaticResource DarkTextBox}""/>
                  </StackPanel>
                </Grid>

                <CheckBox x:Name=""ChkPickTimeoutRandom"" Content=""Bei Pick-Timeout automatisch zufälligen Key senden"" Tag=""i18n:t1_chk_to_rnd"" Style=""{StaticResource DarkCheckBox}"" Margin=""0,0,0,8""/>
                <CheckBox x:Name=""ChkModPickOverride"" Content=""Mods/Broadcaster dürfen Number-Pick stellvertretend ausführen"" Tag=""i18n:t1_chk_mod_ovr"" Style=""{StaticResource DarkCheckBox}""/>
              </StackPanel>
            </Border>

            <!-- CARD 4: WHISPER & SBOT_GIVEAWAY INTEGRATION -->
            <Border Style=""{StaticResource CardStyle}"" VerticalAlignment=""Top"">
              <StackPanel>
                <TextBlock Text=""💬 TWITCH WHISPER &amp; SBOT_GIVEAWAY"" Tag=""i18n:t1_wh_title"" Style=""{StaticResource CardTitleStyle}""/>
                <Border Height=""1"" Background=""#30303E"" Margin=""0,0,0,10""/>

                <TextBlock Text=""Twitch-Account für Whisper-Versand (CPH.SendWhisper):"" Tag=""i18n:t1_wh_acc"" Style=""{StaticResource HintStyle}"" Margin=""0,0,0,4""/>
                <ComboBox x:Name=""CmbWhisperAccount"" Style=""{StaticResource DarkComboBox}"" Margin=""0,0,0,10""/>

                <CheckBox x:Name=""ChkChatConfirm"" Content=""Bestätigung im Twitch-Chat senden (ohne Key!)"" Tag=""i18n:t1_chk_chat"" Style=""{StaticResource DarkCheckBox}"" Margin=""0,0,0,8""/>
                <CheckBox x:Name=""ChkMaskKeysLog"" Content=""Keys im Streamer.bot-Log maskieren (z. B. ABC*****XYZ)"" Tag=""i18n:t1_chk_mask"" Style=""{StaticResource DarkCheckBox}"" Margin=""0,0,0,8""/>
                <CheckBox x:Name=""ChkSbotGiveaway"" Content=""sbot_giveaway Begleit-Integration aktivieren"" Tag=""i18n:t1_chk_gw"" Style=""{StaticResource DarkCheckBox}"" Margin=""0,0,0,10""/>

                <Border Background=""#17171E"" BorderBrush=""#2E2E3E"" BorderThickness=""1"" CornerRadius=""6"" Padding=""10,8"">
                  <TextBlock Text=""🔗 In sbot_giveaway als Winner-Hook Action eintragen:&#10;[Excel Key Manager] - Giveaway - Claim &amp; Whisper Key"" Style=""{StaticResource HintStyle}""/>
                </Border>
              </StackPanel>
            </Border>
          </WrapPanel>
        </ScrollViewer>

        <!-- TAB 1 SUBMENÜ 1: ERWEITERT (LIVE-VARIABLEN-EDITOR) -->
        <Grid x:Name=""Tab1SubPanel1"" Grid.Row=""2"" Visibility=""Collapsed"">
          <Grid.RowDefinitions>
            <RowDefinition Height=""Auto""/>
            <RowDefinition Height=""10""/>
            <RowDefinition Height=""*""/>
          </Grid.RowDefinitions>

          <Border Grid.Row=""0"" Style=""{StaticResource CardStyle}"" Padding=""12,8"">
            <Grid>
              <Grid.ColumnDefinitions>
                <ColumnDefinition Width=""185""/>
                <ColumnDefinition Width=""8""/>
                <ColumnDefinition Width=""*""/>
                <ColumnDefinition Width=""8""/>
                <ColumnDefinition Width=""Auto""/>
              </Grid.ColumnDefinitions>
              <ComboBox x:Name=""CmbVarCat"" Grid.Column=""0"" Style=""{StaticResource DarkComboBox}""/>
              <TextBox x:Name=""TxtVarSearch"" Grid.Column=""2"" Style=""{StaticResource DarkTextBox}"" ToolTip=""Nach Variablenname oder Beschreibung filtern""/>
              <Button x:Name=""BtnVarReload"" Grid.Column=""4"" Content=""🔄 Live laden"" Tag=""i18n:var_btn_reload"" Style=""{StaticResource PrimaryButton}"" Padding=""12,5""/>
            </Grid>
          </Border>

          <Grid Grid.Row=""2"">
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width=""*""/>
              <ColumnDefinition Width=""14""/>
              <ColumnDefinition Width=""380""/>
            </Grid.ColumnDefinitions>

            <Border Grid.Column=""0"" Style=""{StaticResource CardStyle}"" Padding=""12,10"">
              <DockPanel LastChildFill=""True"">
                <TextBlock DockPanel.Dock=""Top"" Text=""📋 STREAMER.BOT GLOBAL VARIABLES (LIVE)"" Tag=""i18n:var_list_title"" Style=""{StaticResource CardTitleStyle}""/>
                <ListBox x:Name=""ListPluginVars"" Background=""#16161D"" BorderBrush=""#323242"" Foreground=""#ECECF4"" FontFamily=""Consolas"" FontSize=""12""/>
              </DockPanel>
            </Border>

            <Border Grid.Column=""2"" Style=""{StaticResource CardStyle}"" Padding=""12,10"">
              <DockPanel LastChildFill=""False"">
                <StackPanel DockPanel.Dock=""Top"">
                  <TextBlock Text=""✏️ WERT KORRIGIEREN / LIVE SETZEN"" Tag=""i18n:var_edit_title"" Style=""{StaticResource CardTitleStyle}""/>
                  <Border Height=""1"" Background=""#30303E"" Margin=""0,0,0,10""/>

                  <TextBlock x:Name=""TxtVarSelKey"" Text=""—"" FontFamily=""Consolas"" FontSize=""13.5"" FontWeight=""Bold"" Foreground=""#C49BFF""/>
                  <TextBlock x:Name=""TxtVarSelDesc"" Text=""Wähle links eine Variable aus."" Style=""{StaticResource HintStyle}"" Margin=""0,2,0,10""/>

                  <StackPanel x:Name=""PnlVarEditInt"" Visibility=""Collapsed"" Margin=""0,0,0,10"">
                    <TextBlock Text=""Ganzzahl-Wert:"" Tag=""i18n:var_int_lbl"" Style=""{StaticResource HintStyle}"" Margin=""0,0,0,4""/>
                    <TextBox x:Name=""TxtVarIntVal"" Style=""{StaticResource DarkTextBox}"" FontFamily=""Consolas"" FontSize=""13""/>
                    <WrapPanel Margin=""0,6,0,0"">
                      <Button x:Name=""BtnVarMinus10"" Content=""-10"" Style=""{StaticResource DarkButton}"" Padding=""8,3"" Margin=""0,0,5,0""/>
                      <Button x:Name=""BtnVarMinus1"" Content=""-1"" Style=""{StaticResource DarkButton}"" Padding=""8,3"" Margin=""0,0,5,0""/>
                      <Button x:Name=""BtnVarPlus1"" Content=""+1"" Style=""{StaticResource DarkButton}"" Padding=""8,3"" Margin=""0,0,5,0""/>
                      <Button x:Name=""BtnVarPlus10"" Content=""+10"" Style=""{StaticResource DarkButton}"" Padding=""8,3"" Margin=""0,0,5,0""/>
                      <Button x:Name=""BtnVarZero"" Content=""= 0"" Style=""{StaticResource DarkButton}"" Padding=""8,3""/>
                    </WrapPanel>
                  </StackPanel>

                  <StackPanel x:Name=""PnlVarEditBool"" Visibility=""Collapsed"" Margin=""0,0,0,10"">
                    <TextBlock Text=""Status (Boolean):"" Tag=""i18n:var_bool_lbl"" Style=""{StaticResource HintStyle}"" Margin=""0,0,0,6""/>
                    <Grid>
                      <Grid.ColumnDefinitions><ColumnDefinition Width=""*""/><ColumnDefinition Width=""8""/><ColumnDefinition Width=""*""/></Grid.ColumnDefinitions>
                      <Button x:Name=""BtnVarBoolTrue"" Grid.Column=""0"" Content=""🟢 true"" Style=""{StaticResource GreenButton}"" Padding=""8,6""/>
                      <Button x:Name=""BtnVarBoolFalse"" Grid.Column=""2"" Content=""🔴 false"" Style=""{StaticResource DangerButton}"" Padding=""8,6""/>
                    </Grid>
                  </StackPanel>

                  <StackPanel x:Name=""PnlVarEditStr"" Visibility=""Visible"" Margin=""0,0,0,10"">
                    <TextBlock Text=""Text-Wert:"" Tag=""i18n:var_str_lbl"" Style=""{StaticResource HintStyle}"" Margin=""0,0,0,4""/>
                    <TextBox x:Name=""TxtVarStrVal"" Style=""{StaticResource DarkTextBox}"" FontFamily=""Consolas"" AcceptsReturn=""True"" TextWrapping=""Wrap"" Height=""66"" VerticalContentAlignment=""Top""/>
                  </StackPanel>

                  <Grid Margin=""0,2,0,0"">
                    <Grid.ColumnDefinitions><ColumnDefinition Width=""*""/><ColumnDefinition Width=""6""/><ColumnDefinition Width=""Auto""/><ColumnDefinition Width=""6""/><ColumnDefinition Width=""Auto""/></Grid.ColumnDefinitions>
                    <Button x:Name=""BtnVarApply"" Grid.Column=""0"" Content=""✅ Live setzen"" Tag=""i18n:var_btn_apply"" Style=""{StaticResource GreenButton}"" Padding=""10,6""/>
                    <Button x:Name=""BtnVarReset"" Grid.Column=""2"" Content=""↺ Standard"" Tag=""i18n:var_btn_reset"" Style=""{StaticResource DarkButton}"" Padding=""10,6""/>
                    <Button x:Name=""BtnVarUnset"" Grid.Column=""4"" Content=""🗑️"" Style=""{StaticResource DangerButton}"" Padding=""10,6"" ToolTip=""Variable in Streamer.bot löschen (Unset)""/>
                  </Grid>
                </StackPanel>

                <Border DockPanel.Dock=""Bottom"" Background=""#17171E"" BorderBrush=""#323242"" BorderThickness=""1"" CornerRadius=""6"" Padding=""10,8"">
                  <StackPanel>
                    <TextBlock Text=""➕ Freie Global-Variable setzen"" Tag=""i18n:var_custom_title"" FontWeight=""Bold"" FontSize=""11.5"" Foreground=""#C4C4DC"" Margin=""0,0,0,6""/>
                    <Grid Margin=""0,0,0,6"">
                      <Grid.ColumnDefinitions><ColumnDefinition Width=""*""/><ColumnDefinition Width=""6""/><ColumnDefinition Width=""82""/></Grid.ColumnDefinitions>
                      <TextBox x:Name=""TxtCustomVarKey"" Grid.Column=""0"" Style=""{StaticResource DarkTextBox}"" FontFamily=""Consolas""/>
                      <ComboBox x:Name=""CmbCustomVarType"" Grid.Column=""2"" Style=""{StaticResource DarkComboBox}""/>
                    </Grid>
                    <Grid>
                      <Grid.ColumnDefinitions><ColumnDefinition Width=""*""/><ColumnDefinition Width=""6""/><ColumnDefinition Width=""Auto""/></Grid.ColumnDefinitions>
                      <TextBox x:Name=""TxtCustomVarVal"" Grid.Column=""0"" Style=""{StaticResource DarkTextBox}"" FontFamily=""Consolas""/>
                      <Button x:Name=""BtnCustomVarApply"" Grid.Column=""2"" Content=""Setzen"" Tag=""i18n:var_custom_apply"" Style=""{StaticResource PrimaryButton}"" Padding=""10,4""/>
                    </Grid>
                  </StackPanel>
                </Border>
              </DockPanel>
            </Border>
          </Grid>
        </Grid>
      </Grid>

      <!-- TAB 2: KEY-VERWALTUNG & CLAIM-LOG -->
      <Grid x:Name=""TabPanel1"" Visibility=""Collapsed"">
        <Grid.RowDefinitions>
          <RowDefinition Height=""Auto""/>
          <RowDefinition Height=""12""/>
          <RowDefinition Height=""Auto""/>
          <RowDefinition Height=""12""/>
          <RowDefinition Height=""*""/>
        </Grid.RowDefinitions>

        <!-- KPI CARDS -->
        <Grid Grid.Row=""0"">
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width=""*""/>
            <ColumnDefinition Width=""10""/>
            <ColumnDefinition Width=""*""/>
            <ColumnDefinition Width=""10""/>
            <ColumnDefinition Width=""*""/>
            <ColumnDefinition Width=""10""/>
            <ColumnDefinition Width=""*""/>
          </Grid.ColumnDefinitions>
          <Border Grid.Column=""0"" Style=""{StaticResource CardStyle}"" Padding=""12,10"">
            <StackPanel>
              <TextBlock Text=""GESAMT-KEYS"" Tag=""i18n:t2_kpi_total"" Style=""{StaticResource HintStyle}""/>
              <TextBlock x:Name=""TxtKpiTotal"" Text=""0"" FontSize=""20"" FontWeight=""Bold"" Foreground=""#F0F0F8""/>
            </StackPanel>
          </Border>
          <Border Grid.Column=""2"" Style=""{StaticResource CardStyle}"" Padding=""12,10"">
            <StackPanel>
              <TextBlock Text=""FREIE KEYS (1 BIS N)"" Tag=""i18n:t2_kpi_avail"" Style=""{StaticResource HintStyle}""/>
              <TextBlock x:Name=""TxtKpiAvail"" Text=""0"" FontSize=""20"" FontWeight=""Bold"" Foreground=""#4ADE80""/>
            </StackPanel>
          </Border>
          <Border Grid.Column=""4"" Style=""{StaticResource CardStyle}"" Padding=""12,10"">
            <StackPanel>
              <TextBlock Text=""VERGEBENE KEYS"" Tag=""i18n:t2_kpi_used"" Style=""{StaticResource HintStyle}""/>
              <TextBlock x:Name=""TxtKpiUsed"" Text=""0"" FontSize=""20"" FontWeight=""Bold"" Foreground=""#C49BFF""/>
            </StackPanel>
          </Border>
          <Border Grid.Column=""6"" Style=""{StaticResource CardStyle}"" Padding=""12,10"">
            <StackPanel>
              <TextBlock Text=""PENDING WRITES"" Tag=""i18n:t2_kpi_pend"" Style=""{StaticResource HintStyle}""/>
              <TextBlock x:Name=""TxtKpiPending"" Text=""0"" FontSize=""20"" FontWeight=""Bold"" Foreground=""#FBBF24""/>
            </StackPanel>
          </Border>
        </Grid>

        <!-- FILTER & TOOLBAR -->
        <Border Grid.Row=""2"" Style=""{StaticResource CardStyle}"" Padding=""12,8"">
          <Grid>
            <Grid.ColumnDefinitions>
              <ColumnDefinition Width=""180""/>
              <ColumnDefinition Width=""8""/>
              <ColumnDefinition Width=""*""/>
              <ColumnDefinition Width=""10""/>
              <ColumnDefinition Width=""Auto""/>
              <ColumnDefinition Width=""10""/>
              <ColumnDefinition Width=""Auto""/>
              <ColumnDefinition Width=""8""/>
              <ColumnDefinition Width=""Auto""/>
            </Grid.ColumnDefinitions>
            <ComboBox x:Name=""CmbKeyViewFilter"" Grid.Column=""0"" Style=""{StaticResource DarkComboBox}""/>
            <TextBox x:Name=""TxtKeySearch"" Grid.Column=""2"" Style=""{StaticResource DarkTextBox}"" ToolTip=""Nach Spiel, Plattform oder Gewinner suchen""/>
            <CheckBox x:Name=""ChkShowRawKeys"" Grid.Column=""4"" Content=""Keys sichtbar"" Tag=""i18n:t2_chk_raw"" Style=""{StaticResource DarkCheckBox}"" VerticalAlignment=""Center""/>
            <Button x:Name=""BtnRefreshKeys"" Grid.Column=""6"" Content=""🔄 Neu laden"" Tag=""i18n:t2_btn_reload"" Style=""{StaticResource DarkButton}"" Padding=""10,6""/>
            <Button x:Name=""BtnFlushPending"" Grid.Column=""8"" Content=""💾 Pending flushen"" Tag=""i18n:t2_btn_flush"" Style=""{StaticResource AmberButton}"" Padding=""10,6""/>
          </Grid>
        </Border>

        <!-- MAIN LIST + MANUAL ACTIONS -->
        <Grid Grid.Row=""4"">
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width=""*""/>
            <ColumnDefinition Width=""14""/>
            <ColumnDefinition Width=""330""/>
          </Grid.ColumnDefinitions>

          <Border Grid.Column=""0"" Style=""{StaticResource CardStyle}"" Padding=""12,10"">
            <DockPanel LastChildFill=""True"">
              <TextBlock x:Name=""TxtKeysListTitle"" DockPanel.Dock=""Top"" Text=""🔑 FREIE KEYS"" Style=""{StaticResource CardTitleStyle}""/>
              <ListBox x:Name=""ListKeysView"" Background=""#16161D"" BorderBrush=""#323242"" Foreground=""#ECECF4"" FontFamily=""Consolas"" FontSize=""12""/>
            </DockPanel>
          </Border>

          <Border Grid.Column=""2"" Style=""{StaticResource CardStyle}"" Padding=""12,10"">
            <DockPanel LastChildFill=""False"">
              <StackPanel DockPanel.Dock=""Top"">
                <TextBlock Text=""🚀 MANUELLE AUSGABE &amp; WHISPER"" Tag=""i18n:t2_man_title"" Style=""{StaticResource CardTitleStyle}""/>
                <Border Height=""1"" Background=""#30303E"" Margin=""0,0,0,10""/>

                <TextBlock Text=""Twitch-Username (Login) für manuelle Ausgabe:"" Tag=""i18n:t2_man_user"" Style=""{StaticResource HintStyle}"" Margin=""0,0,0,4""/>
                <TextBox x:Name=""TxtManualUser"" Style=""{StaticResource DarkTextBox}"" Margin=""0,0,0,8""/>
                <Button x:Name=""BtnManualGiveSelected"" Content=""🎁 Ausgewählten / Zufälligen Key whispern"" Tag=""i18n:t2_btn_give"" Style=""{StaticResource PrimaryButton}"" Margin=""0,0,0,12""/>

                <Border Height=""1"" Background=""#30303E"" Margin=""0,0,0,12""/>
                <TextBlock Text=""KEY-AKTIONEN &amp; CLAIM-LOG"" Tag=""i18n:t2_act_title"" Style=""{StaticResource CardTitleStyle}""/>
                <TextBlock x:Name=""TxtSelectedKeyDetail"" Text=""Wähle links einen Eintrag aus."" Style=""{StaticResource HintStyle}"" Margin=""0,0,0,10""/>
                <Button x:Name=""BtnResendWhisper"" Content=""🔁 Whisper erneut senden (Claim-Log)"" Tag=""i18n:t2_btn_resend"" Style=""{StaticResource GreenButton}"" Margin=""0,0,0,8""/>
                <Button x:Name=""BtnReleaseKey"" Content=""🔓 Key wieder freigeben"" Tag=""i18n:t2_btn_release"" Style=""{StaticResource AmberButton}"" Margin=""0,0,0,8"" ToolTip=""Entfernt User &amp; Used in Excel sowie die Sperre im Ledger, sodass der Key wieder frei ist.""/>
                <Button x:Name=""BtnReraffleKey"" Content=""🎲 Key erneut verlosen"" Tag=""i18n:t2_btn_reraffle"" Style=""{StaticResource PrimaryButton}"" ToolTip=""Gibt den Key (falls vergeben) wieder frei und setzt ihn als nächsten Giveaway-Preis (oder gibt ihn direkt an den oben eingetragenen User aus).""/>
              </StackPanel>

              <TextBlock DockPanel.Dock=""Bottom"" Text=""Hinweis: Alle ausgegebenen Keys werden lokal in claim_history.json protokolliert."" Tag=""i18n:t2_log_hint"" Style=""{StaticResource HintStyle}""/>
            </DockPanel>
          </Border>
        </Grid>
      </Grid>

      <!-- TAB 3: SPRACHE & TEXTE -->
      <DockPanel x:Name=""TabPanel2"" Visibility=""Collapsed"">
        <Border DockPanel.Dock=""Top"" Style=""{StaticResource CardStyle}"" Padding=""14,10"" Margin=""0,0,0,14"">
          <DockPanel>
            <StackPanel Orientation=""Horizontal"" VerticalAlignment=""Center"">
              <TextBlock Text=""Sprache (excelLanguage):"" Tag=""i18n:lang_lbl"" FontWeight=""SemiBold"" VerticalAlignment=""Center"" Margin=""0,0,12,0""/>
              <ComboBox x:Name=""CmbLang"" Style=""{StaticResource DarkComboBox}"" Width=""200"" Height=""32""/>
            </StackPanel>
            <StackPanel Orientation=""Horizontal"" HorizontalAlignment=""Right"">
              <Button x:Name=""BtnLoadTemplate"" Content=""📋 Vorlage übernehmen"" Tag=""i18n:lang_btn_tpl"" Style=""{StaticResource DarkButton}"" Margin=""0,0,8,0""/>
              <Button x:Name=""BtnResetTexts"" Content=""↺ Custom-Texte leeren"" Tag=""i18n:lang_btn_reset"" Style=""{StaticResource DarkButton}""/>
            </StackPanel>
          </DockPanel>
        </Border>

        <Grid>
          <Grid.ColumnDefinitions>
            <ColumnDefinition Width=""290""/>
            <ColumnDefinition Width=""14""/>
            <ColumnDefinition Width=""*""/>
          </Grid.ColumnDefinitions>

          <Border Grid.Column=""0"" Style=""{StaticResource CardStyle}"">
            <DockPanel>
              <TextBlock DockPanel.Dock=""Top"" Text=""📂 NACHRICHTEN-KEYS"" Tag=""i18n:lang_keys_title"" Style=""{StaticResource CardTitleStyle}""/>
              <ListBox x:Name=""ListMsgs"" Background=""#17171E"" Foreground=""#E8E8F4"" BorderBrush=""#3A3A4C"" BorderThickness=""1"" Padding=""4""/>
            </DockPanel>
          </Border>

          <Border Grid.Column=""2"" Style=""{StaticResource CardStyle}"">
            <DockPanel LastChildFill=""False"">
              <TextBlock x:Name=""LblEditKey"" DockPanel.Dock=""Top"" Text=""✏️ EDITOR"" Style=""{StaticResource CardTitleStyle}""/>
              <TextBox x:Name=""TxtMsgEditor"" DockPanel.Dock=""Top"" Style=""{StaticResource DarkTextBox}"" Height=""110"" TextWrapping=""Wrap"" AcceptsReturn=""True"" VerticalContentAlignment=""Top"" VerticalScrollBarVisibility=""Auto"" Margin=""0,0,0,10""/>
              <TextBlock DockPanel.Dock=""Top"" Text=""Klickbare Platzhalter (fügt an Cursor-Position ein):"" Tag=""i18n:lang_placeholders_hint"" Style=""{StaticResource HintStyle}"" Margin=""0,0,0,6""/>
              <WrapPanel x:Name=""WrapChips"" DockPanel.Dock=""Top"" Margin=""0,0,0,10""/>
              <Border DockPanel.Dock=""Bottom"" Background=""#17171E"" BorderBrush=""#3E3E54"" BorderThickness=""1"" CornerRadius=""6"" Padding=""12,10"">
                <TextBlock x:Name=""TxtMsgPreview"" Foreground=""#C4C4DC"" FontSize=""12.5"" TextWrapping=""Wrap"" LineHeight=""19""/>
              </Border>
            </DockPanel>
          </Border>
        </Grid>
      </DockPanel>

      <!-- TAB 4: UPDATE & KANAL -->
      <Grid x:Name=""TabPanel3"" Visibility=""Collapsed"">
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width=""*""/>
          <ColumnDefinition Width=""16""/>
          <ColumnDefinition Width=""*""/>
        </Grid.ColumnDefinitions>

        <Border Grid.Column=""0"" Style=""{StaticResource CardStyle}"">
          <StackPanel>
            <TextBlock Text=""📡 UPDATE-KANAL &amp; AUTOMATIK"" Tag=""i18n:upd_chan_title"" Style=""{StaticResource CardTitleStyle}""/>
            <Border Height=""1"" Background=""#30303E"" Margin=""0,0,0,12""/>

            <Border x:Name=""BdChanStable"" Background=""#17171E"" BorderBrush=""#323242"" BorderThickness=""1.5"" CornerRadius=""6"" Padding=""12,10"" Margin=""0,0,0,10"">
              <StackPanel>
                <RadioButton x:Name=""RbChanStable"" GroupName=""UpdChan"" Content=""📦 Stable (GitHub-Releases)"" Tag=""i18n:upd_stable_radio"" Style=""{StaticResource DarkRadio}""/>
                <TextBlock Text=""Stabile Releases von main."" Tag=""i18n:upd_stable_hint"" Style=""{StaticResource HintStyle}"" Margin=""24,4,0,0""/>
              </StackPanel>
            </Border>

            <Border x:Name=""BdChanDev"" Background=""#17171E"" BorderBrush=""#9146FF"" BorderThickness=""1.5"" CornerRadius=""6"" Padding=""12,10"" Margin=""0,0,0,14"">
              <StackPanel>
                <RadioButton x:Name=""RbChanDev"" GroupName=""UpdChan"" Content=""🧪 Dev / Beta (dev-Branch)"" Tag=""i18n:upd_dev_radio"" Style=""{StaticResource DarkRadio}""/>
                <TextBlock Text=""Neueste Builds direkt vom dev-Branch."" Tag=""i18n:upd_dev_hint"" Style=""{StaticResource HintStyle}"" Margin=""24,4,0,0""/>
              </StackPanel>
            </Border>

            <CheckBox x:Name=""ChkAutoUpd"" Content=""Automatisch auf Updates prüfen (alle 24h)"" Tag=""i18n:upd_auto_chk"" Style=""{StaticResource DarkCheckBox}"" Margin=""0,0,0,10""/>
            <CheckBox x:Name=""ChkNotifyChat"" Content=""Bei neuem Update im Twitch-Chat benachrichtigen"" Tag=""i18n:upd_notify_chk"" Style=""{StaticResource DarkCheckBox}"" Margin=""0,0,0,14""/>

            <Border Height=""1"" Background=""#30303E"" Margin=""0,0,0,12""/>
            <TextBlock Text=""🔑 GITHUB-TOKEN (OPTIONAL, DPAPI-VERSCHLÜSSELT)"" Tag=""i18n:upd_tok_title"" Style=""{StaticResource CardTitleStyle}""/>
            <TextBlock x:Name=""TxtTokenStatus"" Text=""Status: wird geprüft..."" Style=""{StaticResource HintStyle}"" Margin=""0,0,0,6""/>
            <PasswordBox x:Name=""PwdGitHubToken"" Background=""#17171E"" Foreground=""#F0F0F8"" BorderBrush=""#3A3A4C"" BorderThickness=""1"" Padding=""8,5"" CaretBrush=""#F0F0F8"" Margin=""0,0,0,8""/>
            <Grid>
              <Grid.ColumnDefinitions><ColumnDefinition Width=""*""/><ColumnDefinition Width=""8""/><ColumnDefinition Width=""Auto""/></Grid.ColumnDefinitions>
              <Button x:Name=""BtnSaveToken"" Grid.Column=""0"" Content=""🔒 Token verschlüsselt speichern"" Tag=""i18n:upd_tok_save"" Style=""{StaticResource DarkButton}""/>
              <Button x:Name=""BtnClearToken"" Grid.Column=""2"" Content=""🗑️ Entfernen"" Tag=""i18n:upd_tok_clear"" Style=""{StaticResource DangerButton}""/>
            </Grid>
          </StackPanel>
        </Border>

        <Border Grid.Column=""2"" Style=""{StaticResource CardStyle}"">
          <DockPanel LastChildFill=""False"">
            <StackPanel DockPanel.Dock=""Top"">
              <TextBlock Text=""🚀 UPDATE-STEUERUNG"" Tag=""i18n:upd_ctrl_title"" Style=""{StaticResource CardTitleStyle}""/>
              <Border Height=""1"" Background=""#30303E"" Margin=""0,0,0,12""/>

              <Border x:Name=""BdUpdBanner"" Background=""#2E2414"" BorderBrush=""#F59E0B"" BorderThickness=""1.5"" CornerRadius=""6"" Padding=""12,10"" Margin=""0,0,0,12"">
                <StackPanel>
                  <TextBlock Text=""Installierte Version:"" Tag=""i18n:upd_installed_lbl"" Style=""{StaticResource HintStyle}""/>
                  <TextBlock x:Name=""TxtUpdBannerVer"" Text=""v1.0.0-dev (dev)"" FontSize=""15"" FontWeight=""Bold"" Foreground=""#FCD34D"" Margin=""0,2,0,4""/>
                  <TextBlock x:Name=""TxtUpdBannerRemote"" Text=""Remote-Version: wird geprüft..."" Foreground=""#FCD34D"" FontSize=""12"" Margin=""0,0,0,2""/>
                  <TextBlock x:Name=""TxtUpdBannerStatus"" Text=""Automatischer Abgleich mit GitHub läuft..."" Foreground=""#FDE68A"" FontSize=""12"" TextWrapping=""Wrap""/>
                </StackPanel>
              </Border>

              <Button x:Name=""BtnCheckNow"" Content=""🔍 Jetzt auf Updates prüfen"" Tag=""i18n:upd_btn_check"" Style=""{StaticResource DarkButton}"" Margin=""0,0,0,8""/>
              <Button x:Name=""BtnDlUpdate"" Content=""⬇️ Update herunterladen (update.sb)"" Tag=""i18n:upd_btn_dl"" Style=""{StaticResource PrimaryButton}"" Margin=""0,0,0,8""/>
              <Button x:Name=""BtnRollback"" Content=""⏪ Rollback auf letztes Stable-Release"" Tag=""i18n:upd_btn_rb"" Style=""{StaticResource AmberButton}"" Margin=""0,0,0,8""/>
              <Button x:Name=""BtnOpenUpdDir"" Content=""📂 Update-Ordner öffnen"" Tag=""i18n:upd_btn_open"" Style=""{StaticResource DarkButton}""/>
            </StackPanel>

            <TextBlock DockPanel.Dock=""Bottom"" Text=""Ablage: plugins\sbot_excel_key_manager\updates\&lt;ver|dev-sha&gt;\update.sb"" Style=""{StaticResource HintStyle}""/>
          </DockPanel>
        </Border>
      </Grid>

      <!-- TAB 5: SYSTEM & STATUS (LINKS: LIVE-STATUS, RECHTS: DIAGNOSE & ABLAGE) -->
      <Grid x:Name=""TabPanel4"" Visibility=""Collapsed"">
        <Grid.ColumnDefinitions>
          <ColumnDefinition Width=""*""/>
          <ColumnDefinition Width=""16""/>
          <ColumnDefinition Width=""*""/>
        </Grid.ColumnDefinitions>

        <Border Grid.Column=""0"" Style=""{StaticResource CardStyle}"">
          <DockPanel LastChildFill=""False"">
            <StackPanel DockPanel.Dock=""Top"">
              <DockPanel Margin=""0,0,0,8"">
                <TextBlock Text=""📡 LIVE-STATUS &amp; WARTUNG (3s AUTO-REFRESH)"" Tag=""i18n:sys_live_title"" Foreground=""#D7C2FF"" FontWeight=""Bold"" FontSize=""12.5"" VerticalAlignment=""Center""/>
                <StackPanel DockPanel.Dock=""Right"" Orientation=""Horizontal"" HorizontalAlignment=""Right"" VerticalAlignment=""Center"">
                  <Ellipse x:Name=""EllLiveDot"" Width=""8"" Height=""8"" Fill=""#22C55E"" Margin=""0,0,6,0""/>
                  <TextBlock x:Name=""TxtLiveBadge"" Text=""BEREIT"" Foreground=""#4ADE80"" FontSize=""11.5"" FontWeight=""Bold""/>
                </StackPanel>
              </DockPanel>
              <Border Height=""1"" Background=""#30303E"" Margin=""0,0,0,12""/>

              <Border Background=""#17171E"" BorderBrush=""#3E3E54"" BorderThickness=""1"" CornerRadius=""6"" Padding=""12,10"" Margin=""0,0,0,14"">
                <TextBlock x:Name=""TxtLiveBox"" Foreground=""#E8E8F4"" FontSize=""12.5"" TextWrapping=""Wrap"" LineHeight=""20""/>
              </Border>

              <Button x:Name=""BtnReloadSettings"" Content=""🔄 settings.json von Disk neu laden"" Tag=""i18n:sys_btn_reload"" Style=""{StaticResource DarkButton}"" Margin=""0,0,0,9""/>
              <Button x:Name=""BtnOpenGitHub"" Content=""🌐 GitHub-Repository öffnen"" Tag=""i18n:sys_btn_github"" Style=""{StaticResource DarkButton}""/>
            </StackPanel>

            <TextBlock DockPanel.Dock=""Bottom"" Text=""Hinweis: Änderungen werden nach Klick auf „Speichern“ sofort von allen laufenden Actions übernommen."" Tag=""i18n:sys_save_hint"" Style=""{StaticResource HintStyle}""/>
          </DockPanel>
        </Border>

        <Border Grid.Column=""2"" Style=""{StaticResource CardStyle}"">
          <DockPanel LastChildFill=""False"">
            <StackPanel DockPanel.Dock=""Top"">
              <TextBlock Text=""🛠️ DIAGNOSE, DEBUG &amp; ABLAGE"" Tag=""i18n:sys_diag_title"" Style=""{StaticResource CardTitleStyle}""/>
              <Border Height=""1"" Background=""#30303E"" Margin=""0,0,0,12""/>

              <CheckBox x:Name=""ChkDebug"" Content=""Erweitertes Debug-Logging im Streamer.bot-Log aktivieren"" Tag=""i18n:sys_debug_chk"" Style=""{StaticResource DarkCheckBox}"" Margin=""0,0,0,14""/>

              <Border Background=""#17171E"" BorderBrush=""#3E3E54"" BorderThickness=""1"" CornerRadius=""6"" Padding=""12,10"" Margin=""0,0,0,14"">
                <TextBlock Text=""💾 Einheitliche Plugin-Ablagestruktur:&#10;• settings.json: plugins\sbot_excel_key_manager\data\settings.json&#10;• Auto-Backups: plugins\sbot_excel_key_manager\data\backups\ (letzte 10)&#10;• Excel-Backups: plugins\sbot_excel_key_manager\data\xlsx_backups\&#10;• Claim-Log &amp; Queue: plugins\sbot_excel_key_manager\data\&#10;• Updates: plugins\sbot_excel_key_manager\updates\&lt;ver|dev-sha&gt;\&#10;• GitHub Token: plugins\sbot_excel_key_manager\data\github_token.txt"" Style=""{StaticResource HintStyle}"" LineHeight=""18""/>
              </Border>
            </StackPanel>

            <StackPanel DockPanel.Dock=""Bottom"">
              <Grid Margin=""0,0,0,8"">
                <Grid.ColumnDefinitions><ColumnDefinition Width=""*""/><ColumnDefinition Width=""10""/><ColumnDefinition Width=""*""/></Grid.ColumnDefinitions>
                <Button x:Name=""BtnOpenPluginDir"" Grid.Column=""0"" Content=""📂 Plugin-Ordner"" Tag=""i18n:sys_btn_plugin_dir"" Style=""{StaticResource DarkButton}""/>
                <Button x:Name=""BtnOpenDataDir"" Grid.Column=""2"" Content=""📁 Data-Ordner"" Tag=""i18n:sys_btn_data_dir"" Style=""{StaticResource DarkButton}""/>
              </Grid>
              <Grid>
                <Grid.ColumnDefinitions><ColumnDefinition Width=""*""/><ColumnDefinition Width=""10""/><ColumnDefinition Width=""*""/></Grid.ColumnDefinitions>
                <Button x:Name=""BtnOpenBackupsDir"" Grid.Column=""0"" Content=""🗂️ Backups-Ordner"" Tag=""i18n:sys_btn_backups_dir"" Style=""{StaticResource DarkButton}""/>
                <Button x:Name=""BtnMigrate"" Grid.Column=""2"" Content=""📋 Legacy-Migration"" Tag=""i18n:sys_btn_migrate"" Style=""{StaticResource AmberButton}""/>
              </Grid>
            </StackPanel>
          </DockPanel>
        </Border>
      </Grid>

      <!-- TAB 6: CHANGELOG -->
      <Grid x:Name=""TabPanel5"" Visibility=""Collapsed"">
        <Border Style=""{StaticResource CardStyle}"">
          <DockPanel LastChildFill=""True"">
            <DockPanel DockPanel.Dock=""Top"" Margin=""0,0,0,8"">
              <TextBlock Text=""📜 LETZTE FIXES &amp; ÄNDERUNGEN (GITHUB)"" Tag=""i18n:chg_title"" Foreground=""#D7C2FF"" FontWeight=""Bold"" FontSize=""12.5"" VerticalAlignment=""Center""/>
              <StackPanel DockPanel.Dock=""Right"" Orientation=""Horizontal"" HorizontalAlignment=""Right"">
                <Button x:Name=""BtnLogDev"" Content=""🧪 Dev-Commits"" Tag=""i18n:chg_btn_dev"" Style=""{StaticResource DarkButton}"" Padding=""10,5"" Margin=""0,0,6,0""/>
                <Button x:Name=""BtnLogStable"" Content=""📦 Releases"" Tag=""i18n:chg_btn_stable"" Style=""{StaticResource DarkButton}"" Padding=""10,5"" Margin=""0,0,10,0""/>
                <Button x:Name=""BtnLogRefresh"" Content=""🔄 Aktualisieren"" Tag=""i18n:chg_btn_refresh"" Style=""{StaticResource DarkButton}"" Padding=""10,5"" Margin=""0,0,6,0""/>
                <Button x:Name=""BtnLogOpenGitHub"" Content=""🌐 Auf GitHub öffnen"" Tag=""i18n:chg_btn_github"" Style=""{StaticResource DarkButton}"" Padding=""10,5""/>
              </StackPanel>
            </DockPanel>
            <Border DockPanel.Dock=""Top"" Height=""1"" Background=""#30303E"" Margin=""0,0,0,10""/>
            <TextBlock x:Name=""TxtChangelogMeta"" DockPanel.Dock=""Top"" Text=""Klicke auf „Aktualisieren“ oder wechsle die Ansicht, um die letzten Fixes aus GitHub zu laden."" Tag=""i18n:chg_meta_init"" Style=""{StaticResource HintStyle}"" Margin=""0,0,0,10""/>
            <ScrollViewer VerticalScrollBarVisibility=""Auto"" HorizontalScrollBarVisibility=""Disabled"">
              <StackPanel x:Name=""PnlChangelogList"" Margin=""0,0,4,0""/>
            </ScrollViewer>
          </DockPanel>
        </Border>
      </Grid>
    </Grid>
  </DockPanel>
</Window>";
    }

    private Window BuildSettingsWindow()
    {
        Window win = (Window)XamlReader.Parse(BuildSettingsXaml());
        PluginSettings working = LoadSettings().Clone();
        DateTime lastKnownSettingsWriteUtc = HasSettingsFile() ? File.GetLastWriteTimeUtc(GetSettingsFilePath()) : DateTime.MinValue;

        win.Title = $"Excel Key Manager Settings — v{ScriptVersion} ({working.UpdateChannel.ToUpperInvariant()})";
        ImageSource iconImg = CreatePluginWindowIcon();
        if (iconImg != null) win.Icon = iconImg;
        win.SourceInitialized += delegate
        {
            TryEnableDarkTitleBar(new WindowInteropHelper(win).Handle);
        };

        Func<byte, byte, byte, SolidColorBrush> brush = delegate (byte r, byte g, byte b)
        {
            return new SolidColorBrush(Color.FromRgb(r, g, b));
        };

        // Header & Footer
        var txtVerBadge = (TextBlock)win.FindName("TxtVerBadge");
        var bdChanBadge = (Border)win.FindName("BdChanBadge");
        var txtChanBadge = (TextBlock)win.FindName("TxtChanBadge");
        var ellStatusDot = (System.Windows.Shapes.Ellipse)win.FindName("EllStatusDot");
        var txtStatus = (TextBlock)win.FindName("TxtStatus");
        var btnDefaults = (Button)win.FindName("BtnDefaults");
        var btnCancel = (Button)win.FindName("BtnCancel");
        var btnSave = (Button)win.FindName("BtnSave");

        // Navigation
        var navBtns = new Button[]
        {
            (Button)win.FindName("NavBtn0"),
            (Button)win.FindName("NavBtn1"),
            (Button)win.FindName("NavBtn2"),
            (Button)win.FindName("NavBtn3"),
            (Button)win.FindName("NavBtn4"),
            (Button)win.FindName("NavBtn5")
        };
        var tabPanels = new UIElement[]
        {
            (UIElement)win.FindName("TabPanel0"),
            (UIElement)win.FindName("TabPanel1"),
            (UIElement)win.FindName("TabPanel2"),
            (UIElement)win.FindName("TabPanel3"),
            (UIElement)win.FindName("TabPanel4"),
            (UIElement)win.FindName("TabPanel5")
        };

        bool isWindowClosed = false;
        string currentUiLang = ResolveGuiLanguage(working.Language);
        Action<string> applyGuiLanguage = null;
        Action onChangelogTabSelected = null;
        Action onKeysTabSelected = null;

        Action<string, SolidColorBrush> setStatus = delegate (string msg, SolidColorBrush dotColor)
        {
            txtStatus.Text = msg;
            if (ellStatusDot != null && dotColor != null)
                ellStatusDot.Fill = dotColor;
        };

        // Tab 1 Fluid Cards & Controls
        var tab1SubBtns = new Button[] { (Button)win.FindName("Tab1SubBtn0"), (Button)win.FindName("Tab1SubBtn1") };
        var tab1SubPanel0 = (ScrollViewer)win.FindName("Tab1SubPanel0");
        var tab1Wrap0 = (WrapPanel)win.FindName("Tab1Wrap0");
        var tab1SubPanel1 = (UIElement)win.FindName("Tab1SubPanel1");
        var tab1SubPanels = new UIElement[] { tab1SubPanel0, tab1SubPanel1 };

        ReplaceWrapPanelWithMasonry(tab1SubPanel0, tab1Wrap0, 340.0, 3, 14.0);

        var txtExcelPath = (TextBox)win.FindName("TxtExcelPath");
        var btnBrowseExcel = (Button)win.FindName("BtnBrowseExcel");
        var txtSheetName = (TextBox)win.FindName("TxtSheetName");
        var txtHeaderRow = (TextBox)win.FindName("TxtHeaderRow");
        var txtMaxXlsxBackups = (TextBox)win.FindName("TxtMaxXlsxBackups");
        var btnTestExcel = (Button)win.FindName("BtnTestExcel");
        var txtExcelTestResult = (TextBlock)win.FindName("TxtExcelTestResult");

        var chkAutoHeader = (CheckBox)win.FindName("ChkAutoHeader");
        var txtColKeys = (TextBox)win.FindName("TxtColKeys");
        var txtColGame = (TextBox)win.FindName("TxtColGame");
        var txtColPlatform = (TextBox)win.FindName("TxtColPlatform");
        var txtColUser = (TextBox)win.FindName("TxtColUser");
        var txtColUsed = (TextBox)win.FindName("TxtColUsed");
        var txtUsedMarker = (TextBox)win.FindName("TxtUsedMarker");

        var cmbSelectionMode = (ComboBox)win.FindName("CmbSelectionMode");
        var txtPickCommand = (TextBox)win.FindName("TxtPickCommand");
        var txtPickTimeout = (TextBox)win.FindName("TxtPickTimeout");
        var chkPickTimeoutRandom = (CheckBox)win.FindName("ChkPickTimeoutRandom");
        var chkModPickOverride = (CheckBox)win.FindName("ChkModPickOverride");

        var cmbWhisperAccount = (ComboBox)win.FindName("CmbWhisperAccount");
        var chkChatConfirm = (CheckBox)win.FindName("ChkChatConfirm");
        var chkMaskKeysLog = (CheckBox)win.FindName("ChkMaskKeysLog");
        var chkSbotGiveaway = (CheckBox)win.FindName("ChkSbotGiveaway");

        cmbSelectionMode.Items.Add("Auto: Spielname matchen → Zufälliger freier Key");
        cmbSelectionMode.Items.Add("Auto: Spielname matchen → Nächster freier Key (FIFO)");
        cmbSelectionMode.Items.Add("Number-Pick: Gewinner wählt Zahl (1 bis N freie Keys)");

        cmbWhisperAccount.Items.Add("Broadcaster-Account (Standard, bot=false)");
        cmbWhisperAccount.Items.Add("Twitch Bot-Account (bot=true)");

        Action refreshCompanionStatus = delegate
        {
            bool hasGiveaway = IsCompanionPluginInstalled("sbot_giveaway");
            if (hasGiveaway)
            {
                chkSbotGiveaway.IsEnabled = true;
                chkSbotGiveaway.Opacity = 1.0;
                chkSbotGiveaway.Content = "sbot_giveaway Begleit-Integration aktivieren";
                chkSbotGiveaway.ToolTip = "sbot_giveaway wurde im plugins-Ordner erkannt.";
            }
            else
            {
                chkSbotGiveaway.IsEnabled = false;
                chkSbotGiveaway.Opacity = 0.45;
                chkSbotGiveaway.IsChecked = false;
                chkSbotGiveaway.Content = "sbot_giveaway Begleit-Integration (nicht installiert)";
                chkSbotGiveaway.ToolTip = "Optionales Begleit-Plugin 'sbot_giveaway' nicht unter plugins\\sbot_giveaway\\ gefunden.";
            }
        };

        // Tab 1 Sub-Tab 1: Live Variables Editor
        var cmbVarCat = (ComboBox)win.FindName("CmbVarCat");
        var txtVarSearch = (TextBox)win.FindName("TxtVarSearch");
        var btnVarReload = (Button)win.FindName("BtnVarReload");
        var listPluginVars = (ListBox)win.FindName("ListPluginVars");
        var txtVarSelKey = (TextBlock)win.FindName("TxtVarSelKey");
        var txtVarSelDesc = (TextBlock)win.FindName("TxtVarSelDesc");
        var pnlVarEditInt = (StackPanel)win.FindName("PnlVarEditInt");
        var txtVarIntVal = (TextBox)win.FindName("TxtVarIntVal");
        var btnVarMinus10 = (Button)win.FindName("BtnVarMinus10");
        var btnVarMinus1 = (Button)win.FindName("BtnVarMinus1");
        var btnVarPlus1 = (Button)win.FindName("BtnVarPlus1");
        var btnVarPlus10 = (Button)win.FindName("BtnVarPlus10");
        var btnVarZero = (Button)win.FindName("BtnVarZero");
        var pnlVarEditBool = (StackPanel)win.FindName("PnlVarEditBool");
        var btnVarBoolTrue = (Button)win.FindName("BtnVarBoolTrue");
        var btnVarBoolFalse = (Button)win.FindName("BtnVarBoolFalse");
        var pnlVarEditStr = (StackPanel)win.FindName("PnlVarEditStr");
        var txtVarStrVal = (TextBox)win.FindName("TxtVarStrVal");
        var btnVarApply = (Button)win.FindName("BtnVarApply");
        var btnVarReset = (Button)win.FindName("BtnVarReset");
        var btnVarUnset = (Button)win.FindName("BtnVarUnset");
        var txtCustomVarKey = (TextBox)win.FindName("TxtCustomVarKey");
        var cmbCustomVarType = (ComboBox)win.FindName("CmbCustomVarType");
        var txtCustomVarVal = (TextBox)win.FindName("TxtCustomVarVal");
        var btnCustomVarApply = (Button)win.FindName("BtnCustomVarApply");

        cmbCustomVarType.Items.Add("string");
        cmbCustomVarType.Items.Add("int");
        cmbCustomVarType.Items.Add("long");
        cmbCustomVarType.Items.Add("bool");
        cmbCustomVarType.SelectedIndex = 0;

        PluginVarDescriptor[] allVars = GetKnownPluginVariables();
        List<PluginVarDescriptor> filteredVars = new List<PluginVarDescriptor>();
        bool varBoolDraft = false;
        bool suppressVarCatChange = false;

        Action rebuildVarCategories = delegate
        {
            suppressVarCatChange = true;
            string prevCat = cmbVarCat.SelectedItem != null ? cmbVarCat.SelectedItem.ToString() : "Alle Kategorien";
            cmbVarCat.Items.Clear();
            cmbVarCat.Items.Add("Alle Kategorien");
            var seenCats = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < allVars.Length; i++)
            {
                string c = allVars[i].Category;
                if (!string.IsNullOrEmpty(c) && !seenCats.ContainsKey(c))
                {
                    seenCats[c] = true;
                    cmbVarCat.Items.Add(c);
                }
            }
            int catIdx = 0;
            for (int i = 0; i < cmbVarCat.Items.Count; i++)
            {
                if (string.Equals(cmbVarCat.Items[i].ToString(), prevCat, StringComparison.OrdinalIgnoreCase))
                {
                    catIdx = i;
                    break;
                }
            }
            cmbVarCat.SelectedIndex = catIdx;
            suppressVarCatChange = false;
        };
        rebuildVarCategories();

        Action<bool> updateBoolDraftUi = delegate (bool val)
        {
            varBoolDraft = val;
            btnVarBoolTrue.Opacity = val ? 1.0 : 0.45;
            btnVarBoolFalse.Opacity = val ? 0.45 : 1.0;
        };

        Action loadSelectedVarIntoEditor = delegate
        {
            int idx = listPluginVars.SelectedIndex;
            if (idx < 0 || idx >= filteredVars.Count) return;
            PluginVarDescriptor d = filteredVars[idx];
            string curVal = ReadLivePluginVariable(d.Key, d.Type, d.Persisted);
            string persistTag = d.Persisted ? "" : "  [TEMP]";
            txtVarSelKey.Text = d.Key + "  [" + d.Type.ToUpperInvariant() + "]" + persistTag;
            txtVarSelDesc.Text = d.Description;
            bool isNum = d.Type == "int" || d.Type == "long";
            pnlVarEditInt.Visibility = isNum ? Visibility.Visible : Visibility.Collapsed;
            pnlVarEditBool.Visibility = d.Type == "bool" ? Visibility.Visible : Visibility.Collapsed;
            pnlVarEditStr.Visibility = (!isNum && d.Type != "bool") ? Visibility.Visible : Visibility.Collapsed;
            if (isNum) txtVarIntVal.Text = string.IsNullOrEmpty(curVal) ? "0" : curVal;
            else if (d.Type == "bool") updateBoolDraftUi(string.Equals(curVal, "true", StringComparison.OrdinalIgnoreCase));
            else txtVarStrVal.Text = curVal;
        };

        Action<bool> refreshPluginVarsList = delegate (bool reloadDescriptors)
        {
            if (reloadDescriptors)
            {
                allVars = GetKnownPluginVariables();
                rebuildVarCategories();
            }
            string prevKey = (listPluginVars.SelectedIndex >= 0 && listPluginVars.SelectedIndex < filteredVars.Count)
                ? filteredVars[listPluginVars.SelectedIndex].Key : null;
            string cat = cmbVarCat.SelectedItem != null ? cmbVarCat.SelectedItem.ToString() : "Alle Kategorien";
            string q = (txtVarSearch.Text ?? "").Trim().ToLowerInvariant();
            filteredVars.Clear();
            listPluginVars.Items.Clear();
            int selIdx = -1;
            for (int i = 0; i < allVars.Length; i++)
            {
                PluginVarDescriptor d = allVars[i];
                if (cat != "Alle Kategorien" && !string.Equals(d.Category, cat, StringComparison.OrdinalIgnoreCase)) continue;
                if (!string.IsNullOrEmpty(q) &&
                    d.Key.ToLowerInvariant().IndexOf(q, StringComparison.Ordinal) < 0 &&
                    d.Description.ToLowerInvariant().IndexOf(q, StringComparison.Ordinal) < 0) continue;
                filteredVars.Add(d);
                string liveVal = ReadLivePluginVariable(d.Key, d.Type, d.Persisted);
                string shortVal = liveVal.Length > 28 ? (liveVal.Substring(0, 25) + "...") : liveVal;
                string tag = d.Type == "int" ? "[INT] " : (d.Type == "long" ? "[LONG]" : (d.Type == "bool" ? "[BOOL]" : "[STR] "));
                string tempTag = d.Persisted ? "" : "[TEMP] ";
                listPluginVars.Items.Add(tag + " " + tempTag + d.Key + "  =  " + (string.IsNullOrEmpty(shortVal) ? "\"\"" : shortVal));
                if (prevKey != null && string.Equals(prevKey, d.Key, StringComparison.OrdinalIgnoreCase))
                    selIdx = filteredVars.Count - 1;
            }
            if (selIdx >= 0) listPluginVars.SelectedIndex = selIdx;
            else if (listPluginVars.Items.Count > 0) listPluginVars.SelectedIndex = 0;
            loadSelectedVarIntoEditor();
        };

        Action<int> selectTab1Sub = delegate (int idx)
        {
            for (int i = 0; i < tab1SubPanels.Length; i++)
            {
                bool active = (i == idx);
                tab1SubPanels[i].Visibility = active ? Visibility.Visible : Visibility.Collapsed;
                tab1SubBtns[i].Background = active ? brush(46, 34, 72) : brush(42, 42, 56);
                tab1SubBtns[i].BorderBrush = active ? brush(145, 70, 255) : brush(66, 66, 86);
                tab1SubBtns[i].Foreground = active ? brush(215, 194, 255) : brush(220, 220, 235);
            }
            if (idx == 1) refreshPluginVarsList(true);
        };
        tab1SubBtns[0].Click += delegate { selectTab1Sub(0); };
        tab1SubBtns[1].Click += delegate { selectTab1Sub(1); };
        selectTab1Sub(0);

        cmbVarCat.SelectionChanged += delegate { if (!suppressVarCatChange) refreshPluginVarsList(false); };
        txtVarSearch.TextChanged += delegate { refreshPluginVarsList(false); };
        btnVarReload.Click += delegate { refreshPluginVarsList(true); setStatus("🔄 Alle Live-Variablen frisch geladen.", brush(34, 197, 94)); };
        listPluginVars.SelectionChanged += delegate { loadSelectedVarIntoEditor(); };

        Action<long> stepVarNum = delegate (long delta)
        {
            long cur;
            long.TryParse((txtVarIntVal.Text ?? "").Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out cur);
            txtVarIntVal.Text = (cur + delta).ToString(CultureInfo.InvariantCulture);
        };
        btnVarMinus10.Click += delegate { stepVarNum(-10); };
        btnVarMinus1.Click += delegate { stepVarNum(-1); };
        btnVarPlus1.Click += delegate { stepVarNum(1); };
        btnVarPlus10.Click += delegate { stepVarNum(10); };
        btnVarZero.Click += delegate { txtVarIntVal.Text = "0"; };
        btnVarBoolTrue.Click += delegate { updateBoolDraftUi(true); };
        btnVarBoolFalse.Click += delegate { updateBoolDraftUi(false); };

        btnVarApply.Click += delegate
        {
            int idx = listPluginVars.SelectedIndex;
            if (idx < 0 || idx >= filteredVars.Count) return;
            PluginVarDescriptor d = filteredVars[idx];
            bool isNum = d.Type == "int" || d.Type == "long";
            string raw = isNum ? txtVarIntVal.Text : (d.Type == "bool" ? (varBoolDraft ? "true" : "false") : txtVarStrVal.Text);
            string err;
            if (WriteLivePluginVariable(d.Key, d.Type, raw, d.Persisted, out err))
            {
                refreshPluginVarsList(false);
                setStatus("✅ Live gesetzt: " + d.Key + " = " + raw, brush(34, 197, 94));
            }
            else setStatus("⚠️ Fehler: " + err, brush(245, 158, 11));
        };
        btnVarReset.Click += delegate
        {
            int idx = listPluginVars.SelectedIndex;
            if (idx < 0 || idx >= filteredVars.Count) return;
            PluginVarDescriptor d = filteredVars[idx];
            string err;
            if (WriteLivePluginVariable(d.Key, d.Type, d.DefaultValue, d.Persisted, out err))
            {
                refreshPluginVarsList(false);
                setStatus("↺ Auf Standard zurückgesetzt: " + d.Key, brush(34, 197, 94));
            }
        };
        btnVarUnset.Click += delegate
        {
            int idx = listPluginVars.SelectedIndex;
            if (idx < 0 || idx >= filteredVars.Count) return;
            PluginVarDescriptor d = filteredVars[idx];
            try
            {
                CPH.UnsetGlobalVar(d.Key, d.Persisted);
                refreshPluginVarsList(false);
                setStatus("🗑️ Variable gelöscht: " + d.Key, brush(245, 158, 11));
            }
            catch (Exception ex) { setStatus("⚠️ Unset fehlgeschlagen: " + SanitizeLogText(ex.Message), brush(239, 68, 68)); }
        };
        btnCustomVarApply.Click += delegate
        {
            string k = (txtCustomVarKey.Text ?? "").Trim();
            string t = cmbCustomVarType.SelectedItem != null ? cmbCustomVarType.SelectedItem.ToString() : "string";
            string v = txtCustomVarVal.Text ?? "";
            string err;
            if (WriteLivePluginVariable(k, t, v, true, out err))
            {
                refreshPluginVarsList(true);
                setStatus("✅ Freie Variable gesetzt: " + k, brush(34, 197, 94));
            }
            else setStatus("⚠️ " + err, brush(245, 158, 11));
        };

        // Tab 2 Controls (Key-Verwaltung & Claim-Log)
        var txtKpiTotal = (TextBlock)win.FindName("TxtKpiTotal");
        var txtKpiAvail = (TextBlock)win.FindName("TxtKpiAvail");
        var txtKpiUsed = (TextBlock)win.FindName("TxtKpiUsed");
        var txtKpiPending = (TextBlock)win.FindName("TxtKpiPending");
        var cmbKeyViewFilter = (ComboBox)win.FindName("CmbKeyViewFilter");
        var txtKeySearch = (TextBox)win.FindName("TxtKeySearch");
        var chkShowRawKeys = (CheckBox)win.FindName("ChkShowRawKeys");
        var btnRefreshKeys = (Button)win.FindName("BtnRefreshKeys");
        var btnFlushPending = (Button)win.FindName("BtnFlushPending");
        var txtKeysListTitle = (TextBlock)win.FindName("TxtKeysListTitle");
        var listKeysView = (ListBox)win.FindName("ListKeysView");
        var txtManualUser = (TextBox)win.FindName("TxtManualUser");
        var btnManualGiveSelected = (Button)win.FindName("BtnManualGiveSelected");
        var txtSelectedKeyDetail = (TextBlock)win.FindName("TxtSelectedKeyDetail");
        var btnResendWhisper = (Button)win.FindName("BtnResendWhisper");
        var btnReleaseKey = (Button)win.FindName("BtnReleaseKey");
        var btnReraffleKey = (Button)win.FindName("BtnReraffleKey");

        cmbKeyViewFilter.Items.Add("Freie Keys (1 bis N)");
        cmbKeyViewFilter.Items.Add("Vergebene Keys");
        cmbKeyViewFilter.Items.Add("Claim-Log (History)");
        cmbKeyViewFilter.SelectedIndex = 0;

        KeyInventorySnapshot currentInv = null;
        List<KeyEntry> displayedKeys = new List<KeyEntry>();
        List<ClaimHistoryEntry> displayedHistory = new List<ClaimHistoryEntry>();

        Func<PluginSettings> captureDraftSettings = delegate
        {
            PluginSettings draft = working.Clone();
            draft.ExcelFilePath = (txtExcelPath.Text ?? "").Trim();
            draft.SheetName = (txtSheetName.Text ?? "").Trim();
            int hRow; if (int.TryParse((txtHeaderRow.Text ?? "").Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out hRow)) draft.HeaderRow = hRow;
            int maxBk; if (int.TryParse((txtMaxXlsxBackups.Text ?? "").Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out maxBk)) draft.MaxXlsxBackups = maxBk;
            draft.AutoHeaderMapping = chkAutoHeader.IsChecked == true;
            draft.ColKeys = NormalizeColumnLetter(txtColKeys.Text, "B");
            draft.ColGame = NormalizeColumnLetter(txtColGame.Text, "C");
            draft.ColPlatform = NormalizeColumnLetter(txtColPlatform.Text, "D");
            draft.ColUser = NormalizeColumnLetter(txtColUser.Text, "E");
            draft.ColUsed = NormalizeColumnLetter(txtColUsed.Text, "F");
            draft.UsedMarker = (txtUsedMarker.Text ?? "x").Trim();

            int modeIdx = cmbSelectionMode.SelectedIndex;
            draft.SelectionMode = modeIdx == 1 ? "auto_match_fifo" : (modeIdx == 2 ? "winner_pick_number" : "auto_match_random");
            draft.PickCommand = NormalizeCommandToken(txtPickCommand.Text, "!pick");
            int pickTo; if (int.TryParse((txtPickTimeout.Text ?? "").Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out pickTo)) draft.PickTimeoutSec = pickTo;
            draft.PickTimeoutAutoRandom = chkPickTimeoutRandom.IsChecked == true;
            draft.AllowModPickOverride = chkModPickOverride.IsChecked == true;
            draft.WhisperUseBotAccount = cmbWhisperAccount.SelectedIndex == 1;
            draft.SendChatConfirmation = chkChatConfirm.IsChecked == true;
            draft.MaskKeysInLog = chkMaskKeysLog.IsChecked == true;
            draft.SbotGiveawayIntegration = chkSbotGiveaway.IsChecked == true;
            return NormalizeSettings(draft);
        };

        Action renderKeyManagerList = delegate
        {
            int filterIdx = cmbKeyViewFilter.SelectedIndex;
            string q = (txtKeySearch.Text ?? "").Trim().ToLowerInvariant();
            bool showRaw = chkShowRawKeys.IsChecked == true;

            listKeysView.Items.Clear();
            displayedKeys.Clear();
            displayedHistory.Clear();

            int pendingCount = LoadPendingWrites().Count;
            txtKpiPending.Text = pendingCount.ToString(CultureInfo.InvariantCulture);

            if (currentInv != null && currentInv.Success)
            {
                txtKpiTotal.Text = currentInv.TotalKeys.ToString(CultureInfo.InvariantCulture);
                txtKpiAvail.Text = currentInv.AvailableCount.ToString(CultureInfo.InvariantCulture);
                txtKpiUsed.Text = currentInv.UsedCount.ToString(CultureInfo.InvariantCulture);
            }

            if (filterIdx == 2)
            {
                txtKeysListTitle.Text = "📜 CLAIM-LOG (LOKALES BACKUP)";
                List<ClaimHistoryEntry> hist = LoadClaimHistory();
                for (int i = 0; i < hist.Count; i++)
                {
                    ClaimHistoryEntry h = hist[i];
                    if (!string.IsNullOrEmpty(q) &&
                        (h.Game ?? "").ToLowerInvariant().IndexOf(q, StringComparison.Ordinal) < 0 &&
                        (h.WinnerDisplay ?? "").ToLowerInvariant().IndexOf(q, StringComparison.Ordinal) < 0 &&
                        (h.Platform ?? "").ToLowerInvariant().IndexOf(q, StringComparison.Ordinal) < 0)
                        continue;
                    displayedHistory.Add(h);
                    string kDisp = showRaw ? h.Key : MaskKey(h.Key);
                    string syncTag = h.ExcelSynced ? "Excel:OK" : "Excel:QUEUE";
                    string whTag = h.WhisperSent ? "Whisper:OK" : "Whisper:FAIL";
                    listKeysView.Items.Add($"[{FormatIsoLocalShort(h.TimestampUtc)}] {h.WinnerDisplay} | {h.Game} ({h.Platform}) | {kDisp} | {whTag} | {syncTag}");
                }
            }
            else
            {
                bool onlyAvail = (filterIdx == 0);
                txtKeysListTitle.Text = onlyAvail ? "🔑 FREIE KEYS (1 BIS N)" : "✅ VERGEBENE KEYS";
                if (currentInv != null && currentInv.Success)
                {
                    for (int i = 0; i < currentInv.AllEntries.Count; i++)
                    {
                        KeyEntry e = currentInv.AllEntries[i];
                        if (onlyAvail && !e.IsAvailable) continue;
                        if (!onlyAvail && e.IsAvailable) continue;
                        if (!string.IsNullOrEmpty(q) &&
                            (e.Game ?? "").ToLowerInvariant().IndexOf(q, StringComparison.Ordinal) < 0 &&
                            (e.Platform ?? "").ToLowerInvariant().IndexOf(q, StringComparison.Ordinal) < 0 &&
                            (e.User ?? "").ToLowerInvariant().IndexOf(q, StringComparison.Ordinal) < 0)
                            continue;
                        displayedKeys.Add(e);
                        string kDisp = string.IsNullOrEmpty(e.Key) ? "(kein Key)" : (showRaw ? e.Key : MaskKey(e.Key));
                        if (onlyAvail)
                            listKeysView.Items.Add($"#{e.AvailableNumber,-3} [Z{e.RowIndex}] {e.Game} ({e.Platform})  —  {kDisp}");
                        else
                            listKeysView.Items.Add($"[Z{e.RowIndex}] {e.Game} ({e.Platform})  |  User: {e.User}  |  Used: {e.Used}  |  {kDisp}");
                    }
                }
            }
        };

        Action reloadKeyInventoryUi = delegate
        {
            PluginSettings draft = captureDraftSettings();
            currentInv = LoadKeyInventory(draft);
            if (currentInv.Success)
            {
                txtExcelTestResult.Text = $"✅ Blatt '{currentInv.ResolvedSheetName}': {currentInv.AvailableCount} frei / {currentInv.UsedCount} verwendet";
                txtExcelTestResult.Foreground = brush(74, 222, 128);
            }
            else
            {
                txtExcelTestResult.Text = "⚠️ " + currentInv.ErrorMessage;
                txtExcelTestResult.Foreground = brush(251, 191, 36);
            }
            renderKeyManagerList();
        };

        btnBrowseExcel.Click += delegate
        {
            try
            {
                var dlg = new OpenFileDialog
                {
                    Title = "Excel-Key-Liste auswählen (.xlsx)",
                    Filter = "Excel-Arbeitsmappe (*.xlsx)|*.xlsx|Alle Dateien (*.*)|*.*"
                };
                if (dlg.ShowDialog() == true && !string.IsNullOrWhiteSpace(dlg.FileName))
                {
                    txtExcelPath.Text = dlg.FileName;
                    reloadKeyInventoryUi();
                }
            }
            catch (Exception ex) { setStatus("⚠️ Dateidialog-Fehler: " + SanitizeLogText(ex.Message), brush(245, 158, 11)); }
        };

        btnTestExcel.Click += delegate
        {
            reloadKeyInventoryUi();
            setStatus(txtExcelTestResult.Text, currentInv != null && currentInv.Success ? brush(34, 197, 94) : brush(245, 158, 11));
        };

        cmbKeyViewFilter.SelectionChanged += delegate { renderKeyManagerList(); };
        txtKeySearch.TextChanged += delegate { renderKeyManagerList(); };
        chkShowRawKeys.Checked += delegate { renderKeyManagerList(); };
        chkShowRawKeys.Unchecked += delegate { renderKeyManagerList(); };
        btnRefreshKeys.Click += delegate { reloadKeyInventoryUi(); setStatus("🔄 Excel-Bestand aktualisiert.", brush(34, 197, 94)); };

        btnFlushPending.Click += delegate
        {
            try
            {
                PluginSettings draft = captureDraftSettings();
                string summary = "";
                int flushed = Exclusive(() => FlushPendingWrites(draft, out summary));
                reloadKeyInventoryUi();
                setStatus("💾 " + summary, flushed > 0 ? brush(34, 197, 94) : brush(245, 158, 11));
            }
            catch (Exception ex)
            {
                MessageBox.Show(win, "Flush fehlgeschlagen: " + ex.Message, "Pending-Queue", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        };

        listKeysView.SelectionChanged += delegate
        {
            int idx = listKeysView.SelectedIndex;
            int filterIdx = cmbKeyViewFilter.SelectedIndex;
            if (filterIdx == 2 && idx >= 0 && idx < displayedHistory.Count)
            {
                ClaimHistoryEntry h = displayedHistory[idx];
                txtSelectedKeyDetail.Text = $"Gewinner: {h.WinnerDisplay} ({h.WinnerLogin})\nSpiel: {h.Game} ({h.Platform})\nWhisper: {(h.WhisperSent ? "OK" : "FEHLER")} ({h.WhisperAccount}) | Excel: {h.ExcelNote}";
            }
            else if (filterIdx != 2 && idx >= 0 && idx < displayedKeys.Count)
            {
                KeyEntry e = displayedKeys[idx];
                txtSelectedKeyDetail.Text = $"Zeile {e.RowIndex}: {e.Game} ({e.Platform})\nStatus: {(e.IsAvailable ? ("Frei (#" + e.AvailableNumber + ")") : ("Vergeben an " + e.User))}";
            }
            else
            {
                txtSelectedKeyDetail.Text = "Wähle links einen Eintrag aus.";
            }
        };

        btnManualGiveSelected.Click += delegate
        {
            string targetUser = (txtManualUser.Text ?? "").Trim();
            if (string.IsNullOrEmpty(targetUser))
            {
                MessageBox.Show(win, "Bitte zuerst einen Twitch-Usernamen (Login) eingeben.", "Manuelle Ausgabe", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
            PluginSettings draft = captureDraftSettings();
            int selectedRowIndex = -1;
            if (cmbKeyViewFilter.SelectedIndex == 0 && listKeysView.SelectedIndex >= 0 && listKeysView.SelectedIndex < displayedKeys.Count)
                selectedRowIndex = displayedKeys[listKeysView.SelectedIndex].RowIndex;

            ClaimHistoryEntry delivered = null;
            string errorMsg = null;
            try
            {
                delivered = Exclusive(() =>
                {
                    KeyInventorySnapshot inv = LoadKeyInventory(draft);
                    if (!inv.Success || inv.AvailableCount <= 0)
                    {
                        errorMsg = "Keine freien Keys verfügbar (" + (inv.ErrorMessage ?? "0 frei") + ").";
                        return null;
                    }

                    KeyEntry chosen = null;
                    if (selectedRowIndex > 0)
                    {
                        for (int i = 0; i < inv.AvailableEntries.Count; i++)
                        {
                            if (inv.AvailableEntries[i].RowIndex == selectedRowIndex)
                            {
                                chosen = inv.AvailableEntries[i];
                                break;
                            }
                        }
                    }
                    if (chosen == null)
                        chosen = SelectAutoKey(inv.AvailableEntries, "", "auto_match_random");

                    return DeliverKeyToWinner(draft, inv, chosen, targetUser, targetUser.ToLowerInvariant(), "", "manual_gui", chosen.AvailableNumber, draft.Language);
                });
            }
            catch (Exception ex)
            {
                errorMsg = "Ausgabe fehlgeschlagen: " + ex.Message;
            }

            if (delivered == null)
            {
                MessageBox.Show(win, errorMsg ?? "Keine freien Keys verfügbar.", "Manuelle Ausgabe", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }
            reloadKeyInventoryUi();
            setStatus($"🎁 Key für '{delivered.Game}' an {delivered.WinnerDisplay} ausgegeben (Whisper={(delivered.WhisperSent ? "OK" : "FAIL")}).", delivered.WhisperSent ? brush(34, 197, 94) : brush(245, 158, 11));
        };

        btnResendWhisper.Click += delegate
        {
            if (cmbKeyViewFilter.SelectedIndex != 2 || listKeysView.SelectedIndex < 0 || listKeysView.SelectedIndex >= displayedHistory.Count)
            {
                MessageBox.Show(win, "Bitte wechsle im Filter auf 'Claim-Log (History)' und wähle einen Eintrag zum Nachsenden aus.", "Whisper erneut senden", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            ClaimHistoryEntry h = displayedHistory[listKeysView.SelectedIndex];
            PluginSettings draft = captureDraftSettings();
            string msg = Msg("excelMsgWhisperKey", draft.Language)
                .Replace("%user%", h.WinnerDisplay)
                .Replace("%game%", h.Game)
                .Replace("%platform%", h.Platform)
                .Replace("%key%", h.Key)
                .Replace("%nr%", h.PickedNumber.ToString(CultureInfo.InvariantCulture))
                .Replace("%remaining%", GetGlobalStringRaw(VarAvailableKeysCount));

            bool ok = SendWhisperSafe(h.WinnerLogin, msg, draft.WhisperUseBotAccount);
            setStatus(ok ? $"🔁 Whisper erneut an {h.WinnerDisplay} gesendet." : $"⚠️ Whisper-Nachversand an {h.WinnerDisplay} fehlgeschlagen.", ok ? brush(34, 197, 94) : brush(239, 68, 68));
        };

        btnReleaseKey.Click += delegate
        {
            int filterIdx = cmbKeyViewFilter.SelectedIndex;
            int idx = listKeysView.SelectedIndex;
            if (idx < 0)
            {
                MessageBox.Show(win, "Bitte wähle zuerst links einen vergebenen Key oder einen Claim-Log-Eintrag aus.", "Key wieder freigeben", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            if (filterIdx == 0)
            {
                MessageBox.Show(win, "Der ausgewählte Key ist bereits frei.", "Key wieder freigeben", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            int rowIndex = 0;
            string keyVal = "";
            string gameVal = "";
            string prevUser = "";
            if (filterIdx == 1 && idx < displayedKeys.Count)
            {
                KeyEntry e = displayedKeys[idx];
                rowIndex = e.RowIndex;
                keyVal = e.Key;
                gameVal = e.Game;
                prevUser = e.User;
            }
            else if (filterIdx == 2 && idx < displayedHistory.Count)
            {
                ClaimHistoryEntry h = displayedHistory[idx];
                rowIndex = h.RowIndex;
                keyVal = h.Key;
                gameVal = h.Game;
                prevUser = h.WinnerDisplay;
            }
            else
            {
                return;
            }

            MessageBoxResult confirm = MessageBox.Show(
                win,
                $"Soll der Key für '{gameVal}' (Zeile {rowIndex}, bisheriger Gewinner: '{prevUser}') wirklich wieder freigegeben werden?\n\nUser und Used-Markierung werden in Excel geleert und die Ledger-Sperre wird entfernt.",
                "Key wieder freigeben",
                MessageBoxButton.YesNo,
                MessageBoxImage.Question);
            if (confirm != MessageBoxResult.Yes) return;

            PluginSettings draft = captureDraftSettings();
            KeyReleaseResult rel = null;
            string releaseErr = null;
            try
            {
                rel = Exclusive(() =>
                {
                    KeyInventorySnapshot inv = LoadKeyInventory(draft);
                    if (!inv.Success)
                    {
                        releaseErr = "Excel konnte nicht geladen werden: " + inv.ErrorMessage;
                        return null;
                    }
                    return ReleaseClaimedKey(draft, inv, rowIndex, keyVal, gameVal, prevUser);
                });
            }
            catch (Exception ex)
            {
                releaseErr = "Freigabe fehlgeschlagen: " + ex.Message;
            }

            if (rel == null)
            {
                MessageBox.Show(win, releaseErr ?? "Freigabe fehlgeschlagen.", "Key wieder freigeben", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            reloadKeyInventoryUi();
            setStatus((rel.ExcelSynced ? "🔓 " : "⏳ ") + rel.Message, rel.ExcelSynced ? brush(34, 197, 94) : brush(245, 158, 11));
        };

        btnReraffleKey.Click += delegate
        {
            int filterIdx = cmbKeyViewFilter.SelectedIndex;
            int idx = listKeysView.SelectedIndex;
            if (idx < 0)
            {
                MessageBox.Show(win, "Bitte wähle zuerst links einen Key (frei, vergeben oder Claim-Log) aus.", "Key erneut verlosen", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            int rowIndex = 0;
            string keyVal = "";
            string gameVal = "";
            string prevUser = "";
            bool currentlyUsed = false;

            if (filterIdx != 2 && idx < displayedKeys.Count)
            {
                KeyEntry e = displayedKeys[idx];
                rowIndex = e.RowIndex;
                keyVal = e.Key;
                gameVal = e.Game;
                prevUser = e.User;
                currentlyUsed = !e.IsAvailable;
            }
            else if (filterIdx == 2 && idx < displayedHistory.Count)
            {
                ClaimHistoryEntry h = displayedHistory[idx];
                rowIndex = h.RowIndex;
                keyVal = h.Key;
                gameVal = h.Game;
                prevUser = h.WinnerDisplay;
                currentlyUsed = true;
            }
            else
            {
                return;
            }

            PluginSettings draft = captureDraftSettings();
            string targetUser = (txtManualUser.Text ?? "").Trim();
            bool directDeliver = false;
            if (!string.IsNullOrEmpty(targetUser))
            {
                MessageBoxResult choice = MessageBox.Show(
                    win,
                    $"Key '{gameVal}' (Zeile {rowIndex}) erneut verlosen:\n\n" +
                    $"• JA: Key {(currentlyUsed ? "freigeben und " : "")}sofort an '{targetUser}' ausgeben & whispern.\n" +
                    $"• NEIN: Key {(currentlyUsed ? "freigeben, " : "")}pinnen und direkt ein Giveaway in sbot_giveaway starten.\n" +
                    "• ABBRECHEN: Keine Änderung.",
                    "Key erneut verlosen",
                    MessageBoxButton.YesNoCancel,
                    MessageBoxImage.Question);
                if (choice == MessageBoxResult.Cancel) return;
                directDeliver = (choice == MessageBoxResult.Yes);
            }
            else
            {
                MessageBoxResult confirm = MessageBox.Show(
                    win,
                    $"Soll der Key '{gameVal}' (Zeile {rowIndex}) {(currentlyUsed ? "wieder freigegeben, " : "")}gepinnt und direkt als Giveaway in sbot_giveaway gestartet werden?\n\nDer Gewinner erhält beim !claim exakt diesen Key.",
                    "Key erneut verlosen",
                    MessageBoxButton.YesNo,
                    MessageBoxImage.Question);
                if (confirm != MessageBoxResult.Yes) return;
            }

            KeyReleaseResult prep = null;
            ClaimHistoryEntry delivered = null;
            string reraffleErr = null;
            bool reloadAfterReleaseFailed = false;
            try
            {
                Exclusive(() =>
                {
                    KeyInventorySnapshot inv = LoadKeyInventory(draft);
                    if (!inv.Success)
                    {
                        reraffleErr = "Excel konnte nicht geladen werden: " + inv.ErrorMessage;
                        return false;
                    }

                    prep = PrepareKeyForReraffle(draft, inv, rowIndex, keyVal, gameVal, prevUser, currentlyUsed, !directDeliver);
                    if (!prep.Success)
                    {
                        reraffleErr = prep.Message;
                        return false;
                    }

                    if (directDeliver)
                    {
                        KeyInventorySnapshot invAfter = LoadKeyInventory(draft);
                        KeyEntry chosen = null;
                        if (invAfter.Success)
                        {
                            for (int i = 0; i < invAfter.AvailableEntries.Count; i++)
                            {
                                if (invAfter.AvailableEntries[i].RowIndex == rowIndex)
                                {
                                    chosen = invAfter.AvailableEntries[i];
                                    break;
                                }
                            }
                        }
                        if (chosen == null)
                        {
                            reloadAfterReleaseFailed = true;
                            return false;
                        }
                        delivered = DeliverKeyToWinner(draft, invAfter, chosen, targetUser, targetUser.ToLowerInvariant(), "", "reraffle_gui", chosen.AvailableNumber, draft.Language);
                    }
                    return true;
                });
            }
            catch (Exception ex)
            {
                reraffleErr = "Erneute Verlosung fehlgeschlagen: " + ex.Message;
            }

            if (!string.IsNullOrEmpty(reraffleErr))
            {
                MessageBox.Show(win, reraffleErr, "Key erneut verlosen", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            if (directDeliver)
            {
                if (reloadAfterReleaseFailed || delivered == null)
                {
                    reloadKeyInventoryUi();
                    setStatus("⚠️ Key konnte nach Freigabe nicht erneut geladen werden (evtl. Excel gesperrt).", brush(245, 158, 11));
                    return;
                }
                reloadKeyInventoryUi();
                setStatus($"🎲 Key '{delivered.Game}' erneut verlost an {delivered.WinnerDisplay} (Whisper={(delivered.WhisperSent ? "OK" : "FAIL")}).", delivered.WhisperSent ? brush(34, 197, 94) : brush(245, 158, 11));
            }
            else if (prep != null)
            {
                reloadKeyInventoryUi();
                setStatus("🎲 " + prep.Message, prep.ExcelSynced ? brush(34, 197, 94) : brush(245, 158, 11));
            }
        };

        onKeysTabSelected = delegate { reloadKeyInventoryUi(); };

        // Tab 3 controls (Sprache & Texte)
        var cmbLang = (ComboBox)win.FindName("CmbLang");
        var btnLoadTemplate = (Button)win.FindName("BtnLoadTemplate");
        var btnResetTexts = (Button)win.FindName("BtnResetTexts");
        var listMsgs = (ListBox)win.FindName("ListMsgs");
        var lblEditKey = (TextBlock)win.FindName("LblEditKey");
        var txtMsgEditor = (TextBox)win.FindName("TxtMsgEditor");
        var wrapChips = (WrapPanel)win.FindName("WrapChips");
        var txtMsgPreview = (TextBlock)win.FindName("TxtMsgPreview");

        // Tab 4 controls (Update & Kanal)
        var bdChanStable = (Border)win.FindName("BdChanStable");
        var rbChanStable = (RadioButton)win.FindName("RbChanStable");
        var bdChanDev = (Border)win.FindName("BdChanDev");
        var rbChanDev = (RadioButton)win.FindName("RbChanDev");
        var chkAutoUpd = (CheckBox)win.FindName("ChkAutoUpd");
        var chkNotifyChat = (CheckBox)win.FindName("ChkNotifyChat");
        var txtTokenStatus = (TextBlock)win.FindName("TxtTokenStatus");
        var pwdGitHubToken = (PasswordBox)win.FindName("PwdGitHubToken");
        var btnSaveToken = (Button)win.FindName("BtnSaveToken");
        var btnClearToken = (Button)win.FindName("BtnClearToken");
        var bdUpdBanner = (Border)win.FindName("BdUpdBanner");
        var txtUpdBannerVer = (TextBlock)win.FindName("TxtUpdBannerVer");
        var txtUpdBannerRemote = (TextBlock)win.FindName("TxtUpdBannerRemote");
        var txtUpdBannerStatus = (TextBlock)win.FindName("TxtUpdBannerStatus");
        var btnCheckNow = (Button)win.FindName("BtnCheckNow");
        var btnDlUpdate = (Button)win.FindName("BtnDlUpdate");
        var btnRollback = (Button)win.FindName("BtnRollback");
        var btnOpenUpdDir = (Button)win.FindName("BtnOpenUpdDir");

        // Tab 5 controls (System & Status)
        var chkDebug = (CheckBox)win.FindName("ChkDebug");
        var btnOpenPluginDir = (Button)win.FindName("BtnOpenPluginDir");
        var btnOpenDataDir = (Button)win.FindName("BtnOpenDataDir");
        var btnOpenBackupsDir = (Button)win.FindName("BtnOpenBackupsDir");
        var btnMigrate = (Button)win.FindName("BtnMigrate");
        var ellLiveDot = (System.Windows.Shapes.Ellipse)win.FindName("EllLiveDot");
        var txtLiveBadge = (TextBlock)win.FindName("TxtLiveBadge");
        var txtLiveBox = (TextBlock)win.FindName("TxtLiveBox");
        var btnReloadSettings = (Button)win.FindName("BtnReloadSettings");
        var btnOpenGitHub = (Button)win.FindName("BtnOpenGitHub");

        // Tab 6 controls (Changelog)
        var btnLogDev = (Button)win.FindName("BtnLogDev");
        var btnLogStable = (Button)win.FindName("BtnLogStable");
        var btnLogRefresh = (Button)win.FindName("BtnLogRefresh");
        var btnLogOpenGitHub = (Button)win.FindName("BtnLogOpenGitHub");
        var txtChangelogMeta = (TextBlock)win.FindName("TxtChangelogMeta");
        var pnlChangelogList = (StackPanel)win.FindName("PnlChangelogList");

        Action<int> selectTab = delegate (int idx)
        {
            for (int i = 0; i < tabPanels.Length; i++)
            {
                bool active = (i == idx);
                tabPanels[i].Visibility = active ? Visibility.Visible : Visibility.Collapsed;
                navBtns[i].Foreground = active ? brush(255, 255, 255) : brush(154, 154, 176);
                navBtns[i].Background = active ? brush(34, 29, 49) : Brushes.Transparent;
                navBtns[i].BorderBrush = active ? brush(145, 70, 255) : Brushes.Transparent;
                navBtns[i].FontWeight = active ? FontWeights.Bold : FontWeights.Medium;
            }
            if (idx == 1 && onKeysTabSelected != null) onKeysTabSelected();
            if (idx == 5 && onChangelogTabSelected != null) onChangelogTabSelected();
        };
        for (int i = 0; i < navBtns.Length; i++)
        {
            int target = i;
            navBtns[i].Click += delegate { selectTab(target); };
        }
        selectTab(0);

        Action<string> applyChanBadge = delegate (string ch)
        {
            bool isDev = string.Equals(ch, "dev", StringComparison.OrdinalIgnoreCase);
            txtVerBadge.Text = "v" + ScriptVersion;
            txtChanBadge.Text = "CHANNEL: " + (isDev ? "DEV" : "STABLE");
            txtChanBadge.Foreground = isDev ? brush(251, 191, 36) : brush(74, 222, 128);
            bdChanBadge.Background = isDev ? brush(58, 43, 18) : brush(20, 50, 34);
            bdChanBadge.BorderBrush = isDev ? brush(180, 116, 9) : brush(34, 197, 94);
        };
        applyChanBadge(working.UpdateChannel);
        setStatus("Bereit  •  " + FormatChatSafePath(GetSettingsFilePath(), false), brush(34, 197, 94));

        Action<Border, bool> styleRadioCard = delegate (Border bd, bool selected)
        {
            if (bd == null) return;
            bd.BorderBrush = selected ? brush(145, 70, 255) : brush(56, 56, 74);
            bd.Background = selected ? brush(36, 30, 52) : brush(27, 27, 35);
        };

        Action updateChannelCards = delegate
        {
            bool isDev = rbChanDev.IsChecked == true;
            styleRadioCard(bdChanStable, !isDev);
            styleRadioCard(bdChanDev, isDev);
        };

        Action<string> styleUpdateBanner = delegate (string state)
        {
            if (state == "ok")
            {
                bdUpdBanner.Background = brush(20, 43, 32);
                bdUpdBanner.BorderBrush = brush(34, 197, 94);
                txtUpdBannerVer.Foreground = brush(74, 222, 128);
                txtUpdBannerRemote.Foreground = brush(134, 239, 172);
                txtUpdBannerStatus.Foreground = brush(208, 245, 224);
            }
            else if (state == "outdated")
            {
                bdUpdBanner.Background = brush(46, 22, 27);
                bdUpdBanner.BorderBrush = brush(239, 68, 68);
                txtUpdBannerVer.Foreground = brush(248, 113, 113);
                txtUpdBannerRemote.Foreground = brush(252, 165, 165);
                txtUpdBannerStatus.Foreground = brush(254, 202, 202);
            }
            else
            {
                bdUpdBanner.Background = brush(46, 36, 20);
                bdUpdBanner.BorderBrush = brush(245, 158, 11);
                txtUpdBannerVer.Foreground = brush(252, 211, 77);
                txtUpdBannerRemote.Foreground = brush(252, 211, 77);
                txtUpdBannerStatus.Foreground = brush(253, 230, 138);
            }
        };

        Action refreshLiveStatus = delegate
        {
            string lastCheckIso = GetGlobalStringRaw(VarLastUpdateCheckIso);
            string lastCheckDisp = string.IsNullOrEmpty(lastCheckIso) ? "Noch nicht geprüft" : FormatIsoLocalShort(lastCheckIso);
            string latestVer = GetGlobalStringRaw(VarLatestVersion);
            string updAvail = GetGlobalStringRaw(VarUpdateAvailable);
            string updState = string.Equals(updAvail, "true", StringComparison.OrdinalIgnoreCase)
                ? ("Update verfügbar (" + latestVer + ")")
                : (!string.IsNullOrEmpty(latestVer) ? ("Aktuell (" + latestVer + ")") : "Unbekannt");
            int pendCount = LoadPendingWrites().Count;
            PendingPickState activePick = LoadPendingPickState();
            string pickInfo = (activePick != null && activePick.Active)
                ? ("AKTIV (" + activePick.WinnerDisplay + ", 1 bis " + activePick.MaxAvailable + ")")
                : "Inaktiv";

            txtLiveBox.Text =
                $"Plugin: Excel Key Manager (v{ScriptVersion})\n" +
                $"Excel-Datei: {(string.IsNullOrEmpty(working.ExcelFilePath) ? "Nicht gesetzt" : Path.GetFileName(working.ExcelFilePath))} (Blatt: {working.SheetName})\n" +
                $"Modus: {working.SelectionMode}  •  Whisper: {(working.WhisperUseBotAccount ? "Bot" : "Broadcaster")}\n" +
                $"Number-Pick: {pickInfo}  •  Pending Writes: {pendCount}\n" +
                $"Aktive Sprache: {NormalizeLanguage(working.Language)}  •  Debug-Log: {(working.DebugMode ? "AN" : "AUS")}\n" +
                $"Update-Kanal: {working.UpdateChannel.ToUpperInvariant()}  •  Status: {updState}\n" +
                $"Letzter Update-Check: {lastCheckDisp}";

            if (pendCount > 0)
            {
                txtLiveBadge.Text = "PENDING QUEUE";
                ellLiveDot.Fill = brush(245, 158, 11);
                txtLiveBadge.Foreground = brush(252, 211, 77);
            }
            else if (working.DebugMode)
            {
                txtLiveBadge.Text = UiText("sys_badge_debug", currentUiLang);
                ellLiveDot.Fill = brush(56, 189, 248);
                txtLiveBadge.Foreground = brush(125, 211, 252);
            }
            else
            {
                txtLiveBadge.Text = UiText("sys_badge_ready", currentUiLang);
                ellLiveDot.Fill = brush(34, 197, 94);
                txtLiveBadge.Foreground = brush(74, 222, 128);
            }
        };

        applyGuiLanguage = delegate (string lang)
        {
            currentUiLang = ResolveGuiLanguage(lang);
            ApplyGuiLanguageToTree(win, currentUiLang);
            bool isDev = string.Equals(working.UpdateChannel, "dev", StringComparison.OrdinalIgnoreCase);
            txtChanBadge.Text = UiText(isDev ? "hdr_chan_dev" : "hdr_chan_stable", currentUiLang);
            win.Title = UiTextFmt("win_title_fmt", currentUiLang, ScriptVersion, isDev ? "DEV" : "STABLE");
            refreshLiveStatus();
        };

        string[] langCodes = new string[] { "de", "en", "es", "fr", "pt-br", "tr", "nl", "pl", "custom" };
        foreach (string lc in langCodes) cmbLang.Items.Add(lc);
        foreach (string k in CustomMessageKeys) listMsgs.Items.Add(k);

        bool suppressMsgEdit = false;

        Action<PluginSettings> bindToUi = delegate (PluginSettings s)
        {
            txtExcelPath.Text = s.ExcelFilePath ?? "";
            txtSheetName.Text = s.SheetName ?? "Tabelle1";
            txtHeaderRow.Text = s.HeaderRow.ToString(CultureInfo.InvariantCulture);
            txtMaxXlsxBackups.Text = s.MaxXlsxBackups.ToString(CultureInfo.InvariantCulture);
            chkAutoHeader.IsChecked = s.AutoHeaderMapping;
            txtColKeys.Text = s.ColKeys ?? "B";
            txtColGame.Text = s.ColGame ?? "C";
            txtColPlatform.Text = s.ColPlatform ?? "D";
            txtColUser.Text = s.ColUser ?? "E";
            txtColUsed.Text = s.ColUsed ?? "F";
            txtUsedMarker.Text = s.UsedMarker ?? "x";

            string m = NormalizeSelectionMode(s.SelectionMode);
            cmbSelectionMode.SelectedIndex = m == "auto_match_fifo" ? 1 : (m == "winner_pick_number" ? 2 : 0);
            txtPickCommand.Text = s.PickCommand ?? "!pick";
            txtPickTimeout.Text = s.PickTimeoutSec.ToString(CultureInfo.InvariantCulture);
            chkPickTimeoutRandom.IsChecked = s.PickTimeoutAutoRandom;
            chkModPickOverride.IsChecked = s.AllowModPickOverride;

            cmbWhisperAccount.SelectedIndex = s.WhisperUseBotAccount ? 1 : 0;
            chkChatConfirm.IsChecked = s.SendChatConfirmation;
            chkMaskKeysLog.IsChecked = s.MaskKeysInLog;
            chkSbotGiveaway.IsChecked = s.SbotGiveawayIntegration;
            refreshCompanionStatus();

            cmbLang.SelectedItem = NormalizeLanguage(s.Language);
            bool isDevChan = string.Equals(s.UpdateChannel, "dev", StringComparison.OrdinalIgnoreCase);
            rbChanDev.IsChecked = isDevChan;
            rbChanStable.IsChecked = !isDevChan;
            updateChannelCards();
            chkAutoUpd.IsChecked = s.CheckForUpdates;
            chkNotifyChat.IsChecked = s.UpdateNotifyChat;
            txtUpdBannerVer.Text = $"v{ScriptVersion} ({s.UpdateChannel.ToUpperInvariant()})";
            chkDebug.IsChecked = s.DebugMode;
            if (applyGuiLanguage != null) applyGuiLanguage(s.Language);
        };

        bindToUi(working);

        // Tab 3 Events (Sprache & Texte)
        string[] placeholders = new string[] { "%user%", "%game%", "%platform%", "%key%", "%nr%", "%remaining%", "%max%", "%pickCommand%", "%seconds%", "%winner%", "%currentVersion%", "%latestVersion%", "%filePath%", "%url%" };
        foreach (string ph in placeholders)
        {
            string token = ph;
            var chip = new Button
            {
                Content = token,
                Background = brush(46, 34, 72),
                Foreground = brush(212, 181, 255),
                BorderBrush = brush(107, 63, 160),
                BorderThickness = new Thickness(1),
                Padding = new Thickness(8, 3, 8, 3),
                Margin = new Thickness(0, 0, 5, 5),
                FontFamily = new FontFamily("Consolas"),
                FontSize = 11,
                Cursor = System.Windows.Input.Cursors.Hand
            };
            chip.Click += delegate
            {
                int pos = txtMsgEditor.CaretIndex;
                txtMsgEditor.Text = (txtMsgEditor.Text ?? "").Insert(pos, token);
                txtMsgEditor.CaretIndex = pos + token.Length;
                txtMsgEditor.Focus();
            };
            wrapChips.Children.Add(chip);
        }

        Action refreshMsgPreview = delegate
        {
            string txt = txtMsgEditor.Text ?? "";
            string preview = txt
                .Replace("%user%", "NEoShadow02")
                .Replace("%winner%", "NEoShadow02")
                .Replace("%game%", "Beat Hazard 2")
                .Replace("%platform%", "Steam")
                .Replace("%key%", "ABCDE-12345-FGHIJ")
                .Replace("%nr%", "7")
                .Replace("%remaining%", "42")
                .Replace("%max%", "43")
                .Replace("%pickCommand%", "!pick")
                .Replace("%seconds%", "60")
                .Replace("%currentVersion%", ScriptVersion)
                .Replace("%latestVersion%", "1.1.0")
                .Replace("%filePath%", @".\Streamer.bot\plugins\sbot_excel_key_manager\updates\1.1.0\update.sb")
                .Replace("%url%", GitHubReleasesFallbackUrl);
            txtMsgPreview.Text = UiText("lang_preview_hdr", currentUiLang) + preview;
        };

        Action loadSelectedMsgKey = delegate
        {
            if (listMsgs.SelectedItem == null) return;
            string key = listMsgs.SelectedItem.ToString();
            lblEditKey.Text = "✏️ EDITOR: " + key;
            suppressMsgEdit = true;
            string selectedLang = cmbLang.SelectedItem != null ? cmbLang.SelectedItem.ToString() : currentUiLang;
            if (selectedLang == "custom" && working.CustomMessages.TryGetValue(key, out string customVal) && !string.IsNullOrEmpty(customVal))
                txtMsgEditor.Text = customVal;
            else
                txtMsgEditor.Text = GetBuiltInMessage(key, selectedLang == "custom" ? "en" : selectedLang);
            suppressMsgEdit = false;
            refreshMsgPreview();
        };

        listMsgs.SelectionChanged += delegate { loadSelectedMsgKey(); };
        cmbLang.SelectionChanged += delegate
        {
            if (cmbLang.SelectedItem != null)
                working.Language = NormalizeLanguage(cmbLang.SelectedItem.ToString());
            if (applyGuiLanguage != null) applyGuiLanguage(working.Language);
            loadSelectedMsgKey();
        };

        txtMsgEditor.TextChanged += delegate
        {
            if (suppressMsgEdit || listMsgs.SelectedItem == null) return;
            string key = listMsgs.SelectedItem.ToString();
            working.CustomMessages[key] = txtMsgEditor.Text;
            if (cmbLang.SelectedItem == null || !string.Equals(cmbLang.SelectedItem.ToString(), "custom", StringComparison.OrdinalIgnoreCase))
            {
                working.Language = "custom";
                cmbLang.SelectedItem = "custom";
            }
            refreshMsgPreview();
        };

        btnLoadTemplate.Click += delegate
        {
            string srcLang = cmbLang.SelectedItem != null ? cmbLang.SelectedItem.ToString() : currentUiLang;
            if (srcLang == "custom") srcLang = "en";
            foreach (string k in CustomMessageKeys)
                working.CustomMessages[k] = GetBuiltInMessage(k, srcLang);
            working.Language = "custom";
            cmbLang.SelectedItem = "custom";
            loadSelectedMsgKey();
            setStatus(UiTextFmt("lang_tpl_loaded", currentUiLang, srcLang), brush(34, 197, 94));
        };

        btnResetTexts.Click += delegate
        {
            working.CustomMessages.Clear();
            loadSelectedMsgKey();
            setStatus(UiText("lang_custom_cleared", currentUiLang), brush(154, 154, 176));
        };
        if (listMsgs.Items.Count > 0) listMsgs.SelectedIndex = 0;

        // Tab 4 Events (Update & Kanal - Async HTTP via ThreadPool)
        int updateCheckSeq = 0;
        Action<string, bool> runAsyncUpdateCheck = delegate (string selChan, bool showFooterStatus)
        {
            string normChan = string.Equals(selChan, "dev", StringComparison.OrdinalIgnoreCase) ? "dev" : "stable";
            int mySeq = ++updateCheckSeq;
            btnCheckNow.IsEnabled = false;
            styleUpdateBanner("unknown");
            txtUpdBannerVer.Text = $"v{ScriptVersion} ({normChan.ToUpperInvariant()})";
            txtUpdBannerRemote.Text = "Remote-Version: wird geprüft...";
            txtUpdBannerStatus.Text = "Automatischer Abgleich mit GitHub läuft...";
            if (showFooterStatus)
                setStatus("Prüfe GitHub auf Updates...", brush(56, 189, 248));

            ThreadPool.QueueUserWorkItem(delegate
            {
                UpdateCheckResult res = QueryUpdateInfo(normChan);
                if (isWindowClosed) return;
                try
                {
                    win.Dispatcher.Invoke(new Action(delegate
                    {
                        if (isWindowClosed || mySeq != updateCheckSeq) return;
                        btnCheckNow.IsEnabled = true;
                        txtUpdBannerVer.Text = $"v{ScriptVersion} ({normChan.ToUpperInvariant()})";
                        if (!res.Success)
                        {
                            styleUpdateBanner("unknown");
                            txtUpdBannerRemote.Text = "Remote-Version: unbekannt";
                            txtUpdBannerStatus.Text = "Status unbekannt (" + SanitizeLogText(res.ErrorMessage) + ")";
                            if (showFooterStatus)
                                setStatus("Update-Prüfung fehlgeschlagen.", brush(245, 158, 11));
                            return;
                        }

                        string remoteDisp = !string.IsNullOrEmpty(res.DisplayVersion) ? ("v" + res.DisplayVersion) : "unbekannt";
                        string _uRemClean = (remoteDisp ?? "").Trim();
                        if (_uRemClean.StartsWith("vdev-", StringComparison.OrdinalIgnoreCase)) _uRemClean = _uRemClean.Substring(1);
                        bool _uIsDev = (rbChanDev != null && rbChanDev.IsChecked == true) || _uRemClean.StartsWith("dev-", StringComparison.OrdinalIgnoreCase);
                        if (_uIsDev)
                        {
                            string _uRemSha = _uRemClean.StartsWith("dev-", StringComparison.OrdinalIgnoreCase) ? _uRemClean.Substring(4).Trim() : ((_uRemClean.LastIndexOf('(') >= 0 && _uRemClean.LastIndexOf(')') > _uRemClean.LastIndexOf('(') + 1) ? _uRemClean.Substring(_uRemClean.LastIndexOf('(') + 1, _uRemClean.LastIndexOf(')') - _uRemClean.LastIndexOf('(') - 1).Trim() : _uRemClean); if (_uRemSha.Length > 7) _uRemSha = _uRemSha.Substring(0, 7);
                            string _uLocSha = "";
                            try { _uLocSha = (CPH.GetGlobalVar<string>(VarInstalledDevSha, true) ?? "").Trim(); } catch { }
                            _uLocSha = ResolveInstalledDevShaWithFolderFallback(_uLocSha); string _uLocShort = _uLocSha.Length >= 7 ? _uLocSha.Substring(0, 7).ToLowerInvariant() : (_uLocSha.Length > 0 ? _uLocSha.ToLowerInvariant() : "unbekannt");
                            txtUpdBannerVer.Text = "v" + ScriptVersion + " • Commit " + _uLocShort + " (DEV)";
                            txtUpdBannerRemote.Text = "Remote-Version: v" + ScriptVersion + " • Commit " + _uRemSha + " (DEV)";
                            if (!string.IsNullOrEmpty(_uLocShort) && _uLocShort != "unbekannt" && string.Equals(_uLocShort, _uRemSha, StringComparison.OrdinalIgnoreCase))
                                res.UpdateAvailable = false;
                        }
                        else
                        {
                            txtUpdBannerVer.Text = "v" + ScriptVersion + " (STABLE)";
                            txtUpdBannerRemote.Text = "Remote-Version: " + (_uRemClean == "unbekannt" || _uRemClean.StartsWith("v", StringComparison.OrdinalIgnoreCase) ? _uRemClean : ("v" + _uRemClean));
                        }
                        if (res.UpdateAvailable)
                        {
                            styleUpdateBanner("outdated");
                            txtUpdBannerStatus.Text = "Update erforderlich! Neue Version auf GitHub verfügbar.";
                            if (showFooterStatus)
                                setStatus($"Update verfügbar: {remoteDisp}", brush(239, 68, 68));
                        }
                        else
                        {
                            styleUpdateBanner("ok");
                            txtUpdBannerStatus.Text = "Aktuell — du nutzt die neueste Version.";
                            if (showFooterStatus)
                                setStatus($"Aktuell ({remoteDisp}).", brush(34, 197, 94));
                        }
                    }));
                }
                catch { }
            });
        };

        Action refreshTokenStatus = delegate
        {
            try
            {
                string tokenPath = Path.Combine(GetDataDirectory(), GitHubTokenFileName);
                if (File.Exists(tokenPath))
                {
                    string raw = File.ReadAllText(tokenPath, Encoding.UTF8).Trim();
                    if (raw.StartsWith(DpapiSecretPrefix, StringComparison.Ordinal))
                    {
                        txtTokenStatus.Text = "🔒 Gespeichert in data\\github_token.txt (Windows DPAPI verschlüsselt)";
                        txtTokenStatus.Foreground = brush(74, 222, 128);
                        return;
                    }
                    if (!string.IsNullOrEmpty(raw))
                    {
                        txtTokenStatus.Text = "⚠️ Klartext in data\\github_token.txt gefunden (wird beim Prüfen migriert)";
                        txtTokenStatus.Foreground = brush(252, 211, 77);
                        return;
                    }
                }
                string envTok = Environment.GetEnvironmentVariable(GitHubTokenEnvVar);
                if (!string.IsNullOrWhiteSpace(envTok))
                {
                    txtTokenStatus.Text = "🌐 Aktiv über Umgebungsvariable " + GitHubTokenEnvVar;
                    txtTokenStatus.Foreground = brush(134, 239, 172);
                    return;
                }
                txtTokenStatus.Text = "Kein Token hinterlegt (nur für private Repos oder höhere API-Limits nötig)";
                txtTokenStatus.Foreground = brush(154, 154, 176);
            }
            catch { }
        };
        try { GetOptionalGitHubToken(); } catch { }
        refreshTokenStatus();

        btnSaveToken.Click += delegate
        {
            string entered = StripControlChars(pwdGitHubToken.Password ?? "").Trim();
            if (string.IsNullOrEmpty(entered))
            {
                MessageBox.Show(win, "Bitte einen gültigen GitHub-Token eingeben (oder 'Entfernen' klicken).", "GitHub-Token", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            if (SaveSecretFile(GitHubTokenFileName, entered))
            {
                pwdGitHubToken.Password = "";
                refreshTokenStatus();
                setStatus("🔒 GitHub-Token DPAPI-verschlüsselt gespeichert.", brush(74, 222, 128));
            }
            else
            {
                MessageBox.Show(win, "Token konnte nicht gespeichert werden. Details siehe Streamer.bot-Log.", "Fehler", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        };

        btnClearToken.Click += delegate
        {
            if (SaveSecretFile(GitHubTokenFileName, ""))
            {
                pwdGitHubToken.Password = "";
                refreshTokenStatus();
                setStatus("🗑️ GitHub-Token entfernt.", brush(154, 154, 176));
            }
        };

        rbChanStable.Checked += delegate { updateChannelCards(); runAsyncUpdateCheck("stable", false); };
        rbChanDev.Checked += delegate { updateChannelCards(); runAsyncUpdateCheck("dev", false); };
        btnCheckNow.Click += delegate { runAsyncUpdateCheck(rbChanDev.IsChecked == true ? "dev" : "stable", true); };
        runAsyncUpdateCheck(rbChanDev.IsChecked == true ? "dev" : "stable", false);

        Action saveGuiSettingsSilent = null;

        btnDlUpdate.Click += delegate
        {
            string selChan = rbChanDev.IsChecked == true ? "dev" : "stable";
            btnDlUpdate.IsEnabled = false;
            setStatus($"Lade Update ({selChan}) von GitHub...", brush(56, 189, 248));

            ThreadPool.QueueUserWorkItem(delegate
            {
                UpdateDownloadResult dl = ExecuteUpdateDownload(forceDownload: true, fullImport: false, channelOverride: selChan, allowDowngrade: false);
                if (isWindowClosed) return;
                try
                {
                    win.Dispatcher.Invoke(new Action(delegate
                    {
                        btnDlUpdate.IsEnabled = true;
                        if (dl.Success)
                        {
                            if (!dl.CopiedToClipboard && !string.IsNullOrEmpty(dl.FilePath) && File.Exists(dl.FilePath))
                            {
                                try { Clipboard.SetText(File.ReadAllText(dl.FilePath, Encoding.UTF8)); } catch { }
                            }
                            if (saveGuiSettingsSilent != null) saveGuiSettingsSilent();
                            styleUpdateBanner("ok");
                            string version = "v" + dl.DisplayVersion;
                            string msg = "Update " + version + " gespeichert (" + FormatChatSafePath(dl.FilePath, false) + ") & in Zwischenablage kopiert!\n\nIn Streamer.bot: Import → Strg+V → Overwrite Existing → Import.\n\nAlle Einstellungen wurden gespeichert und dieses Fenster wird jetzt automatisch geschlossen, damit der Import in Streamer.bot nicht hängt.";
                            txtUpdBannerStatus.Text = $"Heruntergeladen: {version}";
                            setStatus($"Update {version} bereit.", brush(34, 197, 94));
                            MessageBox.Show(win, msg, "Update heruntergeladen", MessageBoxButton.OK, MessageBoxImage.Information);
                            win.Close();
                        }
                        else
                        {
                            styleUpdateBanner("outdated");
                            txtUpdBannerStatus.Text = "Download fehlgeschlagen: " + dl.ErrorMessage;
                            setStatus("Download fehlgeschlagen: " + dl.ErrorMessage, brush(239, 68, 68));
                            MessageBox.Show(win, "Update-Download fehlgeschlagen:\n" + dl.ErrorMessage, "Update fehlgeschlagen", MessageBoxButton.OK, MessageBoxImage.Warning);
                        }
                    }));
                }
                catch { }
            });
        };

        btnRollback.Click += delegate
        {
            MessageBoxResult confirm = MessageBox.Show(
                win,
                "Möchtest du den Update-Kanal auf 'Stable' umstellen und das neueste Stable-Release (update.sb) für den Rollback herunterladen?",
                "Rollback auf Stable",
                MessageBoxButton.YesNo,
                MessageBoxImage.Question);
            if (confirm != MessageBoxResult.Yes) return;

            rbChanStable.IsChecked = true;
            working.UpdateChannel = "stable";
            SaveSettings(working);
            if (HasSettingsFile()) lastKnownSettingsWriteUtc = File.GetLastWriteTimeUtc(GetSettingsFilePath());
            applyChanBadge("stable");
            btnRollback.IsEnabled = false;
            setStatus("Lade letztes Stable-Release (Rollback)...", brush(245, 158, 11));

            ThreadPool.QueueUserWorkItem(delegate
            {
                UpdateDownloadResult dl = ExecuteUpdateDownload(forceDownload: true, fullImport: false, channelOverride: "stable", allowDowngrade: true);
                if (isWindowClosed) return;
                try
                {
                    win.Dispatcher.Invoke(new Action(delegate
                    {
                        btnRollback.IsEnabled = true;
                        txtUpdBannerVer.Text = $"v{ScriptVersion} (STABLE)";
                        if (dl.Success)
                        {
                            if (!dl.CopiedToClipboard && !string.IsNullOrEmpty(dl.FilePath) && File.Exists(dl.FilePath))
                            {
                                try { Clipboard.SetText(File.ReadAllText(dl.FilePath, Encoding.UTF8)); } catch { }
                            }
                            if (saveGuiSettingsSilent != null) saveGuiSettingsSilent();
                            styleUpdateBanner("ok");
                            string version = "v" + dl.DisplayVersion;
                            string msg = "Rollback auf " + version + " gespeichert (" + FormatChatSafePath(dl.FilePath, false) + ") & in Zwischenablage kopiert!\n\nIn Streamer.bot: Import → Strg+V → Overwrite Existing → Import.\n\nAlle Einstellungen wurden gespeichert und dieses Fenster wird jetzt automatisch geschlossen, damit der Import in Streamer.bot nicht hängt.";
                            txtUpdBannerStatus.Text = $"Stable-Rollback {version} bereit.";
                            setStatus($"Stable-Rollback {version} gespeichert.", brush(34, 197, 94));
                            MessageBox.Show(win, msg, "Stable Rollback bereit", MessageBoxButton.OK, MessageBoxImage.Information);
                            win.Close();
                        }
                        else
                        {
                            styleUpdateBanner("outdated");
                            txtUpdBannerStatus.Text = "Rollback fehlgeschlagen: " + dl.ErrorMessage;
                            setStatus("Rollback fehlgeschlagen.", brush(239, 68, 68));
                            MessageBox.Show(win, "Rollback fehlgeschlagen:\n" + dl.ErrorMessage, "Rollback fehlgeschlagen", MessageBoxButton.OK, MessageBoxImage.Warning);
                        }
                    }));
                }
                catch { }
            });
        };

        btnOpenUpdDir.Click += delegate { OpenDirectoryInExplorer(GetUpdateOutputDirectory()); };

        // Tab 5 Events (System & Status)
        btnOpenPluginDir.Click += delegate { OpenDirectoryInExplorer(GetPluginRootDirectory()); };
        btnOpenDataDir.Click += delegate { OpenDirectoryInExplorer(GetDataDirectory()); };
        btnOpenBackupsDir.Click += delegate { OpenDirectoryInExplorer(GetSettingsBackupsDirectory()); };
        btnOpenGitHub.Click += delegate
        {
            try { Process.Start(new ProcessStartInfo(GitHubRepoUrl) { UseShellExecute = true }); }
            catch { }
        };

        btnMigrate.Click += delegate
        {
            if (!HasLegacySettings())
            {
                setStatus("Keine alten Legacy-Einstellungen vorhanden.", brush(245, 158, 11));
                MessageBox.Show(win, "Es wurden keine alten Legacy-Einstellungen in Streamer.bot GlobalVars gefunden.", "Legacy-Migration", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            PluginSettings mig = working.Clone();
            ApplyLegacySettingsTo(mig);
            SaveSettings(mig);
            if (HasSettingsFile()) lastKnownSettingsWriteUtc = File.GetLastWriteTimeUtc(GetSettingsFilePath());
            working = mig.Clone();
            bindToUi(working);
            setStatus("Legacy-Migration abgeschlossen.", brush(34, 197, 94));
        };

        btnReloadSettings.Click += delegate
        {
            working = LoadSettings(forceReload: true).Clone();
            if (HasSettingsFile()) lastKnownSettingsWriteUtc = File.GetLastWriteTimeUtc(GetSettingsFilePath());
            bindToUi(working);
            applyChanBadge(working.UpdateChannel);
            setStatus("settings.json von Disk neu geladen.", brush(34, 197, 94));
        };

        // 3s Live Timer: Live-Status, Companion Auto-Detect & Bidirectional settings.json Sync
        var liveTimer = new DispatcherTimer { Interval = TimeSpan.FromSeconds(3) };
        liveTimer.Tick += delegate
        {
            try
            {
                if (isWindowClosed) return;
                refreshCompanionStatus();
                if (HasSettingsFile())
                {
                    DateTime diskUtc = File.GetLastWriteTimeUtc(GetSettingsFilePath());
                    if (diskUtc > lastKnownSettingsWriteUtc)
                    {
                        lastKnownSettingsWriteUtc = diskUtc;
                        working = LoadSettings(forceReload: true).Clone();
                        ApplySettingsToRuntimeGlobals(working);
                        bindToUi(working);
                        applyChanBadge(working.UpdateChannel);
                        setStatus("🔄 Externe Änderung in settings.json live synchronisiert.", brush(56, 189, 248));
                    }
                }
                if (tabPanels[4].Visibility == Visibility.Visible)
                    refreshLiveStatus();
            }
            catch { }
        };
        win.Closed += delegate
        {
            isWindowClosed = true;
            liveTimer.Stop();
        };
        liveTimer.Start();

        // Tab 6 Events (Changelog)
        string currentLogMode = string.Equals(working.UpdateChannel, "stable", StringComparison.OrdinalIgnoreCase) ? "stable" : "dev";
        bool changelogLoading = false;

        Action<string> styleLogModeButtons = delegate (string mode)
        {
            bool isDevMode = string.Equals(mode, "dev", StringComparison.OrdinalIgnoreCase);
            btnLogDev.Background = isDevMode ? brush(46, 34, 72) : brush(42, 42, 56);
            btnLogDev.BorderBrush = isDevMode ? brush(145, 70, 255) : brush(66, 66, 86);
            btnLogDev.Foreground = isDevMode ? brush(215, 194, 255) : brush(236, 236, 245);

            btnLogStable.Background = !isDevMode ? brush(20, 50, 34) : brush(42, 42, 56);
            btnLogStable.BorderBrush = !isDevMode ? brush(34, 197, 94) : brush(66, 66, 86);
            btnLogStable.Foreground = !isDevMode ? brush(74, 222, 128) : brush(236, 236, 245);
        };

        Action<string, List<ChangelogEntry>, string> renderChangelogEntries = delegate (string mode, List<ChangelogEntry> entries, string err)
        {
            pnlChangelogList.Children.Clear();
            bool isDevMode = string.Equals(mode, "dev", StringComparison.OrdinalIgnoreCase);
            string sourceLabel = isDevMode
                ? (GitHubRepoOwner + "/" + GitHubRepoName + " (Branch: dev)")
                : (GitHubRepoOwner + "/" + GitHubRepoName + " (Releases)");

            if (!string.IsNullOrEmpty(err))
            {
                txtChangelogMeta.Text = "Quelle: " + sourceLabel + "  •  Fehler beim Laden";
                pnlChangelogList.Children.Add(new TextBlock
                {
                    Text = "Changelog konnte nicht von GitHub geladen werden: " + err,
                    Foreground = brush(255, 180, 180),
                    TextWrapping = TextWrapping.Wrap,
                    Margin = new Thickness(4, 8, 4, 8)
                });
                return;
            }

            if (entries == null || entries.Count == 0)
            {
                txtChangelogMeta.Text = "Quelle: " + sourceLabel + "  •  Keine Einträge gefunden";
                return;
            }

            txtChangelogMeta.Text = "Quelle: " + sourceLabel + "  •  " + entries.Count + " Einträge  •  Stand: " + DateTime.Now.ToString("HH:mm:ss", CultureInfo.InvariantCulture);
            for (int i = 0; i < entries.Count; i++)
            {
                ChangelogEntry entry = entries[i];
                string badgeText = string.IsNullOrWhiteSpace(entry.Badge) ? (isDevMode ? "COMMIT" : "RELEASE") : entry.Badge.Trim().ToUpperInvariant();
                SolidColorBrush bBg = brush(34, 34, 46);
                SolidColorBrush bBd = brush(78, 78, 102);
                SolidColorBrush bFg = brush(210, 210, 228);
                if (badgeText == "FIX") { bBg = brush(20, 50, 34); bBd = brush(34, 197, 94); bFg = brush(74, 222, 128); }
                else if (badgeText == "FEAT" || badgeText == "RELEASE") { bBg = brush(46, 34, 72); bBd = brush(145, 70, 255); bFg = brush(196, 155, 255); }

                var cardStack = new StackPanel();
                var topDock = new DockPanel { LastChildFill = false, Margin = new Thickness(0, 0, 0, 6) };

                string openUrl = !string.IsNullOrWhiteSpace(entry.Url) ? entry.Url : GitHubRepoUrl;
                var btnOpen = new Button { Content = "↗ GitHub", Style = (Style)win.FindResource("DarkButton"), Padding = new Thickness(10, 3, 10, 3), FontSize = 11.5 };
                btnOpen.Click += delegate { try { Process.Start(new ProcessStartInfo(openUrl) { UseShellExecute = true }); } catch { } };
                DockPanel.SetDock(btnOpen, Dock.Right);
                topDock.Children.Add(btnOpen);

                var leftMeta = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
                var badge = new Border { Background = bBg, BorderBrush = bBd, BorderThickness = new Thickness(1), CornerRadius = new CornerRadius(4), Padding = new Thickness(7, 2, 7, 2), Margin = new Thickness(0, 0, 8, 0) };
                badge.Child = new TextBlock { Text = badgeText, Foreground = bFg, FontSize = 10.5, FontWeight = FontWeights.Bold };
                leftMeta.Children.Add(badge);
                if (!string.IsNullOrEmpty(entry.RefCode))
                    leftMeta.Children.Add(new TextBlock { Text = entry.RefCode, Foreground = brush(167, 139, 250), FontFamily = new FontFamily("Consolas"), FontSize = 11.5, FontWeight = FontWeights.SemiBold, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 0, 10, 0) });
                if (!string.IsNullOrEmpty(entry.DateText))
                    leftMeta.Children.Add(new TextBlock { Text = entry.DateText, Foreground = brush(140, 140, 165), FontSize = 11.5, VerticalAlignment = VerticalAlignment.Center });
                DockPanel.SetDock(leftMeta, Dock.Left);
                topDock.Children.Add(leftMeta);

                cardStack.Children.Add(topDock);
                cardStack.Children.Add(new TextBlock
                {
                    Text = entry.Title,
                    Foreground = brush(240, 240, 248),
                    FontSize = 12.5,
                    FontWeight = FontWeights.SemiBold,
                    TextWrapping = TextWrapping.Wrap
                });
                if (!string.IsNullOrEmpty(entry.Details))
                {
                    cardStack.Children.Add(new TextBlock
                    {
                        Text = entry.Details,
                        Foreground = brush(165, 165, 188),
                        FontSize = 11.8,
                        TextWrapping = TextWrapping.Wrap,
                        Margin = new Thickness(0, 3, 0, 0)
                    });
                }
                pnlChangelogList.Children.Add(new Border
                {
                    Background = brush(23, 23, 30),
                    BorderBrush = brush(52, 52, 68),
                    BorderThickness = new Thickness(1),
                    CornerRadius = new CornerRadius(6),
                    Padding = new Thickness(12, 10, 12, 10),
                    Margin = new Thickness(0, 0, 0, 8),
                    Child = cardStack
                });
            }
        };

        Action<string, bool> loadChangelog = delegate (string mode, bool forceReload)
        {
            currentLogMode = string.Equals(mode, "stable", StringComparison.OrdinalIgnoreCase) ? "stable" : "dev";
            styleLogModeButtons(currentLogMode);
            if (changelogLoading) return;
            changelogLoading = true;
            btnLogRefresh.IsEnabled = false;
            txtChangelogMeta.Text = "Lade Änderungen von GitHub (" + currentLogMode + ")...";
            string reqMode = currentLogMode;
            ThreadPool.QueueUserWorkItem(delegate
            {
                string fetchErr;
                List<ChangelogEntry> fetched = FetchRepositoryChangelog(reqMode, forceReload, out fetchErr);
                if (isWindowClosed) return;
                try
                {
                    win.Dispatcher.Invoke(new Action(delegate
                    {
                        changelogLoading = false;
                        btnLogRefresh.IsEnabled = true;
                        if (string.Equals(currentLogMode, reqMode, StringComparison.OrdinalIgnoreCase))
                            renderChangelogEntries(reqMode, fetched, fetchErr);
                    }));
                }
                catch { }
            });
        };

        styleLogModeButtons(currentLogMode);
        onChangelogTabSelected = delegate { loadChangelog(currentLogMode, false); };
        btnLogDev.Click += delegate { loadChangelog("dev", false); };
        btnLogStable.Click += delegate { loadChangelog("stable", false); };
        btnLogRefresh.Click += delegate { loadChangelog(currentLogMode, true); };
        btnLogOpenGitHub.Click += delegate
        {
            string url = string.Equals(currentLogMode, "dev", StringComparison.OrdinalIgnoreCase) ? GitHubDevCommitsWebUrl : GitHubReleasesWebUrl;
            try { Process.Start(new ProcessStartInfo(url) { UseShellExecute = true }); }
            catch { }
        };

        // Footer Events
        btnCancel.Click += delegate { win.Close(); };

        btnDefaults.Click += delegate
        {
            if (MessageBox.Show(win, UiText("msg_defaults_confirm", currentUiLang), UiText("msg_defaults_title", currentUiLang), MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
                return;
            working = PluginSettings.CreateDefaults();
            SaveSettings(working);
            if (HasSettingsFile()) lastKnownSettingsWriteUtc = File.GetLastWriteTimeUtc(GetSettingsFilePath());
            ApplySettingsToRuntimeGlobals(working);
            bindToUi(working);
            applyChanBadge(working.UpdateChannel);
            setStatus(UiText("status_defaults_saved", currentUiLang), brush(34, 197, 94));
        };

        saveGuiSettingsSilent = delegate
        {
            PluginSettings toSave = captureDraftSettings();
            toSave.Language = cmbLang.SelectedItem != null ? NormalizeLanguage(cmbLang.SelectedItem.ToString()) : DetectSystemLanguage();
            toSave.UpdateChannel = rbChanDev.IsChecked == true ? "dev" : "stable";
            toSave.CheckForUpdates = chkAutoUpd.IsChecked == true;
            toSave.UpdateNotifyChat = chkNotifyChat.IsChecked == true;
            toSave.DebugMode = chkDebug.IsChecked == true;
            toSave.CustomMessages = new Dictionary<string, string>(working.CustomMessages, StringComparer.Ordinal);
            if (SaveSettings(toSave))
            {
                working = toSave.Clone();
                if (HasSettingsFile()) lastKnownSettingsWriteUtc = File.GetLastWriteTimeUtc(GetSettingsFilePath());
            }
        };

        btnSave.Click += delegate
        {
            PluginSettings toSave = captureDraftSettings();
            toSave.Language = cmbLang.SelectedItem != null ? NormalizeLanguage(cmbLang.SelectedItem.ToString()) : DetectSystemLanguage();
            toSave.UpdateChannel = rbChanDev.IsChecked == true ? "dev" : "stable";
            toSave.CheckForUpdates = chkAutoUpd.IsChecked == true;
            toSave.UpdateNotifyChat = chkNotifyChat.IsChecked == true;
            toSave.DebugMode = chkDebug.IsChecked == true;
            toSave.CustomMessages = new Dictionary<string, string>(working.CustomMessages, StringComparer.Ordinal);

            if (SaveSettings(toSave))
            {
                working = toSave.Clone();
                if (HasSettingsFile()) lastKnownSettingsWriteUtc = File.GetLastWriteTimeUtc(GetSettingsFilePath());
                applyChanBadge(working.UpdateChannel);
                if (applyGuiLanguage != null) applyGuiLanguage(working.Language);
                txtUpdBannerVer.Text = $"v{ScriptVersion} ({working.UpdateChannel.ToUpperInvariant()})";
                setStatus(UiTextFmt("status_saved", currentUiLang, DateTime.Now.ToString("HH:mm:ss", CultureInfo.InvariantCulture)), brush(34, 197, 94));
            }
            else
            {
                MessageBox.Show(win, UiText("msg_save_err", currentUiLang), UiText("msg_save_err_title", currentUiLang), MessageBoxButton.OK, MessageBoxImage.Error);
            }
        };

        return win;
    }

    private string ResolveInstalledDevShaWithFolderFallback(string rawSha)
    {
        string s = (rawSha ?? "").Trim().ToLowerInvariant();
        if (s.StartsWith("dev-", StringComparison.Ordinal)) s = s.Substring(4).Trim();
        if (string.IsNullOrEmpty(s))
        {
            try
            {
                string updDir = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "plugins", GitHubRepoName, "updates");
                if (Directory.Exists(updDir))
                {
                    string latestDir = null;
                    DateTime latestWt = DateTime.MinValue;
                    string[] dirs = Directory.GetDirectories(updDir, "dev-*");
                    for (int di = 0; di < dirs.Length; di++)
                    {
                        DateTime wt = Directory.GetLastWriteTimeUtc(dirs[di]);
                        if (wt > latestWt) { latestWt = wt; latestDir = Path.GetFileName(dirs[di]); }
                    }
                    if (!string.IsNullOrEmpty(latestDir) && latestDir.Length > 4)
                        s = latestDir.Substring(4).Trim().ToLowerInvariant();
                }
            }
            catch { }
        }
        return s.Length > 7 ? s.Substring(0, 7) : s;
    }

    // -------------------------------------------------------------------------
    // Responsives Masonry-Kachel-Panel (3 -> 2 -> 1 Spalte, 100% Height)
    // -------------------------------------------------------------------------
    private sealed class MasonryPanel : Panel
    {
        public double MinColumnWidth { get; set; }
        public int MaxColumns { get; set; }
        public double Spacing { get; set; }

        public MasonryPanel()
        {
            MinColumnWidth = 340.0;
            MaxColumns = 3;
            Spacing = 14.0;
        }

        private int GetColumnCount(double availableWidth, int visibleCount)
        {
            int maxAllowed = MaxColumns < 1 ? 1 : MaxColumns;
            if (visibleCount > 0 && visibleCount < maxAllowed)
                maxAllowed = visibleCount;
            if (double.IsInfinity(availableWidth) || double.IsNaN(availableWidth) || availableWidth <= 0)
                return maxAllowed;
            double step = (MinColumnWidth > 1.0 ? MinColumnWidth : 340.0) + Spacing;
            int cols = (int)Math.Floor((availableWidth + Spacing) / step);
            if (cols < 1) cols = 1;
            if (cols > maxAllowed) cols = maxAllowed;
            return cols;
        }

        private static int FindShortestColumn(double[] heights)
        {
            int best = 0;
            double bestVal = heights[0];
            for (int i = 1; i < heights.Length; i++)
            {
                if (heights[i] < bestVal)
                {
                    bestVal = heights[i];
                    best = i;
                }
            }
            return best;
        }

        private static double FindMaxHeight(double[] heights)
        {
            double maxVal = 0.0;
            for (int i = 0; i < heights.Length; i++)
            {
                if (heights[i] > maxVal)
                    maxVal = heights[i];
            }
            return maxVal;
        }

        protected override Size MeasureOverride(Size availableSize)
        {
            int visibleCount = 0;
            for (int i = 0; i < InternalChildren.Count; i++)
                if (InternalChildren[i].Visibility != Visibility.Collapsed)
                    visibleCount++;

            int cols = GetColumnCount(availableSize.Width, visibleCount);
            bool infW = double.IsInfinity(availableSize.Width) || double.IsNaN(availableSize.Width);
            double colWidth = infW
                ? MinColumnWidth
                : Math.Floor((availableSize.Width - Spacing * (cols - 1)) / cols);
            if (colWidth < 120.0) colWidth = 120.0;

            double[] colHeights = new double[cols];
            for (int i = 0; i < InternalChildren.Count; i++)
            {
                UIElement child = InternalChildren[i];
                if (child.Visibility == Visibility.Collapsed)
                    continue;
                child.Measure(new Size(colWidth, double.PositiveInfinity));
                int shortest = FindShortestColumn(colHeights);
                if (colHeights[shortest] > 0.0)
                    colHeights[shortest] += Spacing;
                colHeights[shortest] += child.DesiredSize.Height;
            }

            double totalW = infW ? cols * colWidth + Spacing * (cols - 1) : availableSize.Width;
            return new Size(totalW, FindMaxHeight(colHeights));
        }

        protected override Size ArrangeOverride(Size finalSize)
        {
            int visibleCount = 0;
            for (int i = 0; i < InternalChildren.Count; i++)
                if (InternalChildren[i].Visibility != Visibility.Collapsed)
                    visibleCount++;

            int cols = GetColumnCount(finalSize.Width, visibleCount);
            double colWidth = Math.Floor((finalSize.Width - Spacing * (cols - 1)) / cols);
            if (colWidth < 120.0) colWidth = 120.0;

            var colItems = new List<UIElement>[cols];
            for (int c = 0; c < cols; c++)
                colItems[c] = new List<UIElement>();

            double[] colHeights = new double[cols];
            for (int i = 0; i < InternalChildren.Count; i++)
            {
                UIElement child = InternalChildren[i];
                if (child.Visibility == Visibility.Collapsed)
                    continue;
                int shortest = FindShortestColumn(colHeights);
                if (colHeights[shortest] > 0.0)
                    colHeights[shortest] += Spacing;
                colHeights[shortest] += child.DesiredSize.Height;
                colItems[shortest].Add(child);
            }

            double maxColHeight = FindMaxHeight(colHeights);
            double targetHeight = maxColHeight;
            if (!double.IsInfinity(finalSize.Height) && !double.IsNaN(finalSize.Height) && finalSize.Height > targetHeight)
                targetHeight = finalSize.Height;

            for (int c = 0; c < cols; c++)
            {
                List<UIElement> list = colItems[c];
                if (list.Count == 0)
                    continue;
                double x = c * (colWidth + Spacing);
                double y = 0.0;
                double extra = targetHeight - colHeights[c];
                if (extra < 0.0) extra = 0.0;

                for (int k = 0; k < list.Count; k++)
                {
                    UIElement child = list[k];
                    double h = child.DesiredSize.Height;
                    if (k == list.Count - 1)
                        h += extra;
                    child.Arrange(new Rect(x, y, colWidth, h));
                    y += h + Spacing;
                }
            }

            return new Size(finalSize.Width, targetHeight);
        }
    }

    private static MasonryPanel ReplaceWrapPanelWithMasonry(ScrollViewer sv, WrapPanel wp, double minColumnWidth = 340.0, int maxColumns = 3, double spacing = 14.0)
    {
        if (sv == null || wp == null)
            return null;

        var masonry = new MasonryPanel
        {
            MinColumnWidth = minColumnWidth,
            MaxColumns = maxColumns,
            Spacing = spacing,
            HorizontalAlignment = HorizontalAlignment.Stretch,
            VerticalAlignment = VerticalAlignment.Stretch,
            Margin = new Thickness(0, 0, 4, 8)
        };

        var items = new List<UIElement>();
        for (int i = 0; i < wp.Children.Count; i++)
            items.Add(wp.Children[i]);
        wp.Children.Clear();

        for (int i = 0; i < items.Count; i++)
        {
            FrameworkElement fe = items[i] as FrameworkElement;
            if (fe != null)
            {
                fe.Width = double.NaN;
                fe.VerticalAlignment = VerticalAlignment.Stretch;
                fe.Margin = new Thickness(0);
            }
            masonry.Children.Add(items[i]);
        }

        sv.Content = masonry;
        return masonry;
    }
}
