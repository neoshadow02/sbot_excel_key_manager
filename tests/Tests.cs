using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

public class MockTwitchBroadcaster
{
    public string UserId { get; set; } = "99999";
    public string UserLogin { get; set; } = "broadcasterlogin";
    public string UserName { get; set; } = "BroadcasterDisplay";
}

public class MockWhisperCall
{
    public string UserLogin { get; set; }
    public string Message { get; set; }
    public bool UseBotAccount { get; set; }
}

public class MockCPH
{
    public Dictionary<string, object> Args { get; } = new Dictionary<string, object>(StringComparer.Ordinal);
    public Dictionary<string, object> Globals { get; } = new Dictionary<string, object>(StringComparer.Ordinal);
    public List<string> SentMessages { get; } = new List<string>();
    public List<MockWhisperCall> SentWhispers { get; } = new List<MockWhisperCall>();
    public List<string> RunActions { get; } = new List<string>();
    public List<string> Logs { get; } = new List<string>();
    public bool WhisperShouldSucceed { get; set; } = true;
    public MockTwitchBroadcaster Broadcaster { get; set; } = new MockTwitchBroadcaster();

    public bool TryGetArg<T>(string name, out T value)
    {
        object raw;
        if (Args.TryGetValue(name, out raw) && raw is T)
        {
            value = (T)raw;
            return true;
        }
        value = default(T);
        return false;
    }

    public void SetArgument(string name, object value) { Args[name] = value; }

    public T GetGlobalVar<T>(string name, bool persisted = true)
    {
        object raw;
        if (Globals.TryGetValue(name, out raw) && raw != null)
        {
            if (raw is T) return (T)raw;
            try { return (T)Convert.ChangeType(raw, typeof(T)); }
            catch { }
        }
        return default(T);
    }

    public void SetGlobalVar(string name, object value, bool persisted = true) { Globals[name] = value; }
    public void UnsetGlobalVar(string name, bool persisted = true) { Globals.Remove(name); }
    public void SendMessage(string msg, bool bot = true) { SentMessages.Add(msg); }
    public bool RunAction(string actionName, bool runImmediately = true) { RunActions.Add(actionName); return true; }

    public bool SendWhisper(string userName, string message, bool bot = true)
    {
        SentWhispers.Add(new MockWhisperCall { UserLogin = userName, Message = message, UseBotAccount = bot });
        return WhisperShouldSucceed;
    }

    public MockTwitchBroadcaster TwitchGetBroadcaster() { return Broadcaster; }
    public void LogInfo(string msg) { Logs.Add("[INFO] " + msg); }
    public void LogWarn(string msg) { Logs.Add("[WARN] " + msg); }
    public void LogError(string msg) { Logs.Add("[ERROR] " + msg); }
}

public class MockCPHBase
{
    public MockCPH CPH { get; set; } = new MockCPH();
}

public class TestablePlugin : CPHInline
{
    public string FakeBaseDir { get; set; }
    public DateTime FakeUtcNow { get; set; } = new DateTime(2026, 12, 8, 16, 0, 0, DateTimeKind.Utc);
    public string MockOsCulture { get; set; } = "de-DE";

    protected override string GetOsCultureName() { return MockOsCulture; }
    protected override string GetBaseDirectory() { return FakeBaseDir; }
    protected override DateTime GetUtcNow() { return FakeUtcNow; }
    protected override bool TryCreatePluginReadmeShortcut(string pluginRoot, string repoUrl) { return false; }

    public string CallDetectSystemLanguage() { return DetectSystemLanguage(); }
    public string CallResolveGuiLanguage(string lang) { return ResolveGuiLanguage(lang); }
    public string CallUiText(string key, string lang) { return UiText(key, lang); }

    public bool SaveSettingsForTest(PluginSettings s) { return SaveSettings(s); }
    public PluginSettings LoadSettingsForTest(bool force = false) { return LoadSettings(force); }
    public KeyInventorySnapshot LoadInventoryForTest(PluginSettings s) { return LoadKeyInventory(s); }
    public int FlushForTest(PluginSettings s, out string msg) { return FlushPendingWrites(s, out msg); }
    public KeyReleaseResult ReleaseKeyForTest(PluginSettings s, KeyInventorySnapshot inv, int rowIndex, string key, string game, string prevUser)
    {
        return ReleaseClaimedKey(s, inv, rowIndex, key, game, prevUser);
    }
    public KeyReleaseResult PrepareReraffleForTest(PluginSettings s, KeyInventorySnapshot inv, int rowIndex, string key, string game, string prevUser, bool currentlyUsed)
    {
        return PrepareKeyForReraffle(s, inv, rowIndex, key, game, prevUser, currentlyUsed);
    }
}

public static class Program
{
    private static int _passed = 0;
    private static int _failed = 0;

    private static void Assert(bool cond, string msg)
    {
        if (cond)
        {
            _passed++;
            Console.WriteLine("[PASS] " + msg);
        }
        else
        {
            _failed++;
            Console.WriteLine("[FAIL] " + msg);
        }
    }

    private static string CreateTestWorkbook(string path)
    {
        using (var zip = ZipFile.Open(path, ZipArchiveMode.Create))
        {
            WriteZipEntry(zip, "[Content_Types].xml",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
                "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" +
                "<Override PartName=\"/xl/worksheets/sheet2.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" +
                "<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>" +
                "<Override PartName=\"/xl/tables/table1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml\"/>" +
                "</Types>");

            WriteZipEntry(zip, "_rels/.rels",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                "</Relationships>");

            WriteZipEntry(zip, "xl/workbook.xml",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                "<sheets>" +
                "<sheet name=\"Tabelle1\" sheetId=\"1\" r:id=\"rId1\"/>" +
                "<sheet name=\"Tabelle3\" sheetId=\"3\" r:id=\"rId2\"/>" +
                "</sheets>" +
                "<calcPr calcId=\"191029\"/>" +
                "</workbook>");

            WriteZipEntry(zip, "xl/_rels/workbook.xml.rels",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet2.xml\"/>" +
                "<Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\" Target=\"sharedStrings.xml\"/>" +
                "</Relationships>");

            WriteZipEntry(zip, "xl/sharedStrings.xml",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"15\" uniqueCount=\"15\">" +
                "<si><t>Nr</t></si>" +              // 0
                "<si><t>Keys</t></si>" +            // 1
                "<si><t>Game</t></si>" +            // 2
                "<si><t>Plattform</t></si>" +       // 3
                "<si><t>User</t></si>" +            // 4
                "<si><t>Used</t></si>" +            // 5
                "<si><t>Spalte1</t></si>" +         // 6
                "<si><t>1 bis </t></si>" +          // 7
                "<si><t>Steam</t></si>" +           // 8
                "<si><t>fl1ckfl4ck</t></si>" +      // 9
                "<si><t>x</t></si>" +               // 10
                "<si><t>Beat Hazard 2</t></si>" +   // 11
                "<si><t>Sigma Theory</t></si>" +    // 12
                "<si><t>Hades</t></si>" +           // 13
                "<si><t>Celeste</t></si>" +         // 14
                "</sst>");

            WriteZipEntry(zip, "xl/tables/table1.xml",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<table xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" id=\"1\" name=\"Tabelle1\" displayName=\"Tabelle1\" ref=\"A1:G1046793\" totalsRowShown=\"0\">" +
                "<autoFilter ref=\"A1:G1046793\"/>" +
                "<tableColumns count=\"7\">" +
                "<tableColumn id=\"1\" name=\"Nr\"/><tableColumn id=\"2\" name=\"Keys\"/><tableColumn id=\"3\" name=\"Game\"/>" +
                "<tableColumn id=\"4\" name=\"Plattform\"/><tableColumn id=\"5\" name=\"User\"/><tableColumn id=\"6\" name=\"Used\"/><tableColumn id=\"7\" name=\"Spalte1\"/>" +
                "</tableColumns></table>");

            // Row 2: already used; Row 3: Beat Hazard 2 (free); Row 4: Sigma Theory (free); Row 5: empty key; Row 6: Hades (free); Row 7: Celeste (free)
            WriteZipEntry(zip, "xl/worksheets/sheet1.xml",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>" +
                "<row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c><c r=\"B1\" t=\"s\"><v>1</v></c><c r=\"C1\" t=\"s\"><v>2</v></c><c r=\"D1\" t=\"s\"><v>3</v></c><c r=\"E1\" t=\"s\"><v>4</v></c><c r=\"F1\" t=\"s\"><v>5</v></c><c r=\"G1\" t=\"s\"><v>6</v></c><c r=\"I1\" t=\"s\"><v>7</v></c><c r=\"J1\"><f>COUNTA(B2:B7)-COUNTA(F2:F7)</f><v>4</v></c></row>" +
                "<row r=\"2\"><c r=\"A2\"><f>SUBTOTAL(3,B$2:B2)</f><v>1</v></c><c r=\"B2\" t=\"inlineStr\"><is><t>OLD-KEY-000</t></is></c><c r=\"C2\" t=\"s\"><v>11</v></c><c r=\"D2\" t=\"s\"><v>8</v></c><c r=\"E2\" t=\"s\"><v>9</v></c><c r=\"F2\" t=\"s\"><v>10</v></c></row>" +
                "<row r=\"3\"><c r=\"A3\"><f>SUBTOTAL(3,B$2:B3)</f><v>2</v></c><c r=\"B3\" t=\"inlineStr\"><is><t>KEY-AAA-111</t></is></c><c r=\"C3\" t=\"s\"><v>11</v></c><c r=\"D3\" t=\"s\"><v>8</v></c></row>" +
                "<row r=\"4\"><c r=\"A4\"><f>SUBTOTAL(3,B$2:B4)</f><v>3</v></c><c r=\"B4\" t=\"inlineStr\"><is><t>KEY-BBB-222</t></is></c><c r=\"C4\" t=\"s\"><v>12</v></c><c r=\"D4\" t=\"s\"><v>8</v></c></row>" +
                "<row r=\"5\"><c r=\"A5\"><f>SUBTOTAL(3,B$2:B5)</f><v>3</v></c><c r=\"C5\" t=\"s\"><v>14</v></c></row>" +
                "<row r=\"6\"><c r=\"A6\"><f>SUBTOTAL(3,B$2:B6)</f><v>4</v></c><c r=\"B6\" t=\"inlineStr\"><is><t>KEY-CCC-333</t></is></c><c r=\"C6\" t=\"s\"><v>13</v></c><c r=\"D6\" t=\"s\"><v>8</v></c></row>" +
                "<row r=\"7\"><c r=\"A7\"><f>SUBTOTAL(3,B$2:B7)</f><v>5</v></c><c r=\"B7\" t=\"inlineStr\"><is><t>KEY-DDD-444</t></is></c><c r=\"C7\" t=\"s\"><v>14</v></c><c r=\"D7\" t=\"s\"><v>8</v></c></row>" +
                "</sheetData></worksheet>");

            WriteZipEntry(zip, "xl/worksheets/sheet2.xml",
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>" +
                "<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>Statistik</t></is></c><c r=\"B1\"><f>COUNTA(Tabelle1!B2:B7)</f><v>5</v></c></row>" +
                "</sheetData></worksheet>");
        }
        return path;
    }

    private static void WriteZipEntry(ZipArchive zip, string entryName, string content)
    {
        ZipArchiveEntry e = zip.CreateEntry(entryName);
        using (var s = e.Open())
        using (var w = new StreamWriter(s, new UTF8Encoding(false)))
        {
            w.Write(content);
        }
    }

    public static int Main()
    {
        string tmpRoot = Path.Combine(Path.GetTempPath(), "sbot_excel_key_manager_test_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tmpRoot);

        try
        {
            string xlsxPath = CreateTestWorkbook(Path.Combine(tmpRoot, "Giveaways_Test.xlsx"));

            var plugin = new TestablePlugin { FakeBaseDir = tmpRoot };
            var settings = CPHInline.PluginSettings.CreateDefaults();
            settings.ExcelFilePath = xlsxPath;
            settings.SheetName = "Tabelle1";
            settings.SelectionMode = "auto_match_random";
            settings.CheckForUpdates = false;
            Assert(!settings.WhisperUseBotAccount, "Default whisper account is Broadcaster (bot=false)");
            Assert(plugin.SaveSettingsForTest(settings), "SaveSettings writes settings.json atomically");

            // 1. Inventory count (only unused keys with non-empty Key column!)
            var inv = plugin.LoadInventoryForTest(settings);
            Assert(inv.Success, "OpenXML ReadSheetRows succeeds");
            Assert(inv.AvailableCount == 4, "AvailableCount == 4 (excludes used Row 2 and keyless Row 5)");
            Assert(inv.UsedCount == 1, "UsedCount == 1");
            Assert(inv.AvailableEntries[0].RowIndex == 3 && inv.AvailableEntries[0].AvailableNumber == 1, "First available key is Row 3 (#1)");
            Assert(inv.AvailableEntries[2].RowIndex == 6 && inv.AvailableEntries[2].AvailableNumber == 3, "Third available key skips keyless Row 5 -> Row 6 (#3)");

            // 2. Auto-Mode: exact Game name match + Broadcaster Whisper + OpenXML formula & Tabelle3 preservation
            plugin.CPH.Args["giveawayWinner"] = "WinnerOne";
            plugin.CPH.Args["giveawayWinnerLogin"] = "winnerone";
            plugin.CPH.Args["giveawayPrize"] = "Sigma Theory";
            plugin.ClaimGiveawayKey();

            Assert(plugin.CPH.SentWhispers.Count == 1, "Whisper was sent on Auto-Mode claim");
            Assert(plugin.CPH.SentWhispers[0].UserLogin == "winnerone", "Whisper recipient is winnerone");
            Assert(plugin.CPH.SentWhispers[0].UseBotAccount == false, "Whisper used Broadcaster account (bot=false)");
            Assert(plugin.CPH.SentWhispers[0].Message.IndexOf("KEY-BBB-222", StringComparison.Ordinal) >= 0, "Whisper contains matched Sigma Theory key KEY-BBB-222");
            Assert(plugin.CPH.SentMessages.Count == 1 && plugin.CPH.SentMessages[0].IndexOf("KEY-BBB-222", StringComparison.Ordinal) < 0, "Chat confirmation does NOT leak raw key");

            // Inspect .xlsx XML directly to verify formulas, Tabelle3, table1.xml & fullCalcOnLoad="1"
            using (var zip = ZipFile.OpenRead(xlsxPath))
            {
                XNamespace m = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
                XDocument wbDoc = XDocument.Load(zip.GetEntry("xl/workbook.xml").Open());
                string fullCalc = wbDoc.Root.Element(m + "calcPr").Attribute("fullCalcOnLoad")?.Value;
                Assert(fullCalc == "1", "xl/workbook.xml sets fullCalcOnLoad='1' for automatic Excel recalculation");
                Assert(zip.GetEntry("xl/tables/table1.xml") != null, "xl/tables/table1.xml preserved");
                Assert(zip.GetEntry("xl/worksheets/sheet2.xml") != null, "Tabelle3 (sheet2.xml) preserved");

                XDocument s2Doc = XDocument.Load(zip.GetEntry("xl/worksheets/sheet2.xml").Open());
                Assert(s2Doc.ToString().IndexOf("COUNTA(Tabelle1!B2:B7)", StringComparison.Ordinal) >= 0, "Tabelle3 statistics formula preserved intact");

                XDocument s1Doc = XDocument.Load(zip.GetEntry("xl/worksheets/sheet1.xml").Open());
                string s1Xml = s1Doc.ToString();
                Assert(s1Xml.IndexOf("SUBTOTAL(3,B$2:B4)", StringComparison.Ordinal) >= 0, "Row 4 SUBTOTAL formula preserved intact");
                Assert(s1Xml.IndexOf("COUNTA(B2:B7)-COUNTA(F2:F7)", StringComparison.Ordinal) >= 0, "Cell J1 COUNTA formula preserved intact");
            }

            string errRead;
            Assert(CPHInline.ExcelWorkbookEngine.ReadSingleCell(xlsxPath, "Tabelle1", "E4", out errRead) == "WinnerOne", "Excel E4 updated to WinnerOne");
            Assert(CPHInline.ExcelWorkbookEngine.ReadSingleCell(xlsxPath, "Tabelle1", "F4", out errRead) == "x", "Excel F4 updated to 'x'");

            // 3. Number-Pick Mode (1 bis N, counting ONLY currently unused keys = 3!)
            settings.SelectionMode = "winner_pick_number";
            settings.PickTimeoutSec = 30;
            plugin.SaveSettingsForTest(settings);
            plugin.CPH.Args.Clear();
            plugin.CPH.SentMessages.Clear();
            plugin.CPH.SentWhispers.Clear();

            plugin.CPH.Args["giveawayWinner"] = "PickerUser";
            plugin.CPH.Args["giveawayWinnerLogin"] = "pickeruser";
            plugin.CPH.Args["giveawayWinnerId"] = "uid-picker";
            plugin.ClaimGiveawayKey();

            Assert(plugin.CPH.SentWhispers.Count == 0, "Number-Pick mode does not whisper before user picks");
            Assert(plugin.CPH.SentMessages.Count == 1 && plugin.CPH.SentMessages[0].IndexOf("1 bis 3", StringComparison.Ordinal) >= 0, "Number-Pick chat prompt shows '1 bis 3' (only remaining unused keys)");

            // Wrong user tries to pick -> denied
            plugin.CPH.Args.Clear();
            plugin.CPH.Args["user"] = "RandomGuy";
            plugin.CPH.Args["userName"] = "randomguy";
            plugin.CPH.Args["userId"] = "uid-other";
            plugin.CPH.Args["rawInput"] = "2";
            plugin.HandlePickCommand();
            Assert(plugin.CPH.SentWhispers.Count == 0, "Wrong user cannot pick winner's number");

            // Winner picks out-of-range (4 > 3) -> denied
            plugin.CPH.Args["user"] = "PickerUser";
            plugin.CPH.Args["userName"] = "pickeruser";
            plugin.CPH.Args["userId"] = "uid-picker";
            plugin.CPH.Args["rawInput"] = "4";
            plugin.HandlePickCommand();
            Assert(plugin.CPH.SentWhispers.Count == 0, "Out-of-range pick (4 > 3) is rejected");

            // Winner picks #2 -> remaining unused keys are Row 3 (#1 Beat Hazard 2), Row 6 (#2 Hades), Row 7 (#3 Celeste) -> must deliver Row 6 (KEY-CCC-333)!
            plugin.CPH.Args["rawInput"] = "2";
            plugin.HandlePickCommand();
            Assert(plugin.CPH.SentWhispers.Count == 1 && plugin.CPH.SentWhispers[0].Message.IndexOf("KEY-CCC-333", StringComparison.Ordinal) >= 0, "Pick #2 delivered 2nd unused key (Hades / KEY-CCC-333, skipping used Row 4 & empty Row 5)");
            Assert(CPHInline.ExcelWorkbookEngine.ReadSingleCell(xlsxPath, "Tabelle1", "E6", out errRead) == "PickerUser", "Excel E6 updated to PickerUser");
            Assert(CPHInline.ExcelWorkbookEngine.ReadSingleCell(xlsxPath, "Tabelle1", "F6", out errRead) == "x", "Excel F6 updated to 'x'");

            // 4. Number-Pick Timeout Auto-Random Fallback
            plugin.CPH.Args.Clear();
            plugin.CPH.SentWhispers.Clear();
            plugin.CPH.Args["giveawayWinner"] = "SlowWinner";
            plugin.CPH.Args["giveawayWinnerLogin"] = "slowwinner";
            plugin.CPH.Args["giveawayWinnerId"] = "uid-slow";
            plugin.ClaimGiveawayKey();
            plugin.FakeUtcNow = plugin.FakeUtcNow.AddSeconds(60);
            plugin.MaintenanceTick();
            Assert(plugin.CPH.SentWhispers.Count == 1 && plugin.CPH.SentWhispers[0].UserLogin == "slowwinner", "MaintenanceTick auto-picks random key on timeout and whispers winner");

            // 5. Generic reusable ExcelReadCell / ExcelWriteCell & PrepareNextPrize
            plugin.CPH.Args.Clear();
            Assert(plugin.PrepareNextPrize(), "PrepareNextPrize succeeds with 1 remaining key");
            Assert(!string.IsNullOrEmpty(plugin.CPH.Args["excelNextPrize"] as string), "PrepareNextPrize sets excelNextPrize & giveawayPrize");

            plugin.CPH.Args.Clear();
            plugin.CPH.Args["excelCellRef"] = "G2";
            plugin.CPH.Args["excelValue"] = "CustomNote";
            Assert(plugin.ExcelWriteCell(), "Generic ExcelWriteCell writes G2");
            plugin.CPH.Args.Clear();
            plugin.CPH.Args["excelCellRef"] = "G2";
            Assert(plugin.ExcelReadCell() && (plugin.CPH.Args["excelCellValue"] as string) == "CustomNote", "Generic ExcelReadCell reads back G2='CustomNote'");

            // 6. Test against user's uploaded Giveaways_-_Template.xlsx if present
            string uploadedTemplate = "/home/antigravity/upload/8d28d077-a479-4327-939c-94ae9bf57fc3/Giveaways_-_Template.xlsx";
            if (File.Exists(uploadedTemplate))
            {
                string tplCopy = Path.Combine(tmpRoot, "TemplateCopy.xlsx");
                File.Copy(uploadedTemplate, tplCopy, true);
                var tplRead = CPHInline.ExcelWorkbookEngine.ReadSheetRows(tplCopy, "Tabelle1", 1);
                Assert(tplRead.Success && tplRead.ResolvedSheetName == "Tabelle1", "Real Giveaways_-_Template.xlsx reads cleanly");
                Assert(tplRead.HeaderToColumn.ContainsKey("Keys") && tplRead.HeaderToColumn["Keys"] == "B", "Template header 'Keys' mapped to B");
                Assert(tplRead.HeaderToColumn.ContainsKey("Used") && tplRead.HeaderToColumn["Used"] == "F", "Template header 'Used' mapped to F");
                Assert(tplRead.CellJ1Formula.IndexOf("COUNTA", StringComparison.OrdinalIgnoreCase) >= 0, "Template J1 COUNTA formula detected");
            }

            // 7. Broadcaster permission & Shared Chat Guest block
            plugin.CPH.Args.Clear();
            plugin.CPH.SentMessages.Clear();
            plugin.CPH.Args["user"] = "GuestBroadcaster";
            plugin.CPH.Args["userName"] = "broadcasterlogin";
            plugin.CPH.Args["isBroadcaster"] = "true";
            plugin.CPH.Args["isFromSharedChatGuest"] = "true";
            plugin.CheckUpdateManual();
            Assert(plugin.CPH.SentMessages.Count == 1 && plugin.CPH.SentMessages[0].IndexOf("Broadcaster", StringComparison.OrdinalIgnoreCase) >= 0, "Shared Chat guest blocked from broadcaster-only !excelUpdate");

            // 8. Release Key & Re-Raffle Key (unlocked + locked Excel)
            var invBeforeRelease = plugin.LoadInventoryForTest(settings);
            int availBeforeRelease = invBeforeRelease.AvailableCount;
            var relRes = plugin.ReleaseKeyForTest(settings, invBeforeRelease, 6, "KEY-CCC-333", "Hades", "PickerUser");
            Assert(relRes.Success && relRes.ExcelSynced && !relRes.Queued, "ReleaseClaimedKey succeeds and syncs to Excel");
            Assert(CPHInline.ExcelWorkbookEngine.ReadSingleCell(xlsxPath, "Tabelle1", "E6", out errRead) == "", "Excel E6 cleared after key release");
            Assert(CPHInline.ExcelWorkbookEngine.ReadSingleCell(xlsxPath, "Tabelle1", "F6", out errRead) == "", "Excel F6 cleared after key release");
            var invAfterRelease = plugin.LoadInventoryForTest(settings);
            Assert(invAfterRelease.AvailableCount == availBeforeRelease + 1, "Available keys count incremented after release");

            // PrepareKeyForReraffle on a used key (Row 2 -> OLD-KEY-000)
            plugin.CPH.RunActions.Clear();
            var reraffleRes = plugin.PrepareReraffleForTest(settings, invAfterRelease, 2, "OLD-KEY-000", "Hollow Knight", "WinnerOne", true);
            Assert(reraffleRes.Success && reraffleRes.ExcelSynced, "PrepareKeyForReraffle releases used key and sets next prize");
            Assert((plugin.CPH.Args["excelNextPrize"] as string) == "Hollow Knight", "PrepareKeyForReraffle sets excelNextPrize to Hollow Knight");
            Assert((plugin.CPH.Args["giveawayPrize"] as string) == "Hollow Knight", "PrepareKeyForReraffle sets giveawayPrize to Hollow Knight");
            Assert(plugin.CPH.RunActions.Count == 1 && plugin.CPH.RunActions[0] == "[Giveaway] - Start Template (Stream Deck / Online Deck)", "PrepareKeyForReraffle auto-starts sbot_giveaway action");
            Assert(CPHInline.ExcelWorkbookEngine.ReadSingleCell(xlsxPath, "Tabelle1", "F2", out errRead) == "", "Excel F2 cleared after re-raffle prep");

            // ClaimGiveawayKey with active pinned re-raffle delivers EXACT pinned key even when winner_pick_number is active
            settings.SelectionMode = "winner_pick_number";
            plugin.SaveSettingsForTest(settings);
            plugin.CPH.Args.Clear();
            plugin.CPH.SentWhispers.Clear();
            plugin.CPH.Args["giveawayWinner"] = "ReraffleWinner";
            plugin.CPH.Args["giveawayWinnerLogin"] = "rerafflewinner";
            plugin.CPH.Args["giveawayPrize"] = "Hollow Knight";
            plugin.ClaimGiveawayKey();
            Assert(plugin.CPH.SentWhispers.Count == 1 && plugin.CPH.SentWhispers[0].Message.Contains("OLD-KEY-000"), "ClaimGiveawayKey delivers exact pinned re-raffle key even in winner_pick_number mode");
            Assert(CPHInline.ExcelWorkbookEngine.ReadSingleCell(xlsxPath, "Tabelle1", "E2", out errRead) == "ReraffleWinner", "Excel E2 updated to ReraffleWinner after pinned re-raffle claim");
            settings.SelectionMode = "auto_match_random";
            plugin.SaveSettingsForTest(settings);

            // 9. Security Fix 1: Execute() with empty or unknown excelAction MUST NOT issue a key
            plugin.CPH.Args.Clear();
            plugin.CPH.SentWhispers.Clear();
            plugin.CPH.Args["user"] = "AccidentalViewer";
            plugin.CPH.Args["userName"] = "accidentalviewer";
            plugin.Execute();
            Assert(plugin.CPH.SentWhispers.Count == 0, "Execute() with empty excelAction does NOT issue a key");
            plugin.CPH.Args["excelAction"] = "typo_action";
            plugin.Execute();
            Assert(plugin.CPH.SentWhispers.Count == 0, "Execute() with unknown excelAction does NOT issue a key");

            // 10. DefaultUpdateChannel is 'stable'
            var defaultSettings = CPHInline.PluginSettings.CreateDefaults();
            Assert(defaultSettings.UpdateChannel == "stable", "DefaultUpdateChannel is 'stable'");

            // 11. Security: Empty user/userId no longer gets broadcaster/admin permission
            plugin.CPH.Args.Clear();
            plugin.CPH.SentMessages.Clear();
            plugin.CheckUpdateManual();
            Assert(plugin.CPH.SentMessages.Count == 1 && plugin.CPH.SentMessages[0].IndexOf("Broadcaster", StringComparison.OrdinalIgnoreCase) >= 0, "Empty user/userId trigger is denied broadcaster-only !excelUpdate");

            // 12. Security: HandlePickCommand preserves pending pick state when Excel read fails (!inv.Success)
            settings.SelectionMode = "winner_pick_number";
            plugin.SaveSettingsForTest(settings);
            plugin.CPH.Args.Clear();
            plugin.CPH.SentMessages.Clear();
            plugin.CPH.SentWhispers.Clear();
            plugin.CPH.Args["giveawayWinner"] = "KeepPickUser";
            plugin.CPH.Args["giveawayWinnerLogin"] = "keeppickuser";
            plugin.CPH.Args["giveawayWinnerId"] = "uid-keep";
            plugin.ClaimGiveawayKey();
            Assert(plugin.CPH.GetGlobalVar<string>("sbot_excel_key_manager_pick_active", true) == "true", "Pick session started");

            string savedPath = settings.ExcelFilePath;
            settings.ExcelFilePath = Path.Combine(tmpRoot, "DoesNotExist.xlsx");
            plugin.SaveSettingsForTest(settings);
            plugin.CPH.Args.Clear();
            plugin.CPH.Args["user"] = "KeepPickUser";
            plugin.CPH.Args["userName"] = "keeppickuser";
            plugin.CPH.Args["userId"] = "uid-keep";
            plugin.CPH.Args["rawInput"] = "1";
            plugin.HandlePickCommand();
            Assert(plugin.CPH.GetGlobalVar<string>("sbot_excel_key_manager_pick_active", true) == "true", "HandlePickCommand preserves active pick state on Excel read failure");
            settings.ExcelFilePath = savedPath;
            plugin.SaveSettingsForTest(settings);

            // 13. Excel integrity: SetFullCalcOnLoad inserts missing <calcPr> before <extLst> (after <sheets>)
            string extXlsx = Path.Combine(tmpRoot, "ExtLstTest.xlsx");
            using (var zip = ZipFile.Open(extXlsx, ZipArchiveMode.Create))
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
                    "<sheets><sheet name=\"Tabelle1\" sheetId=\"1\" r:id=\"rId1\"/></sheets>" +
                    "<extLst><ext uri=\"{00000000-0000-0000-0000-000000000000}\"/></extLst>" +
                    "</workbook>");
                WriteZipEntry(zip, "xl/_rels/workbook.xml.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                    "</Relationships>");
                WriteZipEntry(zip, "xl/worksheets/sheet1.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>" +
                    "<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>Val</t></is></c></row>" +
                    "</sheetData></worksheet>");
            }
            var extWrite = CPHInline.ExcelWorkbookEngine.ApplyCellUpdates(extXlsx, "Tabelle1", new List<CPHInline.ExcelCellUpdate> { new CPHInline.ExcelCellUpdate(2, "A", "Hello") }, null, 0, DateTime.UtcNow);
            Assert(extWrite.Success, "ApplyCellUpdates succeeds with File.Replace on workbook with extLst");
            using (var zip = ZipFile.OpenRead(extXlsx))
            {
                XNamespace m = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
                XDocument wbDoc = XDocument.Load(zip.GetEntry("xl/workbook.xml").Open());
                var children = new List<XElement>(wbDoc.Root.Elements());
                int idxSheets = children.FindIndex(e => e.Name == m + "sheets");
                int idxCalcPr = children.FindIndex(e => e.Name == m + "calcPr");
                int idxExtLst = children.FindIndex(e => e.Name == m + "extLst");
                Assert(idxSheets >= 0 && idxCalcPr > idxSheets && idxCalcPr < idxExtLst, "SetFullCalcOnLoad inserts <calcPr> after <sheets> and before <extLst>");
            }

            // 14. Security Fix 3: Corrupt claimed_ledger.json aborts ClaimGiveawayKey before whispering
            string ledgerPath = Path.Combine(tmpRoot, "plugins", "sbot_excel_key_manager", "data", "claimed_ledger.json");
            File.WriteAllText(ledgerPath, "{ CORRUPT JSON !!!", new UTF8Encoding(false));
            settings.SelectionMode = "auto_match_fifo";
            plugin.SaveSettingsForTest(settings);
            plugin.CPH.Args.Clear();
            plugin.CPH.SentWhispers.Clear();
            plugin.CPH.Args["giveawayWinner"] = "BlockedWinner";
            plugin.CPH.Args["giveawayWinnerLogin"] = "blockedwinner";
            plugin.ClaimGiveawayKey();
            Assert(plugin.CPH.SentWhispers.Count == 0, "Corrupt claimed_ledger.json aborts key delivery before whispering");

            // 15. Multilingual GUI & OS auto-detection (8 languages + unknown->en + custom->en)
            var langCases = new[]
            {
                new[] { "de-DE", "de" }, new[] { "en-US", "en" }, new[] { "es-ES", "es" },
                new[] { "fr-FR", "fr" }, new[] { "pt-BR", "pt-br" }, new[] { "tr-TR", "tr" },
                new[] { "nl-NL", "nl" }, new[] { "pl-PL", "pl" }, new[] { "ja-JP", "en" }, new[] { "", "en" }
            };
            foreach (var lc in langCases)
            {
                plugin.MockOsCulture = lc[0];
                Assert(plugin.CallDetectSystemLanguage() == lc[1], $"OS culture '{lc[0]}' -> '{lc[1]}'");
            }
            Assert(plugin.CallResolveGuiLanguage("custom") == "en", "ResolveGuiLanguage('custom') == 'en'");
            Assert(plugin.CallResolveGuiLanguage("unknown_lang") == "en", "ResolveGuiLanguage(unknown) == 'en'");
            Assert(plugin.CallUiText("btn_save", "en") == "💾 Save", "UiText('btn_save', 'en')");

            Console.WriteLine($"\n=== TEST SUMMARY: {_passed} passed, {_failed} failed ===");
            return _failed == 0 ? 0 : 1;
        }
        finally
        {
            try { if (Directory.Exists(tmpRoot)) Directory.Delete(tmpRoot, true); } catch { }
        }
    }
}
