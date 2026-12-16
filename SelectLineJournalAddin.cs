// SelectLine Kontaktjournal - Outlook COM-Add-In.
//
// Gives Outlook a real ribbon button (and QAT entry) 'SL ablegen'. The button
// writes the EntryIDs of the selected mails to
//   %LOCALAPPDATA%\SelectLineJournal\journal_trigger.json
// The window-less station (sl_journal_hotkey.pyw) polls that file and journals
// the mails in SelectLine - tenant by mailbox, no dialog.
//
// No Office interop assembly is referenced: the Office interfaces are declared
// here by their published GUIDs and Outlook's application object is used
// late-bound (dynamic), so the DLL compiles with plain csc.exe (.NET Framework
// 4 ships with Windows).
//
// Build (on the target machine):
//   csc /target:library /out:SelectLineJournalAddin.dll SelectLineJournalAddin.cs
// Register per-user with register_addin.ps1 (HKCU keys only, no admin), then
// restart Outlook.

using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Reflection;

[assembly: AssemblyVersion("1.0.0.0")]

namespace SelectLineJournal
{
    [ComVisible(true)]
    [Guid("7D5F4B1E-9C2A-4F6B-8E3D-1A2B3C4D5E6F")]
    [ProgId("SelectLineJournal.Addin")]
    public class Addin : IDTExtensibility2, IRibbonExtensibility
    {
        private dynamic _app;

        // ---- IDTExtensibility2 ---------------------------------------------
        public void OnConnection(
            [MarshalAs(UnmanagedType.IDispatch)] object application,
            ext_ConnectMode connectMode,
            [MarshalAs(UnmanagedType.IDispatch)] object addInInst,
            ref Array custom)
        {
            Log("OnConnection mode=" + connectMode +
                " app=" + (application == null ? "null" : application.GetType().Name));
            _app = application;
        }

        public void OnDisconnection(ext_DisconnectMode removeMode, ref Array custom)
        {
            _app = null;
        }

        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnCompletion(ref Array custom) { }

        // ---- IRibbonExtensibility ------------------------------------------
        public string GetCustomUI(string ribbonID)
        {
            Log("GetCustomUI ribbonID=" + ribbonID);
            return @"<?xml version=""1.0"" encoding=""UTF-8""?>
<ribbon xmlns=""http://schemas.microsoft.com/office/2006/01/25/ribbon"">
  <tab id=""slTab"" label=""SelectLine"">
    <group id=""slGroup"" label=""Kontaktjournal"">
      <button id=""slAblegen"" label=""SL ablegen"" size=""large"" showImage=""false""
              onAction=""OnAction""
              supertip=""Markierte Mails im SelectLine-Kontaktjournal ablegen. Mandant = Mailbox der Mail."" />
    </group>
  </tab>
</ribbon>";
        }

        private static void Log(string msg)
        {
            try
            {
                string dir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "SelectLineJournal");
                Directory.CreateDirectory(dir);
                File.AppendAllText(Path.Combine(dir, "addin_net.log"),
                    DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + " " + msg + Environment.NewLine);
            }
            catch { }
        }

        public void OnAction(IRibbonControl control)
        {
            try
            {
                int n = JournalSelection();
                TryStatusBar("SelectLine: " + n + " Mail(s) ans Journal-Team uebergeben");
            }
            catch (Exception ex)
            {
                Log("OnAction FEHLER: " + ex);
                TryStatusBar("SelectLine: " + ex.Message);
            }
        }

        // ---- the work -------------------------------------------------------
        private int JournalSelection()
        {
            if (_app == null)
            {
                throw new InvalidOperationException("Outlook nicht verbunden");
            }
            dynamic explorer = _app.ActiveExplorer;
            dynamic selection = explorer.Selection;
            int count = (int)selection.Count;
            StringBuilder ids = new StringBuilder();
            int mails = 0;
            for (int i = 1; i <= count; i++)
            {
                dynamic item = selection[i];
                if ((int)item.Class != 4)   // olMail
                {
                    continue;
                }
                string entryId = (string)item.EntryID;
                if (ids.Length > 0)
                {
                    ids.Append(',');
                }
                ids.Append('"').Append(entryId).Append('"');
                mails++;
            }
            if (mails == 0)
            {
                throw new InvalidOperationException("Keine E-Mail ausgewaehlt");
            }

            string dir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "SelectLineJournal");
            Directory.CreateDirectory(dir);
            long ts = DateTimeOffset.UtcNow.ToUnixTimeSeconds();
            string json = "{\"ts\": " + ts + ", \"source\": \"ribbon\", \"count\": " + mails +
                          ", \"ids\": [" + ids + "]}";
            File.WriteAllText(Path.Combine(dir, "journal_trigger.json"), json,
                              new UTF8Encoding(false));
            Log("OnAction: " + mails + " Mail(s) uebergeben");
            return mails;
        }

        private void TryStatusBar(string text)
        {
            try { _app.ActiveExplorer.StatusBar = text; }
            catch { }
        }
    }

    public enum ext_ConnectMode
    {
        ext_cm_None = 0,
        ext_cm_NotFirstTime = 1,
        ext_cm_New = 2,
        ext_cm_Startup = 3,
    }

    public enum ext_DisconnectMode
    {
        ext_dm_UserClosed = 0,
        ext_dm_UIShutDown = 1,
        ext_dm_Removal = 2,
    }

    // ---- Office interfaces, declared by their published GUIDs -------------
    [ComImport]
    [Guid("000C0B00-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IDTExtensibility2
    {
        [DispId(1)]
        void OnConnection(
            [In][MarshalAs(UnmanagedType.IDispatch)] object application,
            [In] ext_ConnectMode connectMode,
            [In][MarshalAs(UnmanagedType.IDispatch)] object addInInst,
            [In][Out] ref Array custom);

        [DispId(2)]
        void OnDisconnection([In] ext_DisconnectMode removeMode, [In][Out] ref Array custom);

        [DispId(3)]
        void OnAddInsUpdate([In][Out] ref Array custom);

        [DispId(4)]
        void OnStartupComplete([In][Out] ref Array custom);

        [DispId(5)]
        void OnCompletion([In][Out] ref Array custom);
    }

    [ComImport]
    [Guid("000C0B12-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonExtensibility
    {
        [DispId(1)]
        [return: MarshalAs(UnmanagedType.BStr)]
        string GetCustomUI([In][MarshalAs(UnmanagedType.BStr)] string ribbonID);
    }

    [ComImport]
    [Guid("000C0B05-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonControl
    {
        [DispId(1)]
        string Id { get; }

        [DispId(2)]
        string Context { get; }

        [DispId(3)]
        string ContextID { get; }
    }
}
