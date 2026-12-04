// PDFQuickSign — per-user Classic Outlook COM add-in, no VBA or Send().
// Compiled on the user's Windows PC using .NET Framework 4.x csc.exe.
// Strong-name signed via csc.exe /keyfile:PDFQuickSign.snk (stable token on every repair).
using System;
using System.IO;
using System.Text;
using System.Diagnostics;
using System.Reflection;
using System.Runtime.InteropServices;
using Microsoft.Win32;
using System.Windows.Forms;

[assembly: AssemblyVersion("1.0.0.0")]
[assembly: AssemblyFileVersion("1.0.0.0")]

namespace PDFQuickSign.OutlookAddin
{
    [ComVisible(true)]
    [Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        [DispId(1)] void OnConnection([MarshalAs(UnmanagedType.IDispatch)] object Application,
            int ConnectMode, [MarshalAs(UnmanagedType.IDispatch)] object AddInInst,
            [In, Out, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(2)] void OnDisconnection(int RemoveMode,
            [In, Out, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(3)] void OnAddInsUpdate(
            [In, Out, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(4)] void OnStartupComplete(
            [In, Out, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
        [DispId(5)] void OnBeginShutdown(
            [In, Out, MarshalAs(UnmanagedType.SafeArray, SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
    }

    [ComVisible(true)]
    [Guid("000C0396-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility
    {
        [DispId(1)] [return: MarshalAs(UnmanagedType.BStr)]
        string GetCustomUI([MarshalAs(UnmanagedType.BStr)] string RibbonID);
    }

    [ComVisible(true)]
    [Guid("7F479C15-83EB-455F-A49D-FB09B19CFC26")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IRibbonCallbacks
    {
        [DispId(1)] void SignCurrentMail([MarshalAs(UnmanagedType.IDispatch)] object control);
    }

    [ComVisible(true)]
    [Guid("9BF4B814-5C3D-4A65-8FB9-7C14EA986FE2")]
    [ProgId("PDFQuickSign.OutlookAddin.Connect")]
    [ClassInterface(ClassInterfaceType.None)]
    [ComDefaultInterface(typeof(IRibbonCallbacks))]
    public class Connect : IRibbonCallbacks, IDTExtensibility2, IRibbonExtensibility
    {
        private object outlookApp;
        private static void Audit(string line)
        {
            // Do not record mail subjects, addresses or message content.
            try
            {
                string root = Path.Combine(Environment.GetFolderPath(
                    Environment.SpecialFolder.LocalApplicationData), "PDFQuickSign", "OutlookAddin");
                Directory.CreateDirectory(root);
                File.AppendAllText(Path.Combine(root, "addin_load.log"),
                    DateTime.Now.ToString("s") + " " + line + Environment.NewLine,
                    Encoding.UTF8);
            }
            catch { /* A logging failure must never prevent Outlook startup. */ }
        }
        private static object Prop(object obj, string name)
        {
            return obj.GetType().InvokeMember(name, BindingFlags.GetProperty, null, obj, new object[0]);
        }
        private static object Call(object obj, string name, params object[] args)
        {
            return obj.GetType().InvokeMember(name, BindingFlags.InvokeMethod, null, obj, args);
        }
        public void OnConnection(object Application, int ConnectMode, object AddInInst, ref Array custom)
        { outlookApp = Application; Audit("OnConnection: Outlook called the COM add-in"); }
        public void OnDisconnection(int RemoveMode, ref Array custom) { outlookApp = null; Audit("OnDisconnection"); }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { outlookApp = null; }

        public string GetCustomUI(string ribbonId)
        {
            Audit("GetCustomUI: " + ribbonId);
            // Dedicated lightweight ribbon tab works on Explorer and mail Inspector.
            if (ribbonId != "Microsoft.Outlook.Explorer" &&
                ribbonId != "Microsoft.Outlook.Mail.Read") return null;
            return "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\">" +
                "<ribbon><tabs><tab id=\"pdfQuickSignTab\" label=\"文件簽署\">" +
                "<group id=\"pdfQuickSignGroup\" label=\"PDFQuickSign\">" +
                "<button id=\"pdfQuickSignButton\" size=\"large\" label=\"簽署文件\" " +
                "imageMso=\"SignatureLineInsert\" onAction=\"SignCurrentMail\" " +
                "screentip=\"簽署這封郵件的 PDF／Office 附件\" " +
                "supertip=\"開啟 PDFQuickSign 簽署 PDF 或 Office 文件，完成後可回覆或全部回覆。絕不自動寄送。\"/>" +
                "</group></tab></tabs></ribbon></customUI>";
        }

        public void SignCurrentMail(object control)
        {
            try
            {
                if (outlookApp == null) throw new InvalidOperationException("Outlook 尚未完成初始化");
                object mail = null;
                object context = null;
                try { context = Prop(control, "Context"); } catch { }
                if (context == null)
                {
                    try { context = Call(outlookApp, "ActiveInspector"); } catch { }
                    if (context == null) context = Call(outlookApp, "ActiveExplorer");
                }
                // Prefer the exact Inspector/Explorer that owns the clicked ribbon button.
                try { mail = Prop(context, "CurrentItem"); } catch { }
                if (mail == null)
                {
                    object selection = Prop(context, "Selection");
                    int count = Convert.ToInt32(Prop(selection, "Count"));
                    if (count != 1) throw new InvalidOperationException("請在 Outlook 選取一封郵件");
                    mail = Call(selection, "Item", 1);
                }
                if (Convert.ToInt32(Prop(mail, "Class")) != 43)
                    throw new InvalidOperationException("選取的項目不是一般電子郵件");
                object attachments = Prop(mail, "Attachments");
                bool supportedFound = false;
                int total = Convert.ToInt32(Prop(attachments, "Count"));
                for (int i = 1; i <= total; i++)
                {
                    object att = Call(attachments, "Item", i);
                    string filename = Convert.ToString(Prop(att, "FileName"));
                    string extension = Path.GetExtension(filename);
                    if (extension.Equals(".pdf", StringComparison.OrdinalIgnoreCase) ||
                        extension.Equals(".docx", StringComparison.OrdinalIgnoreCase) ||
                        extension.Equals(".xlsx", StringComparison.OrdinalIgnoreCase) ||
                        extension.Equals(".pptx", StringComparison.OrdinalIgnoreCase)) supportedFound = true;
                }
                if (!supportedFound) throw new InvalidOperationException("這封郵件沒有可簽署的 PDF 或 Office 附件");
                string entry = Convert.ToString(Prop(mail, "EntryID"));
                string store = Convert.ToString(Prop(Prop(mail, "Parent"), "StoreID"));
                if (String.IsNullOrEmpty(entry) || String.IsNullOrEmpty(store))
                    throw new InvalidOperationException("郵件沒有可追蹤識別碼，請先儲存郵件");
                using (RegistryKey k = Registry.CurrentUser.OpenSubKey(@"Software\PDFQuickSign"))
                {
                    if (k == null) throw new InvalidOperationException("尚未執行 PDFQuickSign");
                    string exe = Convert.ToString(k.GetValue("ExePath", ""));
                    string folder = Convert.ToString(k.GetValue("InstallPath", ""));
                    string bat = Path.Combine(folder, "START.bat");
                    bool useExe = File.Exists(exe);
                    if (!useExe && !File.Exists(bat))
                        throw new InvalidOperationException("找不到 PDFQuickSign，請先啟動程式一次");
                    string job = Path.Combine(Path.GetTempPath(), "PDFQuickSign_" + Guid.NewGuid().ToString("N") + ".txt");
                    try
                    {
                        File.WriteAllText(job, entry + "\n" + store + "\n", new UTF8Encoding(false));
                        ProcessStartInfo psi = new ProcessStartInfo();
                        psi.FileName = useExe ? exe : bat;
                        psi.Arguments = "--outlook-job \"" + job + "\"";
                        psi.WorkingDirectory = useExe ? Path.GetDirectoryName(exe) : folder;
                        psi.UseShellExecute = !useExe;
                        Process.Start(psi);
                    }
                    catch { try { File.Delete(job); } catch { } throw; }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "PDFQuickSign Outlook 整合", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }
    }
}
