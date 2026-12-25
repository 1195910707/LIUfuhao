using System;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;

[assembly: ComVisible(true)]
[assembly: Guid("A8C3F1D2-4E5B-4678-9A0B-1C2D3E4F5A6B")]

namespace WordSciAI
{
    [ComImport]
    [Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        void OnConnection(
            [MarshalAs(UnmanagedType.IDispatch)] object Application,
            int ConnectMode,
            [MarshalAs(UnmanagedType.IDispatch)] object AddInInst,
            [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        void OnDisconnection(
            int RemoveMode,
            [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        void OnAddInsUpdate(
            [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        void OnStartupComplete(
            [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        void OnBeginShutdown(
            [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    [ComImport]
    [Guid("000C0396-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonExtensibility
    {
        string GetCustomUI(string RibbonID);
    }

    [ComImport]
    [Guid("000C0395-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IRibbonControl
    {
        string Id { get; }
        [return: MarshalAs(UnmanagedType.IDispatch)]
        object Context { get; }
        string Tag { get; }
    }

    [ComVisible(true)]
    [Guid("D4E7A2C1-8F3B-4A9E-B1C2-5E6F7A8B9C0D")]
    [ProgId("WordSciAI.Connect")]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public class Connect : IDTExtensibility2, IRibbonExtensibility
    {
        private const string BaseUrl = "http://127.0.0.1:18765";

        public void OnConnection(object Application, int ConnectMode, object AddInInst, ref Array custom) { }
        public void OnDisconnection(int RemoveMode, ref Array custom) { }
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) { }

        public string GetCustomUI(string RibbonID)
        {
            return
                "<customUI xmlns=\"http://schemas.microsoft.com/office/2009/07/customui\">" +
                "  <ribbon>" +
                "    <tabs>" +
                "      <tab id=\"TabSciAI\" label=\"SCI AI\">" +
                "        <group id=\"GrpSciAI\" label=\"SCI 论文助手\">" +
                "          <button id=\"BtnToggleSidebar\" label=\"打开/隐藏侧边栏\" size=\"large\" imageMso=\"ReviewShowOrHideMarkup\" onAction=\"OnSciAIClick\" tag=\"toggle\" />" +
                "          <button id=\"BtnPolish\" label=\"一键修订润色\" size=\"large\" imageMso=\"ReviewTrackChanges\" onAction=\"OnSciAIClick\" tag=\"polish\" />" +
                "          <button id=\"BtnComment\" label=\"审稿批注审查\" size=\"large\" imageMso=\"ReviewNewComment\" onAction=\"OnSciAIClick\" tag=\"comment\" />" +
                "          <button id=\"BtnSettings\" label=\"API 与术语设置\" size=\"large\" imageMso=\"ControlProperties\" onAction=\"OnSciAIClick\" tag=\"settings\" />" +
                "        </group>" +
                "      </tab>" +
                "    </tabs>" +
                "  </ribbon>" +
                "</customUI>";
        }

        public void OnSciAIClick(IRibbonControl control)
        {
            string action = "toggle";
            try
            {
                if (control != null && !string.IsNullOrEmpty(control.Tag))
                {
                    action = control.Tag;
                }
            }
            catch { }

            ThreadPool.QueueUserWorkItem(_ => SendCommandOrLaunch(action));
        }

        private static bool PostCommand(string action, int timeoutMs)
        {
            try
            {
                var req = (HttpWebRequest)WebRequest.Create(BaseUrl + "/command");
                req.Method = "POST";
                req.ContentType = "application/json; charset=utf-8";
                req.Timeout = timeoutMs;
                req.ReadWriteTimeout = timeoutMs;
                byte[] data = Encoding.UTF8.GetBytes("{\"action\":\"" + action + "\"}");
                req.ContentLength = data.Length;
                using (var stream = req.GetRequestStream())
                {
                    stream.Write(data, 0, data.Length);
                }
                using (var resp = (HttpWebResponse)req.GetResponse())
                {
                    return (int)resp.StatusCode == 200;
                }
            }
            catch
            {
                return false;
            }
        }

        private static bool CheckHealth()
        {
            try
            {
                var req = (HttpWebRequest)WebRequest.Create(BaseUrl + "/health");
                req.Method = "GET";
                req.Timeout = 400;
                using (var resp = (HttpWebResponse)req.GetResponse())
                {
                    return (int)resp.StatusCode == 200;
                }
            }
            catch
            {
                return false;
            }
        }

        private static void SendCommandOrLaunch(string action)
        {
            if (PostCommand(action, 600))
            {
                return;
            }

            try
            {
                string dllDir = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location);
                string rootDir = Directory.GetParent(dllDir).FullName;
                string vbsPath = Path.Combine(rootDir, "start_silent.vbs");
                if (File.Exists(vbsPath))
                {
                    var psi = new ProcessStartInfo
                    {
                        FileName = "wscript.exe",
                        Arguments = "\"" + vbsPath + "\"",
                        WorkingDirectory = rootDir,
                        UseShellExecute = true,
                        WindowStyle = ProcessWindowStyle.Hidden
                    };
                    Process.Start(psi);

                    for (int i = 0; i < 20; i++)
                    {
                        Thread.Sleep(300);
                        if (CheckHealth())
                        {
                            // Wait briefly for Qt main loop to connect signals
                            Thread.Sleep(250);
                            if (action != "toggle")
                            {
                                PostCommand(action, 1000);
                            }
                            return;
                        }
                    }
                }
            }
            catch { }
        }
    }
}
