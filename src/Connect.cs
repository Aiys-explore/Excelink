using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Extensibility;
using Office = Microsoft.Office.Core;

namespace Excelink.Word
{
    [ComVisible(true)]
    [Guid(ComIdentity.ConnectClsid)]
    [ProgId(ComIdentity.ProgId)]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public sealed class Connect : Object, IDTExtensibility2, Office.IRibbonExtensibility, Office.ICustomTaskPaneConsumer
    {
        private System.Threading.EventWaitHandle _devActive;
        private dynamic _wordApplication;
        private Office.ICTPFactory _taskPaneFactory;
        private Office.CustomTaskPane _taskPane;
        private TaskPaneControl _taskPaneControl;
        private ExcelWordLinkService _service;
        private int _windowId;
        private Timer _pending;
        private readonly Guid _events = new Guid("00020A01-0000-0000-C000-000000000046");
        private Action _changed;
        private bool _busy;
#if !EXCELINK_RELEASE
        private DevPane _devPane;
#endif
        private void SchedulePane()
        {
            if (_pending==null || _busy) return;
            _pending.Stop();
            _pending.Start();
        }

        public void OnConnection(object application, ext_ConnectMode connectMode, object addInInst, ref Array custom)
        {
            if (!DevSession.CanActivate()) return;
            _wordApplication = application;
            _service = new ExcelWordLinkService(application);
            _pending = new Timer {Interval=350};
            _pending.Tick += delegate {
                _pending.Stop();
                if (_busy) return;
                try { EnsureTaskPane(false); }
                catch (Exception e) { SetStatus(e.Message); }
            };
            _devActive = DevSession.MarkActive();
#if EXCELINK_RELEASE
            ReleaseSession.Start();
#endif
#if !EXCELINK_RELEASE
            _devPane = new DevPane(application);
#endif
            _changed = SchedulePane;
            try { ComEventsHelper.Combine(application, _events, 3, _changed); }
            catch (COMException) { /* Ribbon also binds to the active window. */ }
        }

        public void OnDisconnection(ext_DisconnectMode removeMode, ref Array custom)
        {
            if (_wordApplication == null) return;
#if !EXCELINK_RELEASE
            _devPane?.Dispose();
            _devPane = null;
#endif
            if (_devActive != null) { _devActive.Dispose(); _devActive = null; }
            if (_pending != null) { _pending.Dispose(); _pending=null; }
            try { ComEventsHelper.Remove((object)_wordApplication, _events, 3, _changed); } catch {}
            DropPane();
            _taskPaneFactory = null;
            _wordApplication = null;
#if EXCELINK_RELEASE
            ReleaseSession.Stop(removeMode == ext_DisconnectMode.ext_dm_HostShutdown);
#endif
        }

        public void OnAddInsUpdate(ref Array custom)
        {
        }

        public void OnStartupComplete(ref Array custom)
        {
        }

        public void OnBeginShutdown(ref Array custom)
        {
        }

        public string GetCustomUI(string ribbonId)
        {
#if EXCELINK_RELEASE
            return RibbonXml;
#else
            if (_wordApplication == null) return "";
            return RibbonXml.Replace("id=\"Excelink", "id=\"ExcelinkDev")
                            .Replace("label=\"Excelink\"", "label=\"Excelink DEV\"");
#endif
        }

        public void CTPFactoryAvailable(Office.ICTPFactory CTPFactoryInst)
        {
            _taskPaneFactory = CTPFactoryInst;
            SchedulePane();
        }

        internal bool TryBeginWork()
        {
            if (_busy) return false;
            _busy = true;
            return true;
        }
        internal void EndWork() { _busy = false; }

        public void ShowTaskPane(object control)
        {
            try { EnsureTaskPane(true); }
            catch (Exception e) { ShowError(e); }
        }

        public void SelectSource(object control) { Run(_service.ChooseSource); }
        public void LoadMapping(object control) { Run(_service.SelectMappingFileAndLoad); }
        public void ScanFields(object control) { Run(_service.ScanFields); }
        public void RefreshAllExcelLinks(object control) { Run(_service.RefreshAllLinks); }

        private void Run(Func<string> action)
        {
            if (!TryBeginWork()) return;
            try
            {
                EnsureTaskPane(true);
                string result=action();
                _taskPaneControl.RefreshLinks();
                SetStatus(result);
            }
            catch (Exception error) { ShowError(error); }
            finally { EndWork(); }
        }
        private void DropPane()
        {
            try { if (_taskPane!=null) _taskPane.Delete(); } catch (COMException) {}
            _taskPane=null;
            _taskPaneControl=null;
            _windowId=0;
        }
        private void EnsureTaskPane(bool requested)
        {
            if (_taskPaneFactory==null || _wordApplication.ActiveProtectedViewWindow!=null || _wordApplication.Documents.Count==0)
            {
                if (requested) throw new InvalidOperationException("请先打开可编辑的 Word 文档。");
                return;
            }
            if (!DevSession.AcceptDocument((string)_wordApplication.ActiveDocument.FullName))
            {
                DropPane();
                if (requested) throw new InvalidOperationException(DevSession.Message);
                return;
            }
            dynamic window = _wordApplication.ActiveWindow;
            int hwnd = window.Hwnd;
            if (_taskPane != null && (_windowId != hwnd || _taskPaneControl==null || _taskPaneControl.IsDisposed))
                DropPane();
            if (_taskPane == null)
            {
                _taskPane = _taskPaneFactory.CreateCTP(ComIdentity.TaskPaneProgId, ComIdentity.Title, (object)window);
#if EXCELINK_RELEASE
                _taskPane.DockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionRight;
#else
                _taskPane.DockPosition = Office.MsoCTPDockPosition.msoCTPDockPositionLeft;
#endif
                _taskPane.Width = 415;
                _windowId=hwnd;
                _taskPaneControl = _taskPane.ContentControl as TaskPaneControl;
                if (_taskPaneControl == null) throw new InvalidOperationException("无法初始化 Excelink面板。");
                _taskPaneControl.CurrentService = _service;
                _taskPaneControl.Host = this;
                _taskPane.Visible = true;
            }
            if (requested) _taskPane.Visible = true;
#if !EXCELINK_RELEASE
            if (_taskPane.Visible) _devPane?.OnPaneReady(hwnd);
#endif
            _taskPaneControl.RefreshLinks();
        }

        private void SetStatus(string message)
        {
            if (_taskPaneControl != null)
            {
                _taskPaneControl.SetStatus(message);
            }
        }

        private static void ShowError(Exception error)
        {
            MessageBox.Show(error.Message, ComIdentity.Title, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }

        // Keep the embedded XML identical in LF source archives and CRLF checkouts.
        private const string RibbonXml = @"<?xml version=""1.0"" encoding=""UTF-8""?>" + "\n" +
            @"<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui"">" + "\n" +
            @"  <ribbon>" + "\n" +
            @"    <tabs>" + "\n" +
            @"      <tab id=""ExcelinkExcelWordTab"" label=""Excelink""><group id=""ExcelinkExcelWordGroup"" label=""字段管理""><button id=""ExcelinkShowPane"" label=""打开联动面板"" size=""large"" imageMso=""FileOpen"" onAction=""ShowTaskPane""/><button id=""ExcelinkSelectExcel"" label=""设置 Excel 来源"" size=""large"" imageMso=""FileOpen"" onAction=""SelectSource""/><button id=""ExcelinkLinkCell"" label=""监测字段"" imageMso=""TableInsert"" onAction=""ScanFields""/><button id=""ExcelinkImportMap"" label=""批量导入映射"" imageMso=""FileOpen"" onAction=""LoadMapping""/><button id=""ExcelinkRefreshAll"" label=""更新全文档"" imageMso=""RefreshAll"" onAction=""RefreshAllExcelLinks""/></group></tab>" + "\n" +
            @"    </tabs>" + "\n" +
            @"  </ribbon>" + "\n" +
            @"</customUI>";
    }
}
