using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using System.Runtime.InteropServices;

namespace Excelink.Word
{
    [ComVisible(true)]
    [Guid(ComIdentity.TaskPaneClsid)]
    [ProgId(ComIdentity.TaskPaneProgId)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class TaskPaneControl : UserControl
    {
        internal ExcelWordLinkService CurrentService { get; set; }

        private readonly Label _status;
        private readonly TextBox _value=new TextBox{Dock=DockStyle.Fill,AccessibleName="编辑当前值"};
        private readonly Button _toWord=new Button{Text="更新 Word",Dock=DockStyle.Fill,Enabled=false};
        private readonly Button _toExcel=new Button{Text="回写 Excel",Dock=DockStyle.Fill,Enabled=false};
        private readonly Label _hint=new Label{Text="双击定位正文，选中后在下方编辑当前值",Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleLeft,AutoEllipsis=true};
        private readonly ListView _links;
        private readonly TextBox _workbookPath;
        private readonly ComboBox _formatKind;
        private readonly NumericUpDown _decimals;
        private readonly CheckBox _thousands;
        private readonly CheckBox _zeroAsDash;
        private readonly CheckBox _negativeParentheses;
        private List<ExcelLinkInfo> _linkItems = new List<ExcelLinkInfo>();

        public TaskPaneControl()
        {
            Dock = DockStyle.Fill;
            BackColor = Color.White;

            var layout = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 17,
                Padding = new Padding(10),
                AutoSize = false
            };
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 58));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 34));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 34));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 34));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 34));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 28));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 30));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 34));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 34));

            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
            layout.RowStyles.Insert(7,new RowStyle(SizeType.Absolute,26));
            layout.RowStyles.Insert(8,new RowStyle(SizeType.Absolute,33));
            var title = new Label
            {
                Text = "Excelink · Excel 来源路径",
                Dock = DockStyle.Fill,
                Font = new Font(SystemFonts.DefaultFont, FontStyle.Bold),
                TextAlign = ContentAlignment.MiddleLeft
            };
            _workbookPath = new TextBox
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                Multiline = true, WordWrap = true, AccessibleName = "Excel 来源完整路径",
                ScrollBars = ScrollBars.Vertical,
                BackColor = SystemColors.Window,
                Text = "当前链接 Excel 路径将在导入后显示。"
            };
            var selectExcel = new Button { Text = "设置 Excel 来源", Dock = DockStyle.Fill };
            var insert = new Button { Text = "监测字段", Dock = DockStyle.Fill };
            var loadMapping = new Button { Text = "批量导入映射文件", Dock = DockStyle.Fill };
            var refresh = new Button { Text = "更新全文档", Dock = DockStyle.Fill };

            _links = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                GridLines = true,
                HideSelection = false,
                MultiSelect = false,
                ShowItemToolTips = true
            };
            _links.Columns.Add("Word 字段", 129);
            _links.Columns.Add("工作表!单元格", 108);
            _links.Columns.Add("当前值", 114,HorizontalAlignment.Right);
            _links.Columns.Add("Excel 文件", 200);
            _links.Columns.Add("Word 位置", 105);
            _links.Columns.Add("格式", 150);

            var formatTitle = new Label { Text = "选中字段的显示格式", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft };
            _formatKind = new ComboBox { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList };
            _formatKind.Items.AddRange(new object[] { "Auto", "Number", "Percent", "Text" });
            _formatKind.SelectedIndex = 0;
            _decimals = new NumericUpDown { Dock = DockStyle.Fill, Minimum = 0, Maximum = 8, Value = 0 };
            _thousands = new CheckBox { Text = "千分位符", Dock = DockStyle.Fill, Checked = true };
            _zeroAsDash = new CheckBox { Text = "零显示为 -", Dock = DockStyle.Fill };
            _negativeParentheses = new CheckBox { Text = "负数用括号", Dock = DockStyle.Fill };
            var applyFormat = new Button { Text = "应用格式并刷新选中字段", Dock = DockStyle.Fill };
            _status = new Label
            {
                Text = "在 Word 输入 {{AUDIT}}，点击监测字段。",
                Dock = DockStyle.Fill,
                AutoSize = false, AutoEllipsis = true,
                ForeColor = Color.DarkSlateGray,
                TextAlign = ContentAlignment.TopLeft
            };

            selectExcel.Click += delegate { Execute(delegate { return CurrentService.ChooseSource(); }, true); };
            insert.Click += delegate { Execute(delegate { return CurrentService.ScanFields(); }, true); };
            loadMapping.Click += delegate { Execute(delegate {return CurrentService.SelectMappingFileAndLoad();}, true); };
            refresh.Click += delegate { Execute(delegate { return CurrentService.RefreshAllLinks(); }, true); };
            applyFormat.Click += delegate { Execute(ApplySelectedFormat, true); };
            _links.SelectedIndexChanged += delegate { LoadSelectedFormat(); };

            layout.Controls.Add(title, 0, 0);
            layout.Controls.Add(_workbookPath, 0, 1);
            layout.Controls.Add(selectExcel, 0, 2);
            layout.Controls.Add(insert, 0, 3);
            layout.Controls.Add(loadMapping, 0, 4);
            layout.Controls.Add(refresh, 0, 5);
            layout.Controls.Add(_links, 0, 6);
            var editor=new TableLayoutPanel{ColumnCount=3,RowCount=1,Dock=DockStyle.Fill,Margin=Padding.Empty};
            editor.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            editor.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,90));
            editor.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,90));
            editor.Controls.Add(_value,0,0);editor.Controls.Add(_toWord,1,0);editor.Controls.Add(_toExcel,2,0);
            _value.Enabled=false;
            _toWord.Click+=delegate {Execute(()=>CurrentService.UpdateWord(Selected(),_value.Text),true);};
            _toExcel.Click+=delegate {Execute(()=>CurrentService.WriteExcel(Selected(),_value.Text),false);};
            _links.DoubleClick+=delegate {Execute(()=>{var item=Selected();CurrentService.Locate(item);return "已定位 "+item.Metadata.FieldId;},false);};
            _links.MouseClick+=delegate(object sender,MouseEventArgs e){
                var hit=_links.HitTest(e.Location);
                if(hit.Item!=null && hit.SubItem==hit.Item.SubItems[2]){_value.Focus();_value.SelectAll();}
            };
            layout.Controls.Add(_hint,0,7);
            layout.Controls.Add(editor,0,8);
            layout.Controls.Add(formatTitle, 0, 9);
            layout.Controls.Add(_formatKind, 0, 10);
            layout.Controls.Add(_decimals, 0, 11);
            layout.Controls.Add(_thousands, 0, 12);
            layout.Controls.Add(_zeroAsDash, 0, 13);
            layout.Controls.Add(_negativeParentheses, 0, 14);
            layout.Controls.Add(applyFormat,0,15);
            layout.Controls.Add(_status,0,16);
            layout.AutoScroll = true;
            _links.MinimumSize = new Size(0,75);
            _status.Click += delegate { if (_status.Text.Length > 40) MessageBox.Show(_status.Text, "联动详情"); };
            Controls.Add(layout);
        }

        internal void SetStatus(string message)
        {
            if (InvokeRequired)
            {
                BeginInvoke(new Action<string>(SetStatus), message);
                return;
            }
            _status.Text = message;
        }

        internal void RefreshLinks()
        {
            if (CurrentService == null)
            {
                return;
            }
            string keep=_links.SelectedIndices.Count==0?null:Selected().Metadata.LinkId;
            _linkItems = CurrentService.GetDocumentLinks();
            _links.BeginUpdate();
            try
            {
                _links.Items.Clear();
                string workbookPath = string.Empty;
                foreach (ExcelLinkInfo item in _linkItems)
                {
                    ExcelLinkMetadata metadata = item.Metadata;
                    var row = new ListViewItem(metadata.FieldId);
                    row.SubItems.Add(metadata.Mapped?metadata.SheetName+"!"+metadata.Address:"待映射");
                    row.SubItems.Add(item.CurrentValue);
                    row.SubItems.Add(metadata.WorkbookPath??"");
                    row.SubItems.Add(string.IsNullOrEmpty(metadata.WordLocation)?"手工插入":metadata.WordLocation);
                    row.SubItems.Add(metadata.FormatLabel());
                    row.ToolTipText = metadata.FieldId + "  " + item.CurrentValue + "\n" + metadata.WorkbookPath + "\n" + metadata.SheetName + "!" + metadata.Address;
                    _links.Items.Add(row);
                    if(keep==metadata.LinkId)row.Selected=true;
                    if (string.IsNullOrWhiteSpace(workbookPath))
                    {
                        workbookPath = metadata.WorkbookPath ?? string.Empty;
                    }
                }
                string selected = CurrentService.SelectionPath();
                if (!string.IsNullOrEmpty(selected)) workbookPath=selected;
                ShowPath(workbookPath);
            }
            finally
            {
                _links.EndUpdate();
                LoadSelectedFormat();
                if(_links.SelectedItems.Count>0)_links.SelectedItems[0].EnsureVisible();
            }
        }

        private void ShowPath(string path)
        {
            _workbookPath.Text=string.IsNullOrEmpty(path)?"请选择 Excel 或导入映射。":path;
            _workbookPath.Select(0,0);
            _workbookPath.ScrollToCaret();
        }

        private string ApplySelectedFormat()
        {
            if (_links.SelectedIndices.Count == 0 || _links.SelectedIndices[0] >= _linkItems.Count)
            {
                throw new InvalidOperationException("请先在右侧列表中选择一个联动字段。");
            }
            ExcelLinkMetadata metadata = _linkItems[_links.SelectedIndices[0]].Metadata;
            string result = CurrentService.UpdateLinkFormat(
                metadata.LinkId,
                Convert.ToString(_formatKind.SelectedItem, System.Globalization.CultureInfo.InvariantCulture),
                (int)_decimals.Value,
                _thousands.Checked,
                _zeroAsDash.Checked,
                _negativeParentheses.Checked);
            return result;
        }

        private ExcelLinkInfo Selected()
        {
            if(_links.SelectedIndices.Count==0) throw new InvalidOperationException("请选中一个字段。");
            return _linkItems[_links.SelectedIndices[0]];
        }

        private void LoadSelectedFormat()
        {
            if (_links.SelectedIndices.Count == 0 || _links.SelectedIndices[0] >= _linkItems.Count)
            {
                _toWord.Enabled=_toExcel.Enabled=_value.Enabled=false;
                _value.Clear();
                _hint.Text="双击定位正文，选中后在下方编辑当前值";
                return;
            }
            var selected=Selected();
            ExcelLinkMetadata metadata=selected.Metadata;
            _value.Enabled=_toWord.Enabled=true;
            _toExcel.Enabled=metadata.Mapped && metadata.Writable && string.Equals(Path.GetExtension(metadata.WorkbookPath),".xlsx",StringComparison.OrdinalIgnoreCase);
            _value.Text=selected.CurrentValue;
            _hint.Text="当前值 · "+metadata.FieldId+(_toExcel.Enabled?"  / 可申请回写":"  / Excel 只读");
            ShowPath(metadata.Mapped?metadata.WorkbookPath:CurrentService.SelectionPath());
            int index = _formatKind.Items.IndexOf(metadata.FormatKind ?? "Auto");
            _formatKind.SelectedIndex = index >= 0 ? index : 0;
            _decimals.Value = Math.Max(_decimals.Minimum, Math.Min(_decimals.Maximum, metadata.Decimals));
            _thousands.Checked = metadata.Thousands;
            _zeroAsDash.Checked = metadata.ZeroAsDash;
            _negativeParentheses.Checked = metadata.NegativeParentheses;
        }

        private void Execute(Func<string> action, bool refresh)
        {
            try
            {
                if (CurrentService == null)
                {
                    throw new InvalidOperationException("联动服务尚未初始化。");
                }
                SetStatus(action());
                if (refresh)
                {
                    RefreshLinks();
                }
            }
            catch (Exception error)
            {
                SetStatus(error.Message);
                MessageBox.Show(error.Message, "Excelink", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
