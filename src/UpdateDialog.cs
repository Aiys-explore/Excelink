using System;
using System.Drawing;
using System.Windows.Forms;

namespace Excelink.Word
{
    internal sealed class UpdateDialog : Form
    {
        private readonly Timer timer = new Timer { Interval = 250 };
        private readonly CheckBox auto = new CheckBox { Text = "允许联网，每天自动检查 GitHub 更新", AutoSize = true };
        private readonly Label message = new Label { Dock = DockStyle.Fill };
        private readonly Button check = new Button { Text = "检查更新", AutoSize = true };
#if UPDATE_TOOL
        private readonly Button install = new Button { Text = "下载并升级", AutoSize = true };
        private readonly Button rollback = new Button { Text = "回退", AutoSize = true };
        private readonly string previous = UpdateClient.RollbackVersion();
        private bool applying;
#elif EXCELINK_RELEASE
        private readonly Button rollback = new Button { Text = "回退", AutoSize = true };
        private readonly string previous = UpdateClient.RollbackVersion();
#endif

        internal UpdateDialog()
        {
#if UPDATE_TOOL
            Text = ComIdentity.Title + " · 独立更新器";
#else
            Text = ComIdentity.Title + " · 版本更新";
#endif
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
#if !UPDATE_TOOL
            MinimizeBox = ShowInTaskbar = false;
#endif
            StartPosition = FormStartPosition.CenterParent;
            AutoScaleMode = AutoScaleMode.Font;
            ClientSize = new Size(472, 254);
            var body = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(16), ColumnCount = 1, RowCount = 6 };
            foreach (var size in new[] {32,32,40,48,30,40})
                body.RowStyles.Add(new RowStyle(SizeType.Absolute, size));
            var title = new Label { Text = ComIdentity.Title + "   v" + UpdateClient.Current, Dock = DockStyle.Fill,
                Font = new Font(Font, FontStyle.Bold), ForeColor = Color.FromArgb(14,77,93) };
            body.Controls.Add(title);
            auto.Checked = UpdateClient.Enabled;
            body.Controls.Add(auto);
            body.Controls.Add(new Label { Dock = DockStyle.Fill, Text =
#if EXCELINK_RELEASE
                "正式通道 · 选择升级或回退后，请保存并退出所有 Word。"
#elif UPDATE_TOOL
                "DEV 通道 · 确认下载后，退出测试 Word 即可安装。"
#else
                "DEV 通道 · 在窗格点升级，退出测试 Word 后自动安装。"
#endif
                + "\n不上传文档、底稿或文件路径。" });
            body.Controls.Add(message);
            body.Controls.Add(new Label { Dock = DockStyle.Fill, AutoEllipsis = true, Text = UpdateClient.LastResult() });
            var actions = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, Margin = Padding.Empty };
            var close = new Button { Text = "关闭", DialogResult = DialogResult.Cancel, AutoSize = true };
#if UPDATE_TOOL
            actions.Controls.AddRange(new Control[] { check, install, rollback, close });
            if (previous != null) rollback.Text = "回退 " + previous;
            Shown += delegate { if (auto.Checked) UpdateClient.Check(false); };
            FormClosing += (s,e) => {
                if (applying && UpdateClient.Busy)
                {
                    e.Cancel = true;
                    if (MessageBox.Show(this,"取消等待并保留当前版本？",Text,MessageBoxButtons.YesNo) == DialogResult.Yes)
                        UpdateClient.Cancel = true;
                }
            };
#else
            actions.Controls.Add(check);
#if EXCELINK_RELEASE
            if (previous != null)
            {
                rollback.Text = "回退 " + previous;
                actions.Controls.Add(rollback);
                rollback.Click += delegate {
                    if (MessageBox.Show(this,"保存并退出所有 Word 后回退到 " + previous +
                        "？文档不会随版本回退。", Text, MessageBoxButtons.YesNo,
                        MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
                    if (ReleaseSession.Access(Version.Parse(previous),false,true) == ReleaseSession.Stage.Rollback)
                        Close();
                    else MessageBox.Show(this,"未能提交回退，请检查安装及上次更新结果。", Text);
                };
            }
#endif
            actions.Controls.Add(close);
#endif
            body.Controls.Add(actions);
            Controls.Add(body);
            CancelButton = close;
            auto.Click += delegate {
                try { UpdateClient.SetEnabled(auto.Checked); }
                catch (Exception) { auto.Checked = UpdateClient.Enabled; MessageBox.Show(this, "无法保存更新设置。", Text); }
                RefreshState();
            };
            check.Click += delegate { UpdateClient.Check(false); RefreshState(); };
#if UPDATE_TOOL
            install.Click += delegate { Confirm(false); };
            rollback.Click += delegate { Confirm(true); };
#endif
            timer.Tick += delegate { RefreshState(); };
            RefreshState();
            timer.Start();
        }

#if UPDATE_TOOL
        private void Confirm(bool back)
        {
            string action = back ? "回退到 " + previous : "下载、校验并升级到 " + UpdateClient.Available;
            if (MessageBox.Show(this, "确认将 " + ComIdentity.Title + " " + action + "？\n请等待准备完成，再保存文档并退出 Word。不会强制关闭窗口。",
                Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;
            applying = true;
            UpdateClient.Schedule(back);
            RefreshState();
        }

#endif
        private void RefreshState()
        {
            bool busy = UpdateClient.Busy;
            auto.Enabled = !busy && !UpdateClient.Finished;
            check.Enabled = auto.Enabled && auto.Checked;
            message.Text = !auto.Checked && !busy && !UpdateClient.Finished ?
                "已关闭联网检查，有上版记录时可离线回退。" : UpdateClient.Status;
#if UPDATE_TOOL
            install.Enabled = check.Enabled && UpdateClient.Available != null;
            rollback.Enabled = auto.Enabled && previous != null;
            if (!busy) applying = false;
#else
#if EXCELINK_RELEASE
            var stage = ReleaseSession.Access();
            bool ready = stage == ReleaseSession.Stage.Ready || stage == ReleaseSession.Stage.Failed;
            rollback.Enabled = ready && !busy;
            if (!ready && stage != ReleaseSession.Stage.Missing) auto.Enabled = check.Enabled = false;
            message.Text += stage == ReleaseSession.Stage.Missing ?
                "\n更新不可用，请用完整正式安装包。" :
                ready ? "\n请等窗格提示可以退出，再关闭所有 Word。" : "\n已提交操作，可在窗格中取消。";
#else
            bool manual = DevUpdateSession.Access() == DevUpdateSession.Stage.Missing;
            message.Text += manual ? "\n一键升级不可用，请用完整新包的 Start-Dev.bat 重开。" :
                "\n如需回退，请打开原包的 ExcelinkDev.Update.exe。";
#endif
#endif
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) timer.Dispose();
            base.Dispose(disposing);
        }

        internal static Control Header(Label title, RowStyle height)
        {
            var row = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, Margin = Padding.Empty };
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,116));
            var button = new Button { Text = "版本更新", Dock = DockStyle.Fill, Margin = Padding.Empty };
            row.Controls.Add(title,0,0);
            row.Controls.Add(button,1,0);
#if !UPDATE_TOOL
            var upgrade = new DevUpgradeBar(height);
            row.RowCount = 2;
            row.RowStyles.Add(new RowStyle(SizeType.Absolute, height.Height));
            row.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            row.Controls.Add(upgrade,0,1);
            row.SetColumnSpan(upgrade,2);
#endif
            var poll = new Timer { Interval = 600 };
            Action refresh = () => {
                UpdateClient.Check(true);
                var target = UpdateClient.Available;
#if !UPDATE_TOOL
                upgrade.RefreshOffer(target);
#else
                string text = target != null ? "新版本 " + target : "版本更新";
                if (text != button.Text) button.Text = text;
#endif
            };
            button.Click += delegate { using (var dlg = new UpdateDialog()) dlg.ShowDialog(button); refresh(); };
            poll.Tick += delegate { refresh(); };
            button.Disposed += delegate { poll.Dispose(); };
            button.HandleCreated += delegate { UpdateClient.Check(true); refresh(); poll.Start(); };
            return row;
        }
    }
}
