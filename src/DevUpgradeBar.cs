#if !EXCELINK_RELEASE
using System;
using System.Drawing;
using System.Windows.Forms;
using Stage = Excelink.Word.DevUpdateSession.Stage;

namespace Excelink.Word
{
    internal sealed class DevUpgradeBar : TableLayoutPanel
    {
        private readonly RowStyle header;
        private readonly float normal;
        private readonly Button action;
        private readonly Label status;
        private Version displayed;
        private bool cancelling;
        private DateTime allowClick;

        internal DevUpgradeBar(RowStyle header)
        {
            this.header = header;
            normal = header.Height;
            Visible = false;
            Dock = DockStyle.Fill;
            Margin = Padding.Empty;
            ColumnCount = 2;
            RowCount = 1;
            ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,128));
            BackColor = Color.FromArgb(231,245,245);
            ForeColor = Color.FromArgb(14,77,93);
            status = new Label { Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, AutoEllipsis = true };
            action = new Button { Dock = DockStyle.Fill, Margin = new Padding(2), UseVisualStyleBackColor = true };
            Controls.Add(status,0,0);
            Controls.Add(action,1,0);
            action.Click += delegate {
                if (DateTime.UtcNow < allowClick) return;
                DevUpdateSession.Access(cancelling ? null : displayed, cancelling);
                // A double-click must not immediately cancel or restart an upgrade.
                allowClick = DateTime.UtcNow.AddSeconds(1);
                RefreshOffer(UpdateClient.Available);
            };
        }

        internal void RefreshOffer(Version target)
        {
            if (target == null && !cancelling && header.Height == normal) return;
            var stage = DevUpdateSession.Access();
            cancelling = stage == Stage.Requested || stage == Stage.Downloading ||
                stage == Stage.Waiting || stage == Stage.Cancelling;
            bool show = cancelling || (target != null && UpdateClient.Enabled);
            float height = show ? normal + 36 : normal;
            if (header.Height != height) header.Height = height;
            Visible = show;
            if (!show) return;
            displayed = target;
            action.Enabled = DateTime.UtcNow >= allowClick && stage != Stage.Missing &&
                stage != Stage.Cancelling && (cancelling || !UpdateClient.Busy);
            action.Text = cancelling ? "取消升级" : "升级到 " + target;
            switch (stage)
            {
                case Stage.Missing: status.Text = "更新器未就绪，请重开 DEV"; break;
                case Stage.Failed: status.Text = "升级失败，点「版本更新」看原因"; break;
                case Stage.Requested:
                case Stage.Downloading: status.Text = "正在下载并校验…"; break;
                case Stage.Cancelling: status.Text = "正在取消升级…"; break;
                case Stage.Waiting: status.Text = "已校验，保存并退出测试 Word 即可安装"; break;
                default: status.Text = "立即下载，退出测试 Word 后安装"; break;
            }
        }
    }
}
#endif
