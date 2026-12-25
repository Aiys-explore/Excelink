using System;
using System.Drawing;
using System.Windows.Forms;
#if EXCELINK_RELEASE
using Session = Excelink.Word.ReleaseSession;
using Stage = Excelink.Word.ReleaseSession.Stage;
#else
using Session = Excelink.Word.DevUpdateSession;
using Stage = Excelink.Word.DevUpdateSession.Stage;
#endif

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
                Session.Access(cancelling ? null : displayed, cancelling);
                // A double-click must not immediately cancel or restart an upgrade.
                allowClick = DateTime.UtcNow.AddSeconds(1);
                RefreshOffer(UpdateClient.Available);
            };
        }

        internal void RefreshOffer(Version target)
        {
#if !EXCELINK_RELEASE
            if (target == null && !cancelling && header.Height == normal) return;
#endif
            var stage = Session.Access();
            cancelling = stage == Stage.Downloading || stage == Stage.Waiting;
#if !EXCELINK_RELEASE
            cancelling |= stage == Stage.Requested || stage == Stage.Cancelling;
#endif
#if EXCELINK_RELEASE
            cancelling |= stage == Stage.Rollback || stage == Stage.RollingBack;
#endif
            bool show = cancelling ||
#if EXCELINK_RELEASE
                stage == Stage.Failed ||
#endif
                (target != null && UpdateClient.Enabled);
            float height = show ? normal + 36 : normal;
            if (header.Height != height) header.Height = height;
            Visible = show;
            if (!show) return;
            displayed = target;
            action.Enabled = DateTime.UtcNow >= allowClick && stage != Stage.Missing &&
#if !EXCELINK_RELEASE
                stage != Stage.Cancelling &&
#endif
                (cancelling || !UpdateClient.Busy);
#if EXCELINK_RELEASE
            bool back = stage == Stage.Rollback || stage == Stage.RollingBack;
            if (stage == Stage.Failed && target == null) action.Enabled = false;
            action.Text = stage == Stage.Failed && target == null ? "未切换" : cancelling ? (back ? "取消回退" : "取消操作") : "升级到 " + target;
            switch (stage)
            {
                case Stage.Missing: status.Text = "请使用完整安装包"; break;
                case Stage.Failed: status.Text = "未完成，点「版本更新」查原因"; break;
                case Stage.Downloading: status.Text = "下载校验中，请先保留 Word"; break;
                case Stage.Rollback: status.Text = "正在校验上一版…"; break;
                case Stage.RollingBack: status.Text = "已校验，退出所有 Word 后回退"; break;
                case Stage.Waiting: status.Text = "已校验，退出所有 Word 后安装"; break;
                default: status.Text = "校验完成后再退出 Word"; break;
            }
#else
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
#endif
        }
    }
}
