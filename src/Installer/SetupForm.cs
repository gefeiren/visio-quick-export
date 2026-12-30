using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace VisioQuickExport.Setup
{
    public class SetupForm : Form
    {
        private readonly bool _uninstallMode;
        private readonly bool _keepSettingsDefault;
        private readonly string _version;
        private readonly string _installDir;
        private float _scale = 1.0f;
        private int _exitCode;
        private bool _completed;
        private int _infoValueWidth;

        private Label _lblVisioState;
        private Label _lblStatus;
        private CheckBox _chkKeepSettings;
        private Button _btnPrimary;
        private Button _btnCancel;
        private OperationResult _pendingSelfDelete;

        private static readonly Color BgWindow = Color.FromArgb(244, 246, 249);
        private static readonly Color BgCard = Color.White;
        private static readonly Color BorderCard = Color.FromArgb(224, 229, 236);
        private static readonly Color BorderInput = Color.FromArgb(198, 206, 217);
        private static readonly Color AccentBlue = Color.FromArgb(0, 114, 198);
        private static readonly Color AccentHover = Color.FromArgb(16, 98, 174);
        private static readonly Color AccentPressed = Color.FromArgb(0, 82, 148);
        private static readonly Color TextPrimary = Color.FromArgb(31, 35, 40);
        private static readonly Color TextSecondary = Color.FromArgb(99, 108, 118);
        private static readonly Color BtnSecHover = Color.FromArgb(242, 245, 248);
        private static readonly Color BtnSecDown = Color.FromArgb(230, 235, 241);
        private static readonly Color SuccessGreen = Color.FromArgb(15, 123, 15);
        private static readonly Color WarningOrange = Color.FromArgb(157, 93, 0);
        private static readonly Color ErrorRed = Color.FromArgb(196, 43, 28);

        public int ExitCode
        {
            get { return _exitCode; }
        }

        public OperationResult PendingSelfDelete
        {
            get { return _pendingSelfDelete; }
        }

        public SetupForm(bool uninstallMode, bool keepSettings)
        {
            _uninstallMode = uninstallMode;
            _keepSettingsDefault = keepSettings;
            _version = InstallerEngine.GetVersion();
            _installDir = InstallerEngine.GetInstallDir();
            DetectDpiScale();
            InitializeUi();
            UpdateVisioState();
            this.Activated += delegate { if (!_completed) UpdateVisioState(); };
        }

        private void DetectDpiScale()
        {
            try
            {
                using (Graphics g = this.CreateGraphics())
                {
                    if (g.DpiX > 0)
                    {
                        _scale = g.DpiX / 96.0f;
                    }
                }
            }
            catch (Exception) { _scale = 1.0f; }
            if (_scale < 1.0f) _scale = 1.0f;
        }

        private int S(int px)
        {
            return (int)Math.Round(px * _scale);
        }

        private void InitializeUi()
        {
            this.SuspendLayout();

            this.Text = _uninstallMode ? "Visio 一键导出 卸载程序" : "Visio 一键导出 安装程序";
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = true;
            this.ShowInTaskbar = true;
            this.StartPosition = FormStartPosition.CenterScreen;
            this.AutoScaleMode = AutoScaleMode.None;
            this.BackColor = BgWindow;
            this.ForeColor = TextPrimary;

            Font titleFont = new Font("Microsoft YaHei UI", 15f, FontStyle.Bold);
            Font subtitleFont = new Font("Microsoft YaHei UI", 9f, FontStyle.Regular);
            Font sectionFont = new Font("Microsoft YaHei UI", 10f, FontStyle.Bold);
            Font bodyFont = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Regular);
            Font hintFont = new Font("Microsoft YaHei UI", 8.5f, FontStyle.Regular);
            this.Font = bodyFont;

            int formWidth = S(600);
            int outerPad = S(18);
            int cardWidth = formWidth - outerPad * 2;
            _infoValueWidth = cardWidth - S(32) - S(96) - S(10);

            TableLayoutPanel root = new TableLayoutPanel();
            root.ColumnCount = 1;
            root.RowCount = 3;
            root.Dock = DockStyle.Top;
            root.AutoSize = true;
            root.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            root.Padding = new Padding(outerPad, S(16), outerPad, S(14));
            root.BackColor = BgWindow;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, cardWidth));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            // 顶部标题卡片
            Panel cardHeader = CreateCardPanel(cardWidth, S(12));
            TableLayoutPanel headerGrid = CreateInnerTable(1);
            headerGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            Label lblTitle = new Label();
            lblTitle.Text = _uninstallMode ? "卸载 Visio 一键导出" : "安装 Visio 一键导出";
            lblTitle.Font = titleFont;
            lblTitle.ForeColor = TextPrimary;
            lblTitle.AutoSize = true;
            AddFullRow(headerGrid, lblTitle, new Padding(0, 0, 0, S(4)));

            Label lblSubtitle = new Label();
            lblSubtitle.Text = _uninstallMode
                ? string.Format("版本 {0}    移除 COM 加载项、注册表项与本地程序文件", _version)
                : string.Format("版本 {0}    部署到当前用户目录，无需管理员权限", _version);
            lblSubtitle.Font = subtitleFont;
            lblSubtitle.ForeColor = TextSecondary;
            lblSubtitle.AutoSize = true;
            lblSubtitle.MaximumSize = new Size(cardWidth - S(32), 0);
            AddFullRow(headerGrid, lblSubtitle, new Padding(0));
            cardHeader.Controls.Add(headerGrid);

            // 信息卡片
            Panel cardInfo = CreateCardPanel(cardWidth, S(12));
            TableLayoutPanel infoGrid = CreateInnerTable(2);
            infoGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, S(96)));
            infoGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            Label lblSection = new Label();
            lblSection.Text = _uninstallMode ? "卸载信息" : "安装信息";
            lblSection.Font = sectionFont;
            lblSection.ForeColor = TextPrimary;
            lblSection.AutoSize = true;
            AddFullRow(infoGrid, lblSection, new Padding(0, 0, 0, S(4)));
            infoGrid.SetColumnSpan(lblSection, 2);

            _lblVisioState = CreateValueLabel("");
            if (_uninstallMode)
            {
                AddInfoRow(infoGrid, "安装位置", CreateValueLabel(_installDir), bodyFont);
                AddInfoRow(infoGrid, "卸载范围", CreateValueLabel("移除 Visio 加载项、COM 注册、控制面板卸载项与应用文件。"), bodyFont);
                AddInfoRow(infoGrid, "环境检查", _lblVisioState, bodyFont);

                _chkKeepSettings = new CheckBox();
                _chkKeepSettings.Text = "保留导出配置 (settings.ini)";
                _chkKeepSettings.Font = bodyFont;
                _chkKeepSettings.ForeColor = TextPrimary;
                _chkKeepSettings.AutoSize = true;
                _chkKeepSettings.UseVisualStyleBackColor = true;
                _chkKeepSettings.Checked = _keepSettingsDefault;
                _chkKeepSettings.Margin = new Padding(0, S(4), 0, S(6));
                AddInfoRow(infoGrid, "配置处理", _chkKeepSettings, bodyFont);
                AddInfoRow(infoGrid, "配置说明", CreateValueLabel("勾选后保留导出目录、画质等配置；取消勾选将一并删除。"), hintFont);
            }
            else
            {
                AddInfoRow(infoGrid, "安装位置", CreateValueLabel(_installDir), bodyFont);
                AddInfoRow(infoGrid, "部署内容", CreateValueLabel("VisioQuickExport.Addin.dll、Uninstall.exe"), bodyFont);
                string settingsPath = Path.Combine(_installDir, InstallerEngine.SettingsFileName);
                string settingsText = File.Exists(settingsPath)
                    ? "检测到已有 settings.ini，安装时保留现有配置。"
                    : "首次安装时写入默认配置（600 DPI、固定导出目录）。";
                AddInfoRow(infoGrid, "配置文件", CreateValueLabel(settingsText), bodyFont);
                AddInfoRow(infoGrid, "环境检查", _lblVisioState, bodyFont);
            }
            cardInfo.Controls.Add(infoGrid);

            // 底部状态与按钮栏
            TableLayoutPanel footer = new TableLayoutPanel();
            footer.ColumnCount = 3;
            footer.RowCount = 2;
            footer.Dock = DockStyle.Fill;
            footer.AutoSize = true;
            footer.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            footer.Margin = new Padding(0, S(4), 0, 0);
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            footer.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            footer.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            _lblStatus = new Label();
            _lblStatus.Text = _uninstallMode ? "确认选项后即可开始卸载。" : "关闭 Visio 后即可开始安装。";
            _lblStatus.Font = hintFont;
            _lblStatus.ForeColor = TextSecondary;
            _lblStatus.AutoSize = true;
            _lblStatus.MaximumSize = new Size(cardWidth, 0);
            _lblStatus.Margin = new Padding(0, 0, 0, S(8));
            footer.Controls.Add(_lblStatus, 0, 0);
            footer.SetColumnSpan(_lblStatus, 3);

            int btnH = S(36);
            _btnPrimary = CreateButton(_uninstallMode ? "开始卸载" : "立即安装", bodyFont, S(112), btnH, true);
            _btnPrimary.Margin = new Padding(0, 0, S(8), 0);
            _btnPrimary.Click += OnPrimaryClick;

            _btnCancel = CreateButton("取消", bodyFont, S(88), btnH, false);
            _btnCancel.Margin = new Padding(0);
            _btnCancel.Click += delegate { this.Close(); };

            footer.Controls.Add(_btnPrimary, 1, 1);
            footer.Controls.Add(_btnCancel, 2, 1);

            root.Controls.Add(cardHeader, 0, 0);
            root.Controls.Add(cardInfo, 0, 1);
            root.Controls.Add(footer, 0, 2);

            this.Controls.Add(root);
            this.AcceptButton = _btnPrimary;
            this.CancelButton = _btnCancel;

            this.ResumeLayout(true);
            root.PerformLayout();

            int finalHeight = root.PreferredSize.Height + S(4);
            this.ClientSize = new Size(formWidth, finalHeight);
        }

        private void AddInfoRow(TableLayoutPanel grid, string caption, Control value, Font valueFont)
        {
            int row = grid.RowCount;
            grid.RowCount = row + 1;
            grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            Label lbl = new Label();
            lbl.Text = caption;
            lbl.Font = new Font("Microsoft YaHei UI", 9f, FontStyle.Regular);
            lbl.ForeColor = TextSecondary;
            lbl.AutoSize = true;
            lbl.Anchor = AnchorStyles.Left | AnchorStyles.Top;
            lbl.Margin = new Padding(0, S(6), S(8), S(6));

            value.Font = valueFont;
            if (!(value is Label)) value.ForeColor = TextPrimary;
            value.Margin = new Padding(0, S(4), 0, S(6));
            value.Anchor = AnchorStyles.Left | AnchorStyles.Top;

            grid.Controls.Add(lbl, 0, row);
            grid.Controls.Add(value, 1, row);
        }

        private Label CreateValueLabel(string text)
        {
            Label lbl = new Label();
            lbl.Text = text;
            lbl.Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Regular);
            lbl.ForeColor = TextPrimary;
            lbl.AutoSize = true;
            lbl.MaximumSize = new Size(_infoValueWidth, 0);
            lbl.Margin = new Padding(0);
            return lbl;
        }

        private void UpdateVisioState()
        {
            if (_lblVisioState == null) return;
            if (InstallerEngine.IsVisioRunning())
            {
                _lblVisioState.Text = "检测到 Microsoft Visio 正在运行，请先关闭所有 Visio 窗口。";
                _lblVisioState.ForeColor = WarningOrange;
            }
            else
            {
                _lblVisioState.Text = "未检测到正在运行的 Microsoft Visio 进程。";
                _lblVisioState.ForeColor = SuccessGreen;
            }
        }

        private void SetBusy(bool busy)
        {
            _btnPrimary.Enabled = !busy;
            _btnCancel.Enabled = !busy;
            if (_chkKeepSettings != null) _chkKeepSettings.Enabled = !busy;
            this.UseWaitCursor = busy;
            if (busy)
            {
                _lblStatus.Text = _uninstallMode ? "正在卸载..." : "正在安装...";
                _lblStatus.ForeColor = TextSecondary;
                _lblStatus.Refresh();
                this.Refresh();
            }
        }

        private void OnPrimaryClick(object sender, EventArgs e)
        {
            if (_completed)
            {
                this.Close();
                return;
            }
            if (InstallerEngine.IsVisioRunning())
            {
                UpdateVisioState();
                MessageBox.Show(this,
                    "检测到 Microsoft Visio 正在运行。\r\n请保存当前绘图并关闭所有 Visio 窗口，然后重试。",
                    "无法继续", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            SetBusy(true);
            try
            {
                OperationResult result = _uninstallMode
                    ? InstallerEngine.Uninstall(_chkKeepSettings != null && _chkKeepSettings.Checked)
                    : InstallerEngine.Install();
                if (result.Success)
                {
                    _pendingSelfDelete = result;
                    _completed = true;
                    _exitCode = 0;
                    _lblStatus.Text = result.Message;
                    _lblStatus.ForeColor = SuccessGreen;
                    _btnPrimary.Text = "关闭";
                    _btnPrimary.Enabled = true;
                    _btnCancel.Visible = false;
                    _btnCancel.Enabled = false;
                    this.UseWaitCursor = false;
                    if (!_uninstallMode)
                    {
                        _lblVisioState.Text = "安装完成，重启 Microsoft Visio 后生效。";
                        _lblVisioState.ForeColor = SuccessGreen;
                    }
                    MessageBox.Show(this, result.Message, _uninstallMode ? "卸载完成" : "安装完成",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    _lblStatus.Text = result.Message;
                    _lblStatus.ForeColor = ErrorRed;
                    if (result.ExitCode == 2) UpdateVisioState();
                    SetBusy(false);
                    MessageBox.Show(this, result.Message, "操作未完成",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                _lblStatus.Text = "操作失败：" + ex.Message;
                _lblStatus.ForeColor = ErrorRed;
                SetBusy(false);
                MessageBox.Show(this, "操作失败：" + ex.Message, "操作未完成",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private Panel CreateCardPanel(int width, int bottomMargin)
        {
            Panel card = new Panel();
            card.BackColor = BgCard;
            card.Dock = DockStyle.Fill;
            card.AutoSize = true;
            card.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            card.MinimumSize = new Size(width, 0);
            card.Padding = new Padding(S(16), S(12), S(16), S(14));
            card.Margin = new Padding(0, 0, 0, bottomMargin);
            card.Paint += OnCardBorderPaint;
            return card;
        }

        private static TableLayoutPanel CreateInnerTable(int columns)
        {
            TableLayoutPanel tbl = new TableLayoutPanel();
            tbl.ColumnCount = columns;
            tbl.RowCount = 0;
            tbl.Dock = DockStyle.Top;
            tbl.AutoSize = true;
            tbl.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            tbl.BackColor = Color.Transparent;
            tbl.Margin = new Padding(0);
            return tbl;
        }

        private static void AddFullRow(TableLayoutPanel tbl, Control ctrl, Padding margin)
        {
            int rowIndex = tbl.RowCount;
            tbl.RowCount = rowIndex + 1;
            tbl.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            ctrl.Margin = margin;
            tbl.Controls.Add(ctrl, 0, rowIndex);
        }

        private Button CreateButton(string text, Font font, int width, int height, bool primary)
        {
            Button btn = new Button();
            btn.Text = text;
            btn.Font = font;
            btn.FlatStyle = FlatStyle.Flat;
            btn.BackColor = primary ? AccentBlue : Color.White;
            btn.ForeColor = primary ? Color.White : TextPrimary;
            btn.FlatAppearance.BorderSize = primary ? 0 : 1;
            btn.FlatAppearance.BorderColor = BorderInput;
            btn.FlatAppearance.MouseOverBackColor = primary ? AccentHover : BtnSecHover;
            btn.FlatAppearance.MouseDownBackColor = primary ? AccentPressed : BtnSecDown;
            btn.Cursor = Cursors.Hand;
            btn.Size = new Size(width, height);
            return btn;
        }

        private void OnCardBorderPaint(object sender, PaintEventArgs e)
        {
            Panel p = sender as Panel;
            if (p == null) return;
            using (Pen pen = new Pen(BorderCard, 1))
            {
                e.Graphics.DrawRectangle(pen, 0, 0, p.Width - 1, p.Height - 1);
            }
        }
    }
}
