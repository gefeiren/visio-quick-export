using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace VisioQuickExport
{
    public class SettingsForm : Form
    {
        private readonly ExportSettings _working;
        private float _scale = 1.0f;

        private RadioButton _rbFixed;
        private RadioButton _rbDocFolder;
        private RadioButton _rbPrompt;
        private TextBox _txtFolder;
        private Panel _folderBoxWrap;
        private Button _btnBrowse;
        private Button _btnDesktop;
        private CheckBox _chkPromptFileName;

        private ComboBox _cboDpi;
        private ComboBox _cboTiffComp;
        private NumericUpDown _numJpgQuality;
        private CheckBox _chkPngTransparent;

        private CheckBox _chkShowSuccess;
        private CheckBox _chkRevealExplorer;

        private Button _btnReset;
        private Button _btnOk;
        private Button _btnCancel;

        // Fluent-inspired palette
        private static readonly Color BgWindow      = Color.FromArgb(244, 246, 249);
        private static readonly Color BgCard        = Color.White;
        private static readonly Color BorderCard    = Color.FromArgb(224, 229, 236);
        private static readonly Color BorderInput   = Color.FromArgb(198, 206, 217);
        private static readonly Color AccentBlue    = Color.FromArgb(0, 114, 198);
        private static readonly Color AccentHover   = Color.FromArgb(16, 98, 174);
        private static readonly Color AccentPressed = Color.FromArgb(0, 82, 148);
        private static readonly Color TextPrimary   = Color.FromArgb(31, 35, 40);
        private static readonly Color TextSecondary = Color.FromArgb(99, 108, 118);
        private static readonly Color BtnSecHover   = Color.FromArgb(242, 245, 248);
        private static readonly Color BtnSecDown    = Color.FromArgb(230, 235, 241);

        public ExportSettings ResultSettings
        {
            get { return _working; }
        }

        public SettingsForm(ExportSettings current)
        {
            _working = (current != null) ? current.Clone() : new ExportSettings();
            DetectDpiScale();
            InitializeUi();
            BindFromSettings(_working);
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
            catch
            {
                _scale = 1.0f;
            }
            if (_scale < 1.0f) _scale = 1.0f;
        }

        private int S(int px)
        {
            return (int)Math.Round(px * _scale);
        }

        private void InitializeUi()
        {
            this.SuspendLayout();

            this.Text = "Visio 一键导出设置";
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.ShowInTaskbar = false;
            this.StartPosition = FormStartPosition.CenterParent;
            this.AutoScaleMode = AutoScaleMode.None;
            this.BackColor = BgWindow;
            this.ForeColor = TextPrimary;

            Font bodyFont    = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Regular);
            Font sectionFont = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Bold);
            Font hintFont    = new Font("Microsoft YaHei UI", 8.5f, FontStyle.Regular);
            this.Font = bodyFont;

            int formWidth = S(580);
            int outerPad = S(16);
            int cardWidth = formWidth - outerPad * 2;

            // 外层垂直容器：自动根据内容计算精确高度，彻底杜绝高 DPI 重叠与截断
            TableLayoutPanel root = new TableLayoutPanel();
            root.ColumnCount = 1;
            root.RowCount = 4;
            root.Dock = DockStyle.Top;
            root.AutoSize = true;
            root.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            root.Padding = new Padding(outerPad, S(14), outerPad, S(12));
            root.BackColor = BgWindow;
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, cardWidth));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            // ==================== 卡片 1：导出路径 ====================
            Panel cardPath = CreateCardPanel(cardWidth, S(10));
            TableLayoutPanel pathGrid = CreateInnerTable(1);
            pathGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            AddSectionHeader(pathGrid, "导出路径策略", sectionFont);

            _rbFixed = CreateRadio("固定导出目录（推荐，统一导出到下方设定目录）", bodyFont);
            _rbDocFolder = CreateRadio("文档同目录优先（未保存或云文档回退到下方目录）", bodyFont);
            _rbPrompt = CreateRadio("每次导出时弹窗选择保存位置与文件名", bodyFont);

            _rbFixed.CheckedChanged += OnPathModeChanged;
            _rbDocFolder.CheckedChanged += OnPathModeChanged;
            _rbPrompt.CheckedChanged += OnPathModeChanged;

            AddFullRow(pathGrid, _rbFixed, new Padding(0, S(6), 0, S(2)));
            AddFullRow(pathGrid, _rbDocFolder, new Padding(0, S(2), 0, S(2)));
            AddFullRow(pathGrid, _rbPrompt, new Padding(0, S(2), 0, S(8)));

            Label lblFolder = new Label();
            lblFolder.Text = "目标 / 回退目录";
            lblFolder.Font = hintFont;
            lblFolder.ForeColor = TextSecondary;
            lblFolder.AutoSize = true;
            AddFullRow(pathGrid, lblFolder, new Padding(0, S(2), 0, S(4)));

            // 目录输入行：[ 文本框 100% ] [ 浏览... ] [ 设为桌面 ]
            TableLayoutPanel folderRow = new TableLayoutPanel();
            folderRow.ColumnCount = 3;
            folderRow.RowCount = 1;
            folderRow.Dock = DockStyle.Fill;
            folderRow.AutoSize = true;
            folderRow.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            folderRow.Margin = new Padding(0);
            folderRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            folderRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            folderRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            folderRow.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            _txtFolder = new TextBox();
            _txtFolder.BorderStyle = BorderStyle.None;
            _txtFolder.Font = bodyFont;
            _txtFolder.ForeColor = TextPrimary;
            _txtFolder.BackColor = Color.White;
            _txtFolder.Dock = DockStyle.Fill;

            _folderBoxWrap = new Panel();
            _folderBoxWrap.BackColor = Color.White;
            _folderBoxWrap.Padding = new Padding(S(8), S(6), S(8), S(5));
            _folderBoxWrap.Dock = DockStyle.Fill;
            _folderBoxWrap.Margin = new Padding(0, 0, S(8), 0);
            _folderBoxWrap.Paint += OnInputBorderPaint;
            _folderBoxWrap.Controls.Add(_txtFolder);
            _txtFolder.Enter += delegate { _folderBoxWrap.Invalidate(); };
            _txtFolder.Leave += delegate { _folderBoxWrap.Invalidate(); };
            // 计算输入框包装高度以匹配按钮高度
            int inputHeight = Math.Max(S(32), _txtFolder.PreferredHeight + S(12));
            _folderBoxWrap.Height = inputHeight;
            _folderBoxWrap.MinimumSize = new Size(S(160), inputHeight);

            _btnBrowse = CreateSecondaryButton("浏览...", bodyFont, S(78), inputHeight);
            _btnBrowse.Margin = new Padding(0, 0, S(6), 0);
            _btnBrowse.Click += OnBrowseClick;

            _btnDesktop = CreateSecondaryButton("设为桌面", bodyFont, S(88), inputHeight);
            _btnDesktop.Margin = new Padding(0);
            _btnDesktop.Click += OnDesktopClick;

            folderRow.Controls.Add(_folderBoxWrap, 0, 0);
            folderRow.Controls.Add(_btnBrowse, 1, 0);
            folderRow.Controls.Add(_btnDesktop, 2, 0);
            AddFullRow(pathGrid, folderRow, new Padding(0));

            _chkPromptFileName = CreateCheckBox("导出前弹窗输入文件名（默认开启，直接键入新名称回车即可）", bodyFont);
            AddFullRow(pathGrid, _chkPromptFileName, new Padding(0, S(8), 0, 0));

            cardPath.Controls.Add(pathGrid);

            // ==================== 卡片 2：画质与格式 ====================
            Panel cardQuality = CreateCardPanel(cardWidth, S(10));
            TableLayoutPanel qualGrid = CreateInnerTable(1);
            qualGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            AddSectionHeader(qualGrid, "画质与格式（24 位真彩色）", sectionFont);

            // 参数表单两行对齐网格：Col0=标签1, Col1=控件1, Col2=标签2/提示, Col3=控件2
            TableLayoutPanel paramGrid = new TableLayoutPanel();
            paramGrid.ColumnCount = 4;
            paramGrid.RowCount = 2;
            paramGrid.Dock = DockStyle.Fill;
            paramGrid.AutoSize = true;
            paramGrid.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            paramGrid.Margin = new Padding(0, S(6), 0, S(4));
            paramGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            paramGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            paramGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            paramGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            paramGrid.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            paramGrid.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            Label lblDpi = CreateFieldLabel("导出分辨率 (DPI)", bodyFont);
            _cboDpi = new ComboBox();
            _cboDpi.DropDownStyle = ComboBoxStyle.DropDown;
            _cboDpi.Font = bodyFont;
            _cboDpi.Items.AddRange(new object[] { "300", "600", "1200" });
            _cboDpi.Width = S(110);
            _cboDpi.Anchor = AnchorStyles.Left;
            _cboDpi.Margin = new Padding(0, S(4), S(14), S(6));

            Label lblDpiHint = new Label();
            lblDpiHint.Text = "推荐 600 DPI（可输入 72–2400）";
            lblDpiHint.Font = hintFont;
            lblDpiHint.ForeColor = TextSecondary;
            lblDpiHint.AutoSize = true;
            lblDpiHint.Anchor = AnchorStyles.Left;
            lblDpiHint.Margin = new Padding(0, S(4), 0, S(6));

            Label lblTiff = CreateFieldLabel("TIFF 压缩方式", bodyFont);
            _cboTiffComp = new ComboBox();
            _cboTiffComp.DropDownStyle = ComboBoxStyle.DropDownList;
            _cboTiffComp.Font = bodyFont;
            _cboTiffComp.Items.AddRange(new object[] { "LZW 无损压缩（推荐）", "无压缩" });
            _cboTiffComp.Width = S(190);
            _cboTiffComp.Anchor = AnchorStyles.Left;
            _cboTiffComp.Margin = new Padding(0, S(4), S(18), S(4));

            Label lblJpg = CreateFieldLabel("JPG 质量 (%)", bodyFont);
            _numJpgQuality = new NumericUpDown();
            _numJpgQuality.Font = bodyFont;
            _numJpgQuality.Minimum = 1;
            _numJpgQuality.Maximum = 100;
            _numJpgQuality.Width = S(82);
            _numJpgQuality.Anchor = AnchorStyles.Left;
            _numJpgQuality.Margin = new Padding(0, S(4), 0, S(4));

            paramGrid.Controls.Add(lblDpi, 0, 0);
            paramGrid.Controls.Add(_cboDpi, 1, 0);
            paramGrid.Controls.Add(lblDpiHint, 2, 0);
            paramGrid.SetColumnSpan(lblDpiHint, 2);

            paramGrid.Controls.Add(lblTiff, 0, 1);
            paramGrid.Controls.Add(_cboTiffComp, 1, 1);
            paramGrid.Controls.Add(lblJpg, 2, 1);
            paramGrid.Controls.Add(_numJpgQuality, 3, 1);

            AddFullRow(qualGrid, paramGrid, new Padding(0));

            _chkPngTransparent = CreateCheckBox("PNG 导出使用透明背景（默认白底，论文与 Word 兼容性更佳）", bodyFont);
            AddFullRow(qualGrid, _chkPngTransparent, new Padding(0, S(8), 0, 0));

            cardQuality.Controls.Add(qualGrid);

            // ==================== 卡片 3：导出后行为 ====================
            Panel cardFeedback = CreateCardPanel(cardWidth, S(12));
            TableLayoutPanel fbGrid = CreateInnerTable(1);
            fbGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            AddSectionHeader(fbGrid, "导出后反馈", sectionFont);

            _chkShowSuccess = CreateCheckBox("导出成功后弹出提示框（显示输出路径与分辨率）", bodyFont);
            _chkRevealExplorer = CreateCheckBox("导出成功后在资源管理器中自动定位文件", bodyFont);

            AddFullRow(fbGrid, _chkShowSuccess, new Padding(0, S(6), 0, S(2)));
            AddFullRow(fbGrid, _chkRevealExplorer, new Padding(0, S(2), 0, 0));

            cardFeedback.Controls.Add(fbGrid);

            // ==================== 底部按钮栏 ====================
            TableLayoutPanel footer = new TableLayoutPanel();
            footer.ColumnCount = 4;
            footer.RowCount = 1;
            footer.Dock = DockStyle.Fill;
            footer.AutoSize = true;
            footer.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            footer.Margin = new Padding(0, S(4), 0, 0);
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            footer.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            int btnH = S(34);
            _btnReset = CreateSecondaryButton("恢复推荐配置", bodyFont, S(116), btnH);
            _btnReset.Margin = new Padding(0);
            _btnReset.Click += OnResetClick;

            _btnOk = CreatePrimaryButton("保存设置", bodyFont, S(96), btnH);
            _btnOk.Margin = new Padding(0, 0, S(8), 0);
            _btnOk.Click += OnOkClick;

            _btnCancel = CreateSecondaryButton("取消", bodyFont, S(82), btnH);
            _btnCancel.DialogResult = DialogResult.Cancel;
            _btnCancel.Margin = new Padding(0);

            footer.Controls.Add(_btnReset, 0, 0);
            footer.Controls.Add(_btnOk, 2, 0);
            footer.Controls.Add(_btnCancel, 3, 0);

            root.Controls.Add(cardPath, 0, 0);
            root.Controls.Add(cardQuality, 0, 1);
            root.Controls.Add(cardFeedback, 0, 2);
            root.Controls.Add(footer, 0, 3);

            this.Controls.Add(root);
            this.AcceptButton = _btnOk;
            this.CancelButton = _btnCancel;

            this.ResumeLayout(true);
            root.PerformLayout();

            // 依据实际布局完成后的高度精确设定窗体尺寸，避免多余空白或裁切
            int finalHeight = root.PreferredSize.Height + S(4);
            this.ClientSize = new Size(formWidth, finalHeight);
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

        private void AddSectionHeader(TableLayoutPanel tbl, string title, Font font)
        {
            Label lbl = new Label();
            lbl.Text = title;
            lbl.Font = font;
            lbl.ForeColor = TextPrimary;
            lbl.AutoSize = true;
            AddFullRow(tbl, lbl, new Padding(0, 0, 0, S(2)));
        }

        private static void AddFullRow(TableLayoutPanel tbl, Control ctrl, Padding margin)
        {
            int rowIndex = tbl.RowCount;
            tbl.RowCount = rowIndex + 1;
            tbl.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            ctrl.Margin = margin;
            tbl.Controls.Add(ctrl, 0, rowIndex);
        }

        private Label CreateFieldLabel(string text, Font font)
        {
            Label lbl = new Label();
            lbl.Text = text;
            lbl.Font = font;
            lbl.ForeColor = TextPrimary;
            lbl.AutoSize = true;
            lbl.Anchor = AnchorStyles.Left;
            lbl.Margin = new Padding(0, S(4), S(10), S(4));
            return lbl;
        }

        private RadioButton CreateRadio(string text, Font font)
        {
            RadioButton rb = new RadioButton();
            rb.Text = text;
            rb.Font = font;
            rb.ForeColor = TextPrimary;
            rb.AutoSize = true;
            rb.UseVisualStyleBackColor = true;
            return rb;
        }

        private CheckBox CreateCheckBox(string text, Font font)
        {
            CheckBox chk = new CheckBox();
            chk.Text = text;
            chk.Font = font;
            chk.ForeColor = TextPrimary;
            chk.AutoSize = true;
            chk.UseVisualStyleBackColor = true;
            return chk;
        }

        private Button CreatePrimaryButton(string text, Font font, int width, int height)
        {
            Button btn = new Button();
            btn.Text = text;
            btn.Font = font;
            btn.FlatStyle = FlatStyle.Flat;
            btn.BackColor = AccentBlue;
            btn.ForeColor = Color.White;
            btn.FlatAppearance.BorderSize = 0;
            btn.FlatAppearance.MouseOverBackColor = AccentHover;
            btn.FlatAppearance.MouseDownBackColor = AccentPressed;
            btn.Cursor = Cursors.Hand;
            btn.Size = new Size(width, height);
            return btn;
        }

        private Button CreateSecondaryButton(string text, Font font, int width, int height)
        {
            Button btn = new Button();
            btn.Text = text;
            btn.Font = font;
            btn.FlatStyle = FlatStyle.Flat;
            btn.BackColor = Color.White;
            btn.ForeColor = TextPrimary;
            btn.FlatAppearance.BorderSize = 1;
            btn.FlatAppearance.BorderColor = BorderInput;
            btn.FlatAppearance.MouseOverBackColor = BtnSecHover;
            btn.FlatAppearance.MouseDownBackColor = BtnSecDown;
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

        private void OnInputBorderPaint(object sender, PaintEventArgs e)
        {
            Panel p = sender as Panel;
            if (p == null) return;
            Color c = (_txtFolder != null && _txtFolder.Focused) ? AccentBlue : BorderInput;
            using (Pen pen = new Pen(c, 1))
            {
                e.Graphics.DrawRectangle(pen, 0, 0, p.Width - 1, p.Height - 1);
            }
        }

        private void BindFromSettings(ExportSettings s)
        {
            _rbFixed.Checked = (s.PathMode == ExportPathMode.FixedFolder);
            _rbDocFolder.Checked = (s.PathMode == ExportPathMode.DocumentFolder);
            _rbPrompt.Checked = (s.PathMode == ExportPathMode.PromptEachTime);
            _txtFolder.Text = s.GetEffectiveFixedFolder();
            _chkPromptFileName.Checked = s.PromptFileName;

            _cboDpi.Text = s.Dpi.ToString();
            _cboTiffComp.SelectedIndex = (s.TiffCompression == TiffCompressionMode.None) ? 1 : 0;
            _numJpgQuality.Value = Math.Max(1, Math.Min(100, s.JpgQuality));
            _chkPngTransparent.Checked = s.PngTransparentBackground;

            _chkShowSuccess.Checked = s.ShowSuccessMessage;
            _chkRevealExplorer.Checked = s.RevealInExplorer;

            UpdateFolderControlsEnabled();
        }

        private void OnPathModeChanged(object sender, EventArgs e)
        {
            UpdateFolderControlsEnabled();
        }

        private void UpdateFolderControlsEnabled()
        {
            _txtFolder.Enabled = true;
            _btnBrowse.Enabled = true;
            _btnDesktop.Enabled = true;
            if (_chkPromptFileName != null)
            {
                _chkPromptFileName.Enabled = !_rbPrompt.Checked;
            }
        }

        private void OnBrowseClick(object sender, EventArgs e)
        {
            using (FolderBrowserDialog dlg = new FolderBrowserDialog())
            {
                dlg.Description = "选择 Visio 一键导出的目标文件夹";
                dlg.ShowNewFolderButton = true;
                string cur = (_txtFolder.Text ?? "").Trim();
                if (!string.IsNullOrEmpty(cur) && Directory.Exists(cur))
                {
                    dlg.SelectedPath = cur;
                }

                if (dlg.ShowDialog(this) == DialogResult.OK && !string.IsNullOrEmpty(dlg.SelectedPath))
                {
                    _txtFolder.Text = dlg.SelectedPath;
                }
            }
        }

        private void OnDesktopClick(object sender, EventArgs e)
        {
            _txtFolder.Text = ExportSettings.GetDefaultDesktopFolder();
        }

        private void OnResetClick(object sender, EventArgs e)
        {
            ExportSettings recommended = new ExportSettings();
            BindFromSettings(recommended);
        }

        private void OnOkClick(object sender, EventArgs e)
        {
            int dpi;
            if (!int.TryParse((_cboDpi.Text ?? "").Trim(), out dpi) ||
                dpi < ExportSettings.MinDpi || dpi > ExportSettings.MaxDpi)
            {
                MessageBox.Show(this,
                    string.Format("请输入有效的分辨率整数（范围 {0}–{1} DPI）。", ExportSettings.MinDpi, ExportSettings.MaxDpi),
                    "参数无效", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _cboDpi.Focus();
                return;
            }

            string folder = (_txtFolder.Text ?? "").Trim();
            if (string.IsNullOrEmpty(folder))
            {
                folder = ExportSettings.GetDefaultDesktopFolder();
            }
            else if (folder.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                     folder.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
            {
                MessageBox.Show(this, "导出目录必须是本地或局域网文件夹路径，不能是网页链接。",
                    "路径无效", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                _txtFolder.Focus();
                return;
            }

            if (_rbDocFolder.Checked) _working.PathMode = ExportPathMode.DocumentFolder;
            else if (_rbPrompt.Checked) _working.PathMode = ExportPathMode.PromptEachTime;
            else _working.PathMode = ExportPathMode.FixedFolder;

            _working.OutputFolder = folder;
            _working.PromptFileName = _chkPromptFileName.Checked;
            _working.Dpi = dpi;
            _working.TiffCompression = (_cboTiffComp.SelectedIndex == 1)
                ? TiffCompressionMode.None
                : TiffCompressionMode.LZW;
            _working.JpgQuality = (int)_numJpgQuality.Value;
            _working.PngTransparentBackground = _chkPngTransparent.Checked;
            _working.ShowSuccessMessage = _chkShowSuccess.Checked;
            _working.RevealInExplorer = _chkRevealExplorer.Checked;

            this.DialogResult = DialogResult.OK;
            this.Close();
        }
    }
}
