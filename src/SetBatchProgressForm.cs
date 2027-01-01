namespace DocxPrint;

/// <summary>
/// 成套打印进度看板：显示每组等待/正在打印/完成/失败/未开始。
/// 只负责展示与发出按钮事件，不自己打印；实际串行、停止与组切换由 MainForm 驱动。
/// </summary>
public sealed class SetBatchProgressForm : Form
{
    private enum RowState
    {
        Waiting,
        Running,
        Succeeded,
        Failed,
        NotStarted,
    }

    private sealed class BoardRow
    {
        public BoardRow(SetBatchGroup group)
        {
            Name = group.Name;
            Copies = group.Plan.Copies;
            ItemCount = group.Plan.Items.Count;
            Detail = "等待";
        }

        public string Name { get; }
        public int Copies { get; }
        public int ItemCount { get; }
        public RowState State { get; set; }
        public string Detail { get; set; }
        public override string ToString() => $"{Name} · {Detail}";
    }

    private readonly List<BoardRow> _rows;
    private readonly Label _lblHeading;
    private readonly ProgressBar _bar;
    private readonly Label _lblCurrent;
    private readonly ListBox _list;
    private readonly Button _btnStop;
    private readonly Button _btnContinue;
    private readonly Button _btnFinish;
    private readonly ToolTip _tip = new();
    private bool _running;
    private bool _awaitingDecision;
    private int _pending;

    public event EventHandler? StopRequested;
    public event EventHandler? ContinueRequested;
    public event EventHandler? FinishRequested;

    public bool IsRunning => _running;
    public bool IsAwaitingDecision => _awaitingDecision;
    public int PendingCount => _pending;
    public int OriginalGroupCount => _rows.Count;

    public SetBatchProgressForm(SetBatchPlan plan)
    {
        _rows = plan.Groups.Select(group => new BoardRow(group)).ToList();

        Text = "成套打印 · 进度";
        StartPosition = FormStartPosition.CenterParent;
        FormBorderStyle = FormBorderStyle.Sizable;
        MinimizeBox = false;
        MaximizeBox = false;
        ShowInTaskbar = false;
        UiFormFit.Configure(this, new Size(820, 560), new Size(720, 480));
        try { Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }

        _lblHeading = new Label
        {
            Dock = DockStyle.Fill,
            AutoSize = false,
            Height = 32,
            TextAlign = ContentAlignment.MiddleLeft,
            Font = new Font(Font.FontFamily, Font.Size + 1.5f, FontStyle.Bold),
            ForeColor = Color.FromArgb(0x2B, 0x36, 0x44),
            Text = $"共 {_rows.Count} 组 · 准备开始…",
            Margin = new Padding(0, 0, 0, 4),
        };
        _bar = new ProgressBar
        {
            Dock = DockStyle.Fill,
            Height = 12,
            Maximum = Math.Max(1, _rows.Count),
            Value = 0,
            Margin = new Padding(0, 0, 0, 10),
        };
        _lblCurrent = new Label
        {
            Dock = DockStyle.Fill,
            AutoSize = false,
            AutoEllipsis = true,
            TextAlign = ContentAlignment.MiddleLeft,
            ForeColor = Color.FromArgb(0x2B, 0x36, 0x44),
            Text = "准备开始…",
            Margin = new Padding(0),
        };
        var currentBox = new Panel
        {
            Dock = DockStyle.Fill,
            Height = 56,
            BackColor = Color.White,
            BorderStyle = BorderStyle.FixedSingle,
            Padding = new Padding(12, 6, 12, 6),
            Margin = new Padding(0, 0, 0, 10),
        };
        currentBox.Controls.Add(_lblCurrent);
        _list = new ListBox
        {
            Dock = DockStyle.Fill,
            DrawMode = DrawMode.OwnerDrawFixed,
            ItemHeight = 52,
            IntegralHeight = false,
            SelectionMode = SelectionMode.None,
            TabStop = false,
            BorderStyle = BorderStyle.FixedSingle,
            BackColor = Color.White,
            Margin = new Padding(0),
            AccessibleName = "各组打印进度",
        };
        _list.DrawItem += DrawRow;
        foreach (var row in _rows) _list.Items.Add(row);

        Button MakeButton(string text, int minWidth = 84)
        {
            var width = Math.Max(minWidth, TextRenderer.MeasureText(text, Font).Width + 24);
            return new Button
            {
                Text = text,
                AutoSize = false,
                Size = new Size(width, 32),
                Margin = new Padding(0, 0, 8, 0),
                TextAlign = ContentAlignment.MiddleCenter,
            };
        }
        _btnStop = MakeButton("停止", 96);
        _btnStop.Margin = new Padding(0);
        _btnStop.AccessibleName = "停止成套打印";
        _btnStop.Click += (_, _) =>
        {
            if (!_running) return;
            _btnStop.Enabled = false;
            StopRequested?.Invoke(this, EventArgs.Empty);
        };
        _tip.SetToolTip(_btnStop, "当前这份送完后不再送新的后续项/套/组；已送出的作业仍会打印。");
        _btnContinue = MakeButton("只继续未开始的组", 150);
        _btnContinue.Visible = false;
        _btnContinue.Click += (_, _) =>
        {
            if (_running || _pending <= 0) return;
            _btnContinue.Enabled = false;
            ContinueRequested?.Invoke(this, EventArgs.Empty);
        };
        _tip.SetToolTip(_btnContinue, "只打印后面尚未开始的组；已成功和已失败的组都不会重打。");
        _btnFinish = MakeButton("关闭", 150);
        _btnFinish.Margin = new Padding(0);
        _btnFinish.Visible = false;
        _btnFinish.Click += (_, _) =>
        {
            if (_running) return;
            if (_awaitingDecision && _pending > 0)
            {
                _awaitingDecision = false;
                _pending = 0;
                FinishRequested?.Invoke(this, EventArgs.Empty);
            }
            Close();
        };

        var leftButtons = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Dock = DockStyle.Fill,
            Margin = new Padding(0),
        };
        leftButtons.Controls.Add(_btnStop);
        var rightButtons = new FlowLayoutPanel
        {
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            WrapContents = false,
            Anchor = AnchorStyles.Right,
            Margin = new Padding(0),
        };
        rightButtons.Controls.Add(_btnContinue);
        rightButtons.Controls.Add(_btnFinish);
        _btnFinish.Margin = new Padding(0);
        var footer = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            AutoSize = true,
            AutoSizeMode = AutoSizeMode.GrowAndShrink,
            ColumnCount = 2,
            RowCount = 1,
            Margin = new Padding(0, 10, 0, 0),
        };
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        footer.Controls.Add(leftButtons, 0, 0);
        footer.Controls.Add(rightButtons, 1, 0);
        var footerSep = new Panel
        {
            Dock = DockStyle.Fill,
            Height = 1,
            BackColor = Color.FromArgb(0xDD, 0xE2, 0xE8),
            Margin = new Padding(0, 0, 0, 0),
        };

        var root = new TableLayoutPanel
        {
            Dock = DockStyle.Fill,
            ColumnCount = 1,
            RowCount = 6,
            Padding = new Padding(16, 14, 16, 14),
        };
        root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.Percent, 100f));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        root.Controls.Add(_lblHeading, 0, 0);
        root.Controls.Add(_bar, 0, 1);
        root.Controls.Add(currentBox, 0, 2);
        root.Controls.Add(_list, 0, 3);
        root.Controls.Add(footerSep, 0, 4);
        root.Controls.Add(footer, 0, 5);
        Controls.Add(root);
        FormClosing += OnBoardClosing;
    }

    protected override void OnHandleCreated(EventArgs e)
    {
        base.OnHandleCreated(e);
        UpdateRowHeight();
    }

    protected override void OnDpiChanged(DpiChangedEventArgs e)
    {
        base.OnDpiChanged(e);
        UpdateRowHeight();
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing) _tip.Dispose();
        base.Dispose(disposing);
    }

    private void UpdateRowHeight()
    {
        var h = Math.Max(52, (int)Math.Ceiling(Font.GetHeight() * 2.6));
        if (_list.ItemHeight != h) _list.ItemHeight = h;
    }

    private static Color StateColor(RowState state) => state switch
    {
        RowState.Running => Color.FromArgb(0, 84, 166),
        RowState.Succeeded => Color.FromArgb(0, 110, 60),
        RowState.Failed => Color.Firebrick,
        RowState.NotStarted => Color.FromArgb(146, 64, 14),
        _ => SystemColors.GrayText,
    };

    private void DrawRow(object? sender, DrawItemEventArgs e)
    {
        if (e.Index < 0 || e.Index >= _list.Items.Count) return;
        if (_list.Items[e.Index] is not BoardRow row) return;
        var bounds = e.Bounds;
        using (var back = new SolidBrush(Color.White)) e.Graphics.FillRectangle(back, bounds);
        using (var sep = new Pen(Color.FromArgb(0xEE, 0xF1, 0xF4)))
            e.Graphics.DrawLine(sep, bounds.Left + 10, bounds.Bottom - 1, bounds.Right - 10, bounds.Bottom - 1);
        using (var bar = new SolidBrush(StateColor(row.State)))
            e.Graphics.FillRectangle(bar, bounds.X + 6, bounds.Y + 9, 3, Math.Max(1, bounds.Height - 18));
        var x = bounds.X + 18;
        var w = Math.Max(10, bounds.Width - 28);
        var lineH = Font.Height + 4;
        var top = bounds.Y + Math.Max(4, (bounds.Height - lineH * 2) / 2);
        var textFlags = TextFormatFlags.NoPrefix | TextFormatFlags.EndEllipsis | TextFormatFlags.VerticalCenter;
        TextRenderer.DrawText(e.Graphics, row.Name, Font, new Rectangle(x, top, w, lineH),
            Color.FromArgb(0x2B, 0x36, 0x44), textFlags);
        TextRenderer.DrawText(e.Graphics, row.Detail, Font, new Rectangle(x, top + lineH, w, lineH),
            StateColor(row.State), textFlags);
    }

    private void RefreshRows()
    {
        if (_list.IsHandleCreated) _list.Invalidate();
        else _list.Refresh();
    }

    private void UpdateRunningHeading()
    {
        var succeeded = _rows.Count(r => r.State == RowState.Succeeded);
        var failed = _rows.Count(r => r.State == RowState.Failed);
        var total = _rows.Count;
        _lblHeading.Text = failed > 0
            ? $"共 {total} 组 · 已完成 {succeeded + failed} 组（成功 {succeeded}，失败/停止 {failed}）"
            : $"共 {total} 组 · 已完成 {succeeded} 组";
        _bar.Maximum = Math.Max(1, total);
        _bar.Value = Math.Clamp(succeeded + failed, 0, _bar.Maximum);
    }

    public void PrepareRun()
    {
        _running = true;
        _awaitingDecision = false;
        _pending = 0;
        _btnStop.Visible = true;
        _btnStop.Enabled = true;
        _btnContinue.Visible = false;
        _btnContinue.Enabled = false;
        _btnFinish.Visible = false;
        _lblCurrent.Text = "准备开始…";
        _tip.SetToolTip(_lblCurrent, null);
        UpdateRunningHeading();
        RefreshRows();
    }

    /// <summary>为兼容/测试用：允许外部把停止按钮置灰（当前 MainForm 不使用）。</summary>
    public void SetStopEnabled(bool enabled)
    {
        _btnStop.Enabled = enabled && _running;
    }

    public void BeginGroup(int originalIndex)
    {
        if (originalIndex < 0 || originalIndex >= _rows.Count) return;
        var row = _rows[originalIndex];
        row.State = RowState.Running;
        row.Detail = $"{row.Copies} 套 × {row.ItemCount} 项 · 正在打印";
        RefreshRows();
        UpdateRunningHeading();
    }

    public void UpdateItem(int originalIndex, int groupNumber, int groupCount,
        int set, int setCount, int item, int itemCount, string fileName, string scope, string fullPath)
    {
        if (originalIndex < 0 || originalIndex >= _rows.Count) return;
        var row = _rows[originalIndex];
        row.State = RowState.Running;
        row.Detail = $"{row.Copies} 套 × {row.ItemCount} 项 · 第 {set}/{setCount} 套 · 第 {item}/{itemCount} 项";
        var heading = $"第 {groupNumber}/{groupCount} 组「{row.Name}」 · 第 {set}/{setCount} 套 · 第 {item}/{itemCount} 项";
        _lblCurrent.Text = heading + $"\r\n{fileName}（{scope}）";
        _tip.SetToolTip(_lblCurrent, heading + $"\r\n{scope}\r\n{fullPath}");
        RefreshRows();
        UpdateRunningHeading();
    }

    public void CompleteGroup(int originalIndex, bool success)
    {
        if (originalIndex < 0 || originalIndex >= _rows.Count) return;
        var row = _rows[originalIndex];
        row.State = success ? RowState.Succeeded : RowState.Failed;
        row.Detail = $"{row.Copies} 套 × {row.ItemCount} 项 · " + (success ? "完成" : "失败或已停止");
        RefreshRows();
        UpdateRunningHeading();
    }

    public void MarkRemainingNotStarted()
    {
        foreach (var row in _rows)
        {
            if (row.State != RowState.Waiting) continue;
            row.State = RowState.NotStarted;
            row.Detail = $"{row.Copies} 套 × {row.ItemCount} 项 · 未开始";
        }
        RefreshRows();
    }

    public void ShowAllSucceeded(int total)
    {
        _running = false;
        _awaitingDecision = false;
        _pending = 0;
        _lblHeading.Text = $"全部完成：{total}/{total} 组";
        _bar.Maximum = Math.Max(1, total);
        _bar.Value = _bar.Maximum;
        _lblCurrent.Text = "所有组的全部套、全部项均已送出，并确认本机队列清空。";
        _tip.SetToolTip(_lblCurrent, null);
        _btnStop.Visible = false;
        _btnContinue.Visible = false;
        _btnFinish.Visible = true;
        _btnFinish.Text = "关闭";
        _btnFinish.Enabled = true;
        ActiveControl = _btnFinish;
        RefreshRows();
    }

    public void ShowDecision(int succeeded, int failed, int pending)
    {
        _running = false;
        _pending = Math.Max(0, pending);
        _awaitingDecision = _pending > 0;
        _lblHeading.Text = _pending > 0
            ? $"本轮成功 {succeeded} 组、失败/停止 {failed} 组 · 还有 {_pending} 组未开始"
            : $"已结束：成功 {succeeded} 组、失败/停止 {failed} 组";
        _btnStop.Visible = false;
        _btnStop.Enabled = false;
        _btnContinue.Visible = _pending > 0;
        _btnContinue.Enabled = _pending > 0;
        _btnFinish.Visible = true;
        _btnFinish.Enabled = true;
        _btnFinish.Text = _pending > 0 ? "结束并保留当前组" : "关闭";
        ActiveControl = _pending > 0 ? _btnContinue : _btnFinish;
        _lblCurrent.Text = _pending > 0
            ? "未开始的组在你确认前不会送出；已成功/已失败的组不会重打。\r\n已送出的作业仍会打印。"
            : "失败或停止时的当前组列表保留在主窗口；详细记录见主窗口日志。";
        _tip.SetToolTip(_lblCurrent, null);
        RefreshRows();
    }

    public void BeginContinuation(int pending)
    {
        _running = true;
        _awaitingDecision = false;
        _pending = 0;
        foreach (var row in _rows)
        {
            if (row.State != RowState.NotStarted) continue;
            row.State = RowState.Waiting;
            row.Detail = "等待";
        }
        _btnContinue.Visible = false;
        _btnContinue.Enabled = false;
        _btnFinish.Visible = false;
        _btnStop.Visible = true;
        _btnStop.Enabled = true;
        _lblCurrent.Text = $"继续尚未开始的 {pending} 组…";
        _tip.SetToolTip(_lblCurrent, null);
        UpdateRunningHeading();
        RefreshRows();
    }

    private void OnBoardClosing(object? sender, FormClosingEventArgs e)
    {
        if (_running)
        {
            e.Cancel = true;
            MessageBox.Show(this, "正在打印，请先点「停止」或等待当前组结束后再关闭。", "成套打印进度",
                MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }
        if (_awaitingDecision && _pending > 0)
        {
            var answer = MessageBox.Show(this,
                $"还有 {_pending} 组尚未开始；关闭后不会再打印它们。\r\n\r\n结束本次成套打印并保留当前组的结果？",
                "成套打印进度", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2);
            if (answer != DialogResult.Yes)
            {
                e.Cancel = true;
                return;
            }
            _awaitingDecision = false;
            _pending = 0;
            FinishRequested?.Invoke(this, EventArgs.Empty);
        }
    }
}
