using System.Diagnostics;
using ExcelSqlSync.Core;
using ExcelSqlSync.Core.Excel;
using ExcelSqlSync.Core.Logging;
using ExcelSqlSync.Core.Settings;
using ExcelSqlSync.Core.Sql;
using ExcelSqlSync.Core.Sync;
using Serilog;
using Serilog.Events;

namespace ExcelSqlSync.App;

/// <summary>Главное окно: настройки синхронизации, сопоставление колонок, запуск и журнал.</summary>
public sealed class MainForm : Form
{
    private const int MaxLogLength = 200_000;

    private string _settingsPath;
    private readonly UiLogSink _uiSink = new();
    private readonly System.Windows.Forms.Timer _scheduleTimer = new();
    private DateTime? _nextRun;
    private bool _running;

    // --- Excel ---
    private readonly TextBox _txtExcel = new() { Dock = DockStyle.Fill };
    private readonly Button _btnBrowse = new() { Text = "Обзор…", AutoSize = true };
    private readonly ComboBox _cmbSheet = new() { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDown };
    private readonly NumericUpDown _numHeaderRow = new() { Minimum = 1, Maximum = 1000, Value = 1, Width = 60 };
    private readonly Button _btnReadHeaders = new() { Text = "Прочитать заголовки", AutoSize = true };

    // --- SQL ---
    private readonly TextBox _txtConnection = new() { Dock = DockStyle.Fill };
    private readonly Button _btnTestConnection = new() { Text = "Проверить", AutoSize = true };
    private readonly ComboBox _cmbTable = new() { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDown };
    private readonly Button _btnLoadTables = new() { Text = "Список таблиц", AutoSize = true };
    private readonly Button _btnLoadColumns = new() { Text = "Прочитать колонки", AutoSize = true };

    // --- Сопоставление ---
    private readonly DataGridView _grid = new();
    private readonly DataGridViewComboBoxColumn _colExcel = new() { HeaderText = "Колонка Excel", FillWeight = 45 };
    private readonly DataGridViewComboBoxColumn _colSql = new() { HeaderText = "Колонка SQL", FillWeight = 45 };
    private readonly DataGridViewCheckBoxColumn _colKey = new() { HeaderText = "Ключ", FillWeight = 10 };
    private readonly Button _btnAutoMap = new() { Text = "Автосопоставление", Width = 150 };
    private readonly Button _btnAddRow = new() { Text = "Добавить", Width = 150 };
    private readonly Button _btnRemoveRow = new() { Text = "Удалить", Width = 150 };

    // --- Режим и параметры ---
    private readonly RadioButton _rbExcelToSql = new() { Text = "Excel → SQL", AutoSize = true, Checked = true };
    private readonly RadioButton _rbSqlToExcel = new() { Text = "SQL → Excel", AutoSize = true };
    private readonly RadioButton _rbTwoWay = new() { Text = "Двусторонний по ключу", AutoSize = true };
    private readonly ComboBox _cmbWinner = new() { DropDownStyle = ComboBoxStyle.DropDownList, Width = 90 };
    private readonly CheckBox _chkDryRun = new() { Text = "Пробный запуск (ничего не сохранять)", AutoSize = true };
    private readonly CheckBox _chkAbortOnError = new() { Text = "Отменять всё при ошибке в данных", AutoSize = true };
    private readonly CheckBox _chkSchedule = new() { Text = "По расписанию каждые", AutoSize = true };
    private readonly NumericUpDown _numInterval = new() { Minimum = 1, Maximum = 10080, Value = 60, Width = 70 };
    private readonly Button _btnSchedulerCommand = new() { Text = "Команда для Планировщика Windows…", AutoSize = true };

    // --- Запуск и журнал ---
    private readonly Button _btnSync = new() { Text = "Синхронизировать", AutoSize = true, Font = new Font(SystemFonts.MessageBoxFont!.FontFamily, 10f, FontStyle.Bold), Padding = new Padding(12, 4, 12, 4) };
    private readonly Button _btnSave = new() { Text = "Сохранить настройки", AutoSize = true, Padding = new Padding(8, 4, 8, 4) };
    private readonly Button _btnOpenLogs = new() { Text = "Папка журналов", AutoSize = true, Padding = new Padding(8, 4, 8, 4) };
    private readonly TextBox _txtLog = new()
    {
        Dock = DockStyle.Fill, Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Both, WordWrap = false,
        Font = new Font(FontFamily.GenericMonospace, 9f), BackColor = SystemColors.Window
    };
    private readonly ToolStripStatusLabel _lblStatus = new() { Spring = true, TextAlign = ContentAlignment.MiddleLeft, Text = "Готово" };
    private readonly ToolStripStatusLabel _lblNextRun = new();

    public MainForm(string settingsPath)
    {
        _settingsPath = settingsPath;
        Text = "Excel SQL Sync";
        StartPosition = FormStartPosition.CenterScreen;
        Size = new Size(1000, 900);
        MinimumSize = new Size(820, 680);
        Font = SystemFonts.MessageBoxFont ?? Font;

        BuildLayout();
        WireEvents();

        _uiSink.Message += OnLogMessage;
        LoadSettingsFromFile(settingsPath, showErrors: false);
        Shown += (_, _) => ActiveControl = _btnSync;
    }

    // ===================== Разметка =====================

    private void BuildLayout()
    {
        var main = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, Padding = new Padding(8) };
        main.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        main.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        main.RowStyles.Add(new RowStyle(SizeType.Percent, 58));
        main.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        main.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        main.RowStyles.Add(new RowStyle(SizeType.Percent, 42));

        // Excel
        var excel = FieldTable();
        AddRow(excel, "Файл Excel:", _txtExcel, _btnBrowse);
        var headerRow = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = Padding.Empty };
        headerRow.Controls.Add(new Label { Text = "Строка заголовков:", AutoSize = true, Anchor = AnchorStyles.Left, Padding = new Padding(8, 6, 0, 0) });
        headerRow.Controls.Add(_numHeaderRow);
        headerRow.Controls.Add(_btnReadHeaders);
        AddRow(excel, "Лист:", _cmbSheet, headerRow);
        main.Controls.Add(Group("1. Файл Excel", excel));

        // SQL
        var sql = FieldTable();
        AddRow(sql, "Строка подключения:", _txtConnection, _btnTestConnection);
        var tableButtons = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = Padding.Empty };
        tableButtons.Controls.Add(_btnLoadTables);
        tableButtons.Controls.Add(_btnLoadColumns);
        AddRow(sql, "Таблица:", _cmbTable, tableButtons);
        main.Controls.Add(Group("2. База данных MS SQL Server", sql));

        // Сопоставление колонок
        _grid.Dock = DockStyle.Fill;
        _grid.AllowUserToAddRows = false;
        _grid.AllowUserToResizeRows = false;
        _grid.RowHeadersVisible = false;
        _grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
        _grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
        _grid.EditMode = DataGridViewEditMode.EditOnEnter;
        _grid.BackgroundColor = SystemColors.Window;
        _colExcel.DisplayStyle = DataGridViewComboBoxDisplayStyle.DropDownButton;
        _colSql.DisplayStyle = DataGridViewComboBoxDisplayStyle.DropDownButton;
        _grid.Columns.AddRange(_colExcel, _colSql, _colKey);

        var mapButtons = new FlowLayoutPanel { Dock = DockStyle.Right, FlowDirection = FlowDirection.TopDown, AutoSize = true, WrapContents = false };
        mapButtons.Controls.AddRange(new Control[] { _btnAutoMap, _btnAddRow, _btnRemoveRow });
        var mapPanel = new Panel { Dock = DockStyle.Fill };
        mapPanel.Controls.Add(_grid);
        mapPanel.Controls.Add(mapButtons);
        main.Controls.Add(Group("3. Сопоставление колонок (отметьте одну ключевую колонку)", mapPanel, fill: true));

        // Режим + параметры
        var bottom = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, AutoSize = true, Margin = Padding.Empty };
        bottom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 45));
        bottom.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 55));

        _cmbWinner.Items.AddRange(new object[] { "Excel", "SQL" });
        _cmbWinner.SelectedIndex = 0;
        var winner = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = new Padding(20, 0, 0, 0) };
        winner.Controls.Add(new Label { Text = "При конфликте побеждает:", AutoSize = true, Padding = new Padding(0, 6, 0, 0) });
        winner.Controls.Add(_cmbWinner);
        var modes = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, AutoSize = true, WrapContents = false };
        modes.Controls.AddRange(new Control[] { _rbExcelToSql, _rbSqlToExcel, _rbTwoWay, winner });
        bottom.Controls.Add(Group("4. Режим", modes), 0, 0);

        var schedule = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = Padding.Empty };
        schedule.Controls.Add(_chkSchedule);
        schedule.Controls.Add(_numInterval);
        schedule.Controls.Add(new Label { Text = "мин", AutoSize = true, Padding = new Padding(0, 6, 0, 0) });
        var options = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.TopDown, AutoSize = true, WrapContents = false };
        options.Controls.AddRange(new Control[] { _chkDryRun, _chkAbortOnError, schedule, _btnSchedulerCommand });
        bottom.Controls.Add(Group("5. Параметры", options), 1, 0);
        main.Controls.Add(bottom);

        // Кнопки
        var buttons = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, WrapContents = false, Padding = new Padding(0, 4, 0, 4) };
        buttons.Controls.AddRange(new Control[] { _btnSync, _btnSave, _btnOpenLogs });
        main.Controls.Add(buttons);

        // Журнал
        main.Controls.Add(Group("Журнал", _txtLog, fill: true));

        // Меню и строка состояния
        var menu = new MenuStrip();
        var file = new ToolStripMenuItem("Файл");
        file.DropDownItems.Add("Открыть настройки…", null, (_, _) => OpenSettings());
        file.DropDownItems.Add("Сохранить", null, (_, _) => SaveSettings(_settingsPath));
        file.DropDownItems.Add("Сохранить как…", null, (_, _) => SaveSettingsAs());
        file.DropDownItems.Add(new ToolStripSeparator());
        file.DropDownItems.Add("Выход", null, (_, _) => Close());
        var help = new ToolStripMenuItem("Справка");
        help.DropDownItems.Add("Параметры консольного режима", null, (_, _) => ShowCliHelp());
        menu.Items.AddRange(new ToolStripItem[] { file, help });

        var status = new StatusStrip();
        status.Items.AddRange(new ToolStripItem[] { _lblStatus, _lblNextRun });

        Controls.Add(main);
        Controls.Add(status);
        Controls.Add(menu);
        MainMenuStrip = menu;
        AcceptButton = null;
    }

    private static TableLayoutPanel FieldTable()
    {
        var t = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, AutoSize = true, Margin = Padding.Empty };
        t.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 150));
        t.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        t.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        return t;
    }

    private static void AddRow(TableLayoutPanel t, string label, Control main, Control extra)
    {
        var row = t.RowCount++;
        t.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        t.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left }, 0, row);
        main.Anchor = AnchorStyles.Left | AnchorStyles.Right;
        t.Controls.Add(main, 1, row);
        t.Controls.Add(extra, 2, row);
    }

    private static GroupBox Group(string title, Control content, bool fill = false)
    {
        var g = new GroupBox { Text = title, Dock = DockStyle.Fill, Padding = new Padding(8, 4, 8, 8) };
        if (!fill)
        {
            g.AutoSize = true;
            g.AutoSizeMode = AutoSizeMode.GrowAndShrink;
        }
        content.Dock = DockStyle.Fill;
        g.Controls.Add(content);
        return g;
    }

    // ===================== События =====================

    private void WireEvents()
    {
        _btnBrowse.Click += (_, _) => BrowseExcel();
        _btnReadHeaders.Click += async (_, _) => await ReadExcelHeadersAsync(showErrors: true);
        _btnTestConnection.Click += async (_, _) => await TestConnectionAsync();
        _btnLoadTables.Click += async (_, _) => await LoadTablesAsync();
        _btnLoadColumns.Click += async (_, _) => await LoadSqlColumnsAsync(showErrors: true);
        _btnAutoMap.Click += (_, _) => AutoMap();
        _btnAddRow.Click += (_, _) => _grid.Rows.Add(null, null, _grid.Rows.Count == 0);
        _btnRemoveRow.Click += (_, _) =>
        {
            foreach (DataGridViewRow r in _grid.SelectedRows) _grid.Rows.Remove(r);
        };
        _btnSync.Click += async (_, _) => await RunSyncAsync(scheduled: false);
        _btnSave.Click += (_, _) => SaveSettings(_settingsPath);
        _btnOpenLogs.Click += (_, _) => OpenLogFolder();
        _btnSchedulerCommand.Click += (_, _) => ShowSchedulerCommand();

        _rbExcelToSql.CheckedChanged += (_, _) => UpdateModeControls();
        _rbSqlToExcel.CheckedChanged += (_, _) => UpdateModeControls();
        _rbTwoWay.CheckedChanged += (_, _) => UpdateModeControls();

        _chkSchedule.CheckedChanged += (_, _) => UpdateSchedule();
        _numInterval.ValueChanged += (_, _) => UpdateSchedule();
        _scheduleTimer.Tick += async (_, _) => await OnScheduleTickAsync();

        // Ключ может быть только один: отмечаем новый — снимаем остальные.
        _grid.CurrentCellDirtyStateChanged += (_, _) =>
        {
            if (_grid.IsCurrentCellDirty && _grid.CurrentCell is DataGridViewCheckBoxCell)
                _grid.CommitEdit(DataGridViewDataErrorContexts.Commit);
        };
        _grid.CellValueChanged += (_, e) =>
        {
            if (e.RowIndex < 0 || e.ColumnIndex != _colKey.Index) return;
            if (_grid.Rows[e.RowIndex].Cells[_colKey.Index].Value is true)
                foreach (DataGridViewRow r in _grid.Rows)
                    if (r.Index != e.RowIndex) r.Cells[_colKey.Index].Value = false;
        };
        _grid.DataError += (_, e) => e.ThrowException = false;

        FormClosing += (_, _) =>
        {
            _scheduleTimer.Stop();
            Log.CloseAndFlush();
        };
    }

    private void UpdateModeControls() => _cmbWinner.Enabled = _rbTwoWay.Checked;

    // ===================== Настройки =====================

    private void LoadSettingsFromFile(string path, bool showErrors)
    {
        SyncSettings settings;
        try
        {
            settings = SettingsStore.LoadOrDefault(path);
        }
        catch (SyncException ex)
        {
            if (showErrors) Error(ex.Message);
            settings = new SyncSettings();
        }

        _settingsPath = path;
        ConfigureLogger(settings.LogDirectory);
        ApplyToUi(settings);
        Text = $"Excel SQL Sync — {Path.GetFileName(path)}";
        Log.Information(File.Exists(path) ? "Загружены настройки {Path:l}" : "Файл настроек {Path:l} не найден, используются значения по умолчанию", path);
    }

    private void ConfigureLogger(string logDirectory)
    {
        var old = Log.Logger;
        Log.Logger = LogSetup.CreateConfiguration(logDirectory)
            .WriteTo.Sink(_uiSink)
            .CreateLogger();
        (old as IDisposable)?.Dispose();
    }

    private void ApplyToUi(SyncSettings s)
    {
        _txtExcel.Text = s.ExcelFilePath;
        _cmbSheet.Text = s.WorksheetName;
        _numHeaderRow.Value = Math.Clamp(s.HeaderRow, 1, 1000);
        _txtConnection.Text = s.ConnectionString;
        _cmbTable.Text = s.TableName;

        _grid.Rows.Clear();
        foreach (var m in s.Mappings)
        {
            EnsureItem(_colExcel, m.ExcelColumn);
            EnsureItem(_colSql, m.SqlColumn);
            _grid.Rows.Add(m.ExcelColumn, m.SqlColumn, m.IsKey);
        }

        _rbExcelToSql.Checked = s.Mode == SyncMode.ExcelToSql;
        _rbSqlToExcel.Checked = s.Mode == SyncMode.SqlToExcel;
        _rbTwoWay.Checked = s.Mode == SyncMode.TwoWay;
        _cmbWinner.SelectedIndex = s.ConflictWinner == ConflictWinner.Sql ? 1 : 0;
        _chkAbortOnError.Checked = s.AbortOnDataError;
        _numInterval.Value = Math.Clamp(s.Schedule.IntervalMinutes, 1, 10080);
        _chkSchedule.Checked = s.Schedule.Enabled;
        _logDirectory = s.LogDirectory;
        _commandTimeout = s.CommandTimeoutSeconds;
        UpdateModeControls();
        UpdateSchedule();
    }

    // Параметры без отдельных полей на форме сохраняются как были в файле.
    private string _logDirectory = "logs";
    private int _commandTimeout = 60;

    private SyncSettings ReadFromUi()
    {
        _grid.EndEdit();
        var s = new SyncSettings
        {
            ExcelFilePath = _txtExcel.Text.Trim(),
            WorksheetName = _cmbSheet.Text.Trim(),
            HeaderRow = (int)_numHeaderRow.Value,
            ConnectionString = _txtConnection.Text.Trim(),
            TableName = _cmbTable.Text.Trim(),
            Mode = _rbTwoWay.Checked ? SyncMode.TwoWay : _rbSqlToExcel.Checked ? SyncMode.SqlToExcel : SyncMode.ExcelToSql,
            ConflictWinner = _cmbWinner.SelectedIndex == 1 ? ConflictWinner.Sql : ConflictWinner.Excel,
            AbortOnDataError = _chkAbortOnError.Checked,
            LogDirectory = _logDirectory,
            CommandTimeoutSeconds = _commandTimeout,
            Schedule = new ScheduleSettings { Enabled = _chkSchedule.Checked, IntervalMinutes = (int)_numInterval.Value }
        };
        foreach (DataGridViewRow r in _grid.Rows)
        {
            var excel = r.Cells[_colExcel.Index].Value as string;
            var sql = r.Cells[_colSql.Index].Value as string;
            if (string.IsNullOrWhiteSpace(excel) && string.IsNullOrWhiteSpace(sql)) continue;
            s.Mappings.Add(new ColumnMapping
            {
                ExcelColumn = excel?.Trim() ?? "",
                SqlColumn = sql?.Trim() ?? "",
                IsKey = r.Cells[_colKey.Index].Value is true
            });
        }
        return s;
    }

    private bool SaveSettings(string path)
    {
        try
        {
            SettingsStore.Save(ReadFromUi(), path);
            _settingsPath = path;
            Text = $"Excel SQL Sync — {Path.GetFileName(path)}";
            SetStatus($"Настройки сохранены: {path}");
            Log.Information("Настройки сохранены в {Path:l}", path);
            return true;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            Error($"Не удалось сохранить настройки: {ex.Message}");
            return false;
        }
    }

    private void SaveSettingsAs()
    {
        using var dlg = new SaveFileDialog { Filter = "Настройки (*.json)|*.json", FileName = Path.GetFileName(_settingsPath) };
        if (dlg.ShowDialog(this) == DialogResult.OK) SaveSettings(dlg.FileName);
    }

    private void OpenSettings()
    {
        using var dlg = new OpenFileDialog { Filter = "Настройки (*.json)|*.json|Все файлы (*.*)|*.*" };
        if (dlg.ShowDialog(this) == DialogResult.OK) LoadSettingsFromFile(dlg.FileName, showErrors: true);
    }

    // ===================== Excel и SQL =====================

    private string ResolvedExcelPath => SettingsStore.ResolvePath(_txtExcel.Text.Trim(), _settingsPath);

    private async void BrowseExcel()
    {
        using var dlg = new OpenFileDialog
        {
            Filter = "Книги Excel (*.xlsx;*.xlsm)|*.xlsx;*.xlsm",
            CheckFileExists = false,
            Title = "Выберите файл Excel (для режима SQL → Excel можно указать новый файл)"
        };
        if (File.Exists(ResolvedExcelPath)) dlg.InitialDirectory = Path.GetDirectoryName(ResolvedExcelPath);
        if (dlg.ShowDialog(this) != DialogResult.OK) return;

        _txtExcel.Text = dlg.FileName;
        if (File.Exists(dlg.FileName)) await ReadExcelHeadersAsync(showErrors: true);
    }

    private async Task ReadExcelHeadersAsync(bool showErrors)
    {
        var path = ResolvedExcelPath;
        var sheet = _cmbSheet.Text.Trim();
        var headerRow = (int)_numHeaderRow.Value;
        await RunUiTaskAsync("Чтение файла Excel…", async () =>
        {
            var (sheets, headers) = await Task.Run(() =>
                (ExcelSheet.ListWorksheets(path), ExcelSheet.ListHeaders(path, sheet, headerRow)));
            _cmbSheet.Items.Clear();
            _cmbSheet.Items.AddRange(sheets.Cast<object>().ToArray());
            if (string.IsNullOrEmpty(sheet) && sheets.Count > 0) _cmbSheet.Text = sheets[0];
            SetItems(_colExcel, headers);
            SetStatus($"Заголовков в Excel: {headers.Count}");
        }, showErrors);
    }

    private async Task TestConnectionAsync()
    {
        var cs = _txtConnection.Text.Trim();
        await RunUiTaskAsync("Проверка подключения…", async () =>
        {
            var info = await SqlTableGateway.TestConnectionAsync(cs);
            SetStatus("Подключение успешно");
            Log.Information("Подключение успешно: {Info:l}", info);
            MessageBox.Show(this, $"Подключение успешно.\n{info}", "Проверка подключения", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }, showErrors: true);
    }

    private async Task LoadTablesAsync()
    {
        var cs = _txtConnection.Text.Trim();
        await RunUiTaskAsync("Загрузка списка таблиц…", async () =>
        {
            var tables = await SqlTableGateway.ListTablesAsync(cs);
            var current = _cmbTable.Text;
            _cmbTable.Items.Clear();
            _cmbTable.Items.AddRange(tables.Cast<object>().ToArray());
            _cmbTable.Text = current;
            if (string.IsNullOrWhiteSpace(current)) _cmbTable.DroppedDown = true;
            SetStatus($"Таблиц: {tables.Count}");
        }, showErrors: true);
    }

    private async Task LoadSqlColumnsAsync(bool showErrors)
    {
        var cs = _txtConnection.Text.Trim();
        var table = _cmbTable.Text.Trim();
        await RunUiTaskAsync("Чтение колонок таблицы…", async () =>
        {
            var columns = await SqlTableGateway.ListColumnsAsync(cs, table);
            SetItems(_colSql, columns.Select(c => c.Name).ToList());
            SetStatus($"Колонок в таблице: {columns.Count} ({string.Join(", ", columns.Select(c => c.ToString()))})");
        }, showErrors);
    }

    private void AutoMap()
    {
        var excel = _colExcel.Items.Cast<string>().ToList();
        var sql = _colSql.Items.Cast<string>().ToList();
        if (excel.Count == 0 || sql.Count == 0)
        {
            Info("Сначала нажмите «Прочитать заголовки» и «Прочитать колонки».");
            return;
        }

        static string Norm(string s) => new string(s.Where(char.IsLetterOrDigit).ToArray()).ToLowerInvariant();
        var existing = ReadFromUi().Mappings.Select(m => m.ExcelColumn).ToHashSet(StringComparer.OrdinalIgnoreCase);
        var added = 0;
        foreach (var header in excel.Where(h => !existing.Contains(h)))
        {
            var match = sql.FirstOrDefault(c => Norm(c) == Norm(header));
            if (match is null) continue;
            _grid.Rows.Add(header, match, _grid.Rows.Count == 0);
            added++;
        }
        SetStatus(added > 0 ? $"Добавлено сопоставлений: {added}" : "Совпадающих по имени колонок не найдено — сопоставьте вручную");
    }

    private static void SetItems(DataGridViewComboBoxColumn column, IReadOnlyList<string> values)
    {
        foreach (var v in values) EnsureItem(column, v);
    }

    private static void EnsureItem(DataGridViewComboBoxColumn column, string value)
    {
        if (!string.IsNullOrWhiteSpace(value) && !column.Items.Contains(value)) column.Items.Add(value);
    }

    // ===================== Синхронизация =====================

    private async Task RunSyncAsync(bool scheduled)
    {
        if (_running) return;
        var settings = ReadFromUi();
        var problems = settings.Validate();
        if (problems.Count > 0)
        {
            if (scheduled) Log.Error("Запуск по расписанию пропущен: {Problems:l}", string.Join(" ", problems));
            else Error(string.Join(Environment.NewLine, problems));
            return;
        }

        _running = true;
        SetBusy(true, scheduled ? "Синхронизация по расписанию…" : "Синхронизация…");
        try
        {
            var options = new SyncOptions { DryRun = _chkDryRun.Checked, SettingsFilePath = _settingsPath };
            var result = await Task.Run(() => new SyncEngine(Log.Logger).RunAsync(settings, options));
            SetStatus($"{DateTime.Now:HH:mm} {result.Summary}");

            if (!scheduled && !result.Success)
                Error(result.FatalError ?? "Синхронизация не выполнена.");
            else if (!scheduled && result.Errors.Count > 0)
                MessageBox.Show(this, $"{result.Summary}\n\nСтроки с ошибками пропущены, подробности — в журнале.",
                    "Синхронизация завершена с ошибками", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }
        finally
        {
            _running = false;
            SetBusy(false, null);
            if (_chkSchedule.Checked) ScheduleNext();
        }
    }

    private void UpdateSchedule()
    {
        _scheduleTimer.Stop();
        if (_chkSchedule.Checked) ScheduleNext();
        else
        {
            _nextRun = null;
            _lblNextRun.Text = "";
        }
    }

    private void ScheduleNext()
    {
        _scheduleTimer.Stop();
        var interval = TimeSpan.FromMinutes((double)_numInterval.Value);
        _nextRun = DateTime.Now + interval;
        _scheduleTimer.Interval = (int)Math.Min(interval.TotalMilliseconds, int.MaxValue);
        _scheduleTimer.Start();
        _lblNextRun.Text = $"Следующий запуск: {_nextRun:dd.MM HH:mm}";
    }

    private async Task OnScheduleTickAsync()
    {
        _scheduleTimer.Stop();
        await RunSyncAsync(scheduled: true);
    }

    private void ShowSchedulerCommand()
    {
        if (MessageBox.Show(this, "Команда будет использовать текущий файл настроек. Сохранить настройки сейчас?",
                "Планировщик заданий", MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes)
        {
            if (!SaveSettings(_settingsPath)) return;
        }

        var cli = Path.Combine(AppContext.BaseDirectory, "ExcelSqlSync.Cli.exe");
        var minutes = (int)_numInterval.Value;
        var schedule = minutes % 1440 == 0 ? $"/SC DAILY /MO {minutes / 1440}"
            : minutes % 60 == 0 ? $"/SC HOURLY /MO {minutes / 60}"
            : $"/SC MINUTE /MO {minutes}";
        var command = $"schtasks /Create /F /TN \"ExcelSqlSync\" {schedule} /TR \"\\\"{cli}\\\" --settings \\\"{_settingsPath}\\\"\"";

        Clipboard.SetText(command);
        MessageBox.Show(this,
            "Команда скопирована в буфер обмена. Выполните её в командной строке, чтобы синхронизация " +
            "запускалась без открытого окна:\n\n" + command,
            "Планировщик заданий Windows", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    private void ShowCliHelp()
    {
        MessageBox.Show(this, ExcelSqlSyncCliHelp.Text, "Консольный режим", MessageBoxButtons.OK, MessageBoxIcon.Information);
    }

    private void OpenLogFolder()
    {
        var dir = Path.IsPathRooted(_logDirectory) ? _logDirectory : Path.Combine(AppContext.BaseDirectory, _logDirectory);
        Directory.CreateDirectory(dir);
        Process.Start(new ProcessStartInfo { FileName = dir, UseShellExecute = true });
    }

    // ===================== Вспомогательное =====================

    private async Task RunUiTaskAsync(string status, Func<Task> action, bool showErrors)
    {
        SetBusy(true, status);
        try
        {
            await action();
        }
        catch (SyncException ex)
        {
            SetStatus(ex.Message);
            Log.Warning("{Message:l}", ex.Message);
            if (showErrors) Error(ex.Message);
        }
        catch (Exception ex) when (ex is IOException or InvalidOperationException or Microsoft.Data.SqlClient.SqlException)
        {
            SetStatus(ex.Message);
            Log.Warning("{Message:l}", ex.Message);
            if (showErrors) Error(ex.Message);
        }
        finally
        {
            SetBusy(false, null);
        }
    }

    private void SetBusy(bool busy, string? status)
    {
        UseWaitCursor = busy;
        foreach (var b in new[] { _btnSync, _btnTestConnection, _btnLoadTables, _btnLoadColumns, _btnReadHeaders, _btnBrowse })
            b.Enabled = !busy;
        if (status is not null) SetStatus(status);
    }

    private void SetStatus(string text) => _lblStatus.Text = text.Length > 300 ? text[..300] + "…" : text;

    private void OnLogMessage(string text, LogEventLevel level)
    {
        if (IsDisposed) return;
        if (InvokeRequired)
        {
            BeginInvoke(() => OnLogMessage(text, level));
            return;
        }

        if (_txtLog.TextLength > MaxLogLength) _txtLog.Text = _txtLog.Text[^(MaxLogLength / 2)..];
        _txtLog.AppendText(text + Environment.NewLine);
    }

    private void Error(string message) =>
        MessageBox.Show(this, message, "Excel SQL Sync", MessageBoxButtons.OK, MessageBoxIcon.Error);

    private void Info(string message) =>
        MessageBox.Show(this, message, "Excel SQL Sync", MessageBoxButtons.OK, MessageBoxIcon.Information);
}
