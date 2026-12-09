using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using SolidWorks.Interop.sldworks;

namespace SwGvlSheetSync
{
    /// <summary>
    /// Painel lateral WinForms hospedado no Task Pane do SOLIDWORKS 2025.
    /// Focado exclusivamente em configuracao e previa:
    /// - As acoes principais (Atualizar GVL, Configurar GVL, Abrir Planilha) ficam na barra do CommandManager.
    /// - O carregamento de abas ocorre automaticamente ao selecionar, criar ou editar o caminho da planilha
    ///   (selecionando a primeira aba por padrao).
    /// - A selecao do arquivo GVL (.txt) usa o SaveFileDialog padrao moderno do Windows.
    /// </summary>
    public class GvlTaskPaneControl : UserControl
    {
        private ISldWorks _swApp;
        private bool _isLoadingUi;
        private string _lastLoadedSource;

        // Card de contexto do documento ativo
        private Label _lblDocBadge;
        private Label _lblDocName;
        private Label _lblCurrentTxt;
        private Label _lblCurrentLinkStatus;
        private Label _lblStatusLine;

        // Opcoes exclusivas de Montagem
        private Panel _pnlAssemblyOptions;
        private CheckBox _chkResolveLightweight;
        private Button _btnScanAssembly;

        // Configuracao de vinculo (Planilha -> Aba -> Colunas -> Arquivo .txt)
        private TextBox _txtSourcePath;
        private Button _btnBrowseSource;
        private Button _btnCreateXlsx;
        private ComboBox _cmbSheets;

        private Label _lblHeaderAlert;
        private ComboBox _cmbColName;
        private ComboBox _cmbColValue;
        private ComboBox _cmbColComment;

        private TextBox _txtOutputTxtPath;
        private Button _btnBrowseTxtSave;
        private Button _btnSaveAndLink;

        // Previa somente leitura (Evaluates to calculado na unidade do documento)
        private DataGridView _gridEval;

        public GvlTaskPaneControl()
        {
            _lastLoadedSource = "";
            InitializeLayout();
        }

        public void AttachSolidWorks(ISldWorks swApp)
        {
            _swApp = swApp;
            RefreshFromActiveDocument();
        }

        public bool ResolveLightweightEnabled
        {
            get { return _chkResolveLightweight != null && _chkResolveLightweight.Checked; }
        }

        private void InitializeLayout()
        {
            this.Dock = DockStyle.Fill;
            this.BackColor = Color.FromArgb(245, 247, 250);
            this.Font = new Font("Segoe UI", 8.75f, FontStyle.Regular);
            this.AutoScroll = true;

            var mainLayout = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                Padding = new Padding(8)
            };
            mainLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            // --- 1. Card compacto do Documento Ativo ---
            var pnlDoc = new Panel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                BackColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                Padding = new Padding(8),
                Margin = new Padding(0, 0, 0, 8)
            };

            var docTable = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 1
            };
            docTable.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            var topRow = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                WrapContents = true,
                Margin = new Padding(0)
            };

            _lblDocBadge = new Label
            {
                Text = "SEM DOCUMENTO",
                AutoSize = true,
                BackColor = Color.FromArgb(100, 116, 139),
                ForeColor = Color.White,
                Font = new Font("Segoe UI", 7.5f, FontStyle.Bold),
                Padding = new Padding(5, 2, 5, 2),
                Margin = new Padding(0, 0, 6, 2)
            };

            _lblDocName = new Label
            {
                Text = "Abra uma Peca ou Montagem",
                AutoSize = true,
                Font = new Font("Segoe UI", 9.25f, FontStyle.Bold),
                ForeColor = Color.FromArgb(15, 23, 42),
                Margin = new Padding(0, 1, 0, 2)
            };

            topRow.Controls.Add(_lblDocBadge);
            topRow.Controls.Add(_lblDocName);

            _lblCurrentTxt = new Label
            {
                Text = "GVL (.txt): (nenhum vinculado)",
                AutoSize = true,
                MaximumSize = new Size(280, 0),
                ForeColor = Color.FromArgb(71, 85, 105),
                Margin = new Padding(0, 4, 0, 2)
            };

            _lblCurrentLinkStatus = new Label
            {
                Text = "Planilha: nao configurada",
                AutoSize = true,
                MaximumSize = new Size(280, 0),
                ForeColor = Color.FromArgb(148, 163, 184),
                Font = new Font("Segoe UI", 8.25f, FontStyle.Italic),
                Margin = new Padding(0, 0, 0, 2)
            };

            _lblStatusLine = new Label
            {
                Text = "",
                AutoSize = true,
                MaximumSize = new Size(280, 0),
                ForeColor = Color.FromArgb(15, 118, 110),
                Font = new Font("Segoe UI", 8.0f),
                Margin = new Padding(0, 3, 0, 0),
                Visible = false
            };

            docTable.Controls.Add(topRow);
            docTable.Controls.Add(_lblCurrentTxt);
            docTable.Controls.Add(_lblCurrentLinkStatus);
            docTable.Controls.Add(_lblStatusLine);
            pnlDoc.Controls.Add(docTable);
            mainLayout.Controls.Add(pnlDoc);

            // --- 2. Opcoes de Montagem (visivel apenas quando uma Montagem esta aberta) ---
            _pnlAssemblyOptions = new Panel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                Visible = false,
                Margin = new Padding(0, 0, 0, 8)
            };
            var assyTable = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 1
            };
            assyTable.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            _chkResolveLightweight = new CheckBox
            {
                Text = "Resolver pecas leves (Lightweight) ao atualizar",
                Checked = true,
                AutoSize = true,
                ForeColor = Color.FromArgb(51, 65, 85),
                Margin = new Padding(2, 0, 0, 4)
            };

            _btnScanAssembly = new Button
            {
                Text = "Ver pecas vinculadas nesta montagem",
                Dock = DockStyle.Top,
                Height = 26,
                BackColor = Color.White,
                ForeColor = Color.FromArgb(30, 41, 59),
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand,
                Margin = new Padding(0)
            };
            _btnScanAssembly.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
            _btnScanAssembly.Click += (s, e) => ShowAssemblyScanDialog();

            assyTable.Controls.Add(_chkResolveLightweight);
            assyTable.Controls.Add(_btnScanAssembly);
            _pnlAssemblyOptions.Controls.Add(assyTable);
            mainLayout.Controls.Add(_pnlAssemblyOptions);

            // --- 3. Configuracao de Planilha e GVL (.txt) ---
            var grpConfig = new GroupBox
            {
                Text = "Configurar Planilha e GVL (.txt)",
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Padding = new Padding(8, 6, 8, 8),
                ForeColor = Color.FromArgb(15, 23, 42),
                Margin = new Padding(0, 0, 0, 8)
            };

            var cfgTable = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 1
            };
            cfgTable.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            cfgTable.Controls.Add(MakeFieldLabel("1. Planilha (.xlsx, .ods, .gsheet ou URL Google Sheets):"));

            var srcRow = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 3,
                Margin = new Padding(0, 0, 0, 6)
            };
            srcRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            srcRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            srcRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            _txtSourcePath = new TextBox { Dock = DockStyle.Fill, Margin = new Padding(0, 1, 4, 0) };
            // Carregamento automatico das abas ao colar/editar caminho e pressionar Enter ou sair do campo
            _txtSourcePath.Leave += (s, e) => AutoLoadSheetsIfSourceChanged();
            _txtSourcePath.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    AutoLoadSheetsIfSourceChanged();
                }
            };

            _btnBrowseSource = new Button
            {
                Text = "...",
                Width = 30,
                Height = 23,
                FlatStyle = FlatStyle.System,
                Margin = new Padding(0, 0, 4, 0)
            };
            _btnBrowseSource.Click += (s, e) => BrowseSpreadsheetFile();

            _btnCreateXlsx = new Button
            {
                Text = "Nova .xlsx",
                Width = 70,
                Height = 23,
                BackColor = Color.FromArgb(239, 246, 255),
                ForeColor = Color.FromArgb(29, 78, 216),
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand,
                Margin = new Padding(0)
            };
            _btnCreateXlsx.FlatAppearance.BorderColor = Color.FromArgb(147, 197, 253);
            _btnCreateXlsx.Click += (s, e) => CreateNewSpreadsheetFile();

            srcRow.Controls.Add(_txtSourcePath, 0, 0);
            srcRow.Controls.Add(_btnBrowseSource, 1, 0);
            srcRow.Controls.Add(_btnCreateXlsx, 2, 0);
            cfgTable.Controls.Add(srcRow);

            cfgTable.Controls.Add(MakeFieldLabel("2. Aba da Planilha (1 aba = 1 arquivo .txt):"));
            _cmbSheets = new ComboBox
            {
                Dock = DockStyle.Top,
                DropDownStyle = ComboBoxStyle.DropDownList,
                Margin = new Padding(0, 0, 0, 6)
            };
            _cmbSheets.DropDown += (s, e) => AutoLoadSheetsIfSourceChanged();
            _cmbSheets.SelectedIndexChanged += (s, e) =>
            {
                if (!_isLoadingUi) OnSelectedSheetChanged(null);
            };
            cfgTable.Controls.Add(_cmbSheets);

            _lblHeaderAlert = new Label
            {
                Text = "Selecione ou crie uma planilha para verificar os cabecalhos.",
                AutoSize = true,
                MaximumSize = new Size(275, 0),
                BackColor = Color.FromArgb(241, 245, 249),
                ForeColor = Color.FromArgb(71, 85, 105),
                Padding = new Padding(6, 4, 6, 4),
                Margin = new Padding(0, 2, 0, 6)
            };
            cfgTable.Controls.Add(_lblHeaderAlert);

            // Mapeamento das 3 colunas principais
            var mapGrid = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 2,
                Margin = new Padding(0, 0, 0, 6)
            };
            mapGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 112f));
            mapGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));

            _cmbColName = MakeEditableHeaderCombo();
            _cmbColValue = MakeEditableHeaderCombo();
            _cmbColComment = MakeEditableHeaderCombo();

            _cmbColName.Leave += (s, e) => RefreshEvaluatesToGrid();
            _cmbColValue.Leave += (s, e) => RefreshEvaluatesToGrid();
            _cmbColName.SelectionChangeCommitted += (s, e) => this.BeginInvoke(new Action(RefreshEvaluatesToGrid));
            _cmbColValue.SelectionChangeCommitted += (s, e) => this.BeginInvoke(new Action(RefreshEvaluatesToGrid));

            AddMappingRow(mapGrid, 0, "Variavel *:", _cmbColName);
            AddMappingRow(mapGrid, 1, "Valor / Equacao *:", _cmbColValue);
            AddMappingRow(mapGrid, 2, "Comentario:", _cmbColComment);
            cfgTable.Controls.Add(mapGrid);

            // Campo unico para o arquivo .txt usando SaveFileDialog moderno do Windows
            cfgTable.Controls.Add(MakeFieldLabel("3. Arquivo GVL de saida (.txt):"));
            var txtRow = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 2,
                Margin = new Padding(0, 0, 0, 8)
            };
            txtRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            txtRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            _txtOutputTxtPath = new TextBox { Dock = DockStyle.Fill, Margin = new Padding(0, 1, 4, 0) };
            _btnBrowseTxtSave = new Button { Text = "...", Width = 32, Height = 23, FlatStyle = FlatStyle.System, Margin = new Padding(0) };
            _btnBrowseTxtSave.Click += (s, e) => BrowseOutputTxtFile();

            txtRow.Controls.Add(_txtOutputTxtPath, 0, 0);
            txtRow.Controls.Add(_btnBrowseTxtSave, 1, 0);
            cfgTable.Controls.Add(txtRow);

            _btnSaveAndLink = new Button
            {
                Text = "Salvar Configuracao e Vincular",
                Dock = DockStyle.Top,
                Height = 32,
                BackColor = Color.FromArgb(16, 137, 62),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 8.75f, FontStyle.Bold),
                Cursor = Cursors.Hand,
                Margin = new Padding(0)
            };
            _btnSaveAndLink.FlatAppearance.BorderSize = 0;
            _btnSaveAndLink.Click += (s, e) => ExecuteSaveAndLink(false);
            cfgTable.Controls.Add(_btnSaveAndLink);

            grpConfig.Controls.Add(cfgTable);
            mainLayout.Controls.Add(grpConfig);

            // --- 4. Previa Evaluates to (somente leitura) ---
            mainLayout.Controls.Add(MakeFieldLabel("Previa (Evaluates to na unidade do documento):"));
            _gridEval = new DataGridView
            {
                Dock = DockStyle.Top,
                Height = 175,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeRows = false,
                RowHeadersVisible = false,
                BackgroundColor = Color.White,
                BorderStyle = BorderStyle.FixedSingle,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                GridColor = Color.FromArgb(226, 232, 240),
                Font = new Font("Segoe UI", 8.0f),
                Margin = new Padding(0)
            };
            _gridEval.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Variavel", FillWeight = 34 });
            _gridEval.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "Valor / Equacao", FillWeight = 38 });
            _gridEval.Columns.Add(new DataGridViewTextBoxColumn
            {
                HeaderText = "Evaluates to",
                FillWeight = 28,
                DefaultCellStyle = new DataGridViewCellStyle
                {
                    BackColor = Color.FromArgb(241, 245, 249),
                    ForeColor = Color.FromArgb(15, 23, 42),
                    Font = new Font("Consolas", 8.25f, FontStyle.Bold)
                }
            });
            mainLayout.Controls.Add(_gridEval);

            this.Controls.Add(mainLayout);
        }

        private static Label MakeFieldLabel(string text)
        {
            return new Label
            {
                Text = text,
                AutoSize = true,
                ForeColor = Color.FromArgb(51, 65, 85),
                Font = new Font("Segoe UI", 8.25f, FontStyle.Bold),
                Margin = new Padding(0, 3, 0, 2)
            };
        }

        private static ComboBox MakeEditableHeaderCombo()
        {
            return new ComboBox
            {
                Dock = DockStyle.Fill,
                DropDownStyle = ComboBoxStyle.DropDown,
                Margin = new Padding(0, 1, 0, 3)
            };
        }

        private static void AddMappingRow(TableLayoutPanel grid, int rowIdx, string labelText, ComboBox combo)
        {
            grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            var lbl = new Label
            {
                Text = labelText,
                AutoSize = true,
                Anchor = AnchorStyles.Left,
                ForeColor = Color.FromArgb(51, 65, 85),
                Margin = new Padding(0, 4, 4, 3)
            };
            grid.Controls.Add(lbl, 0, rowIdx);
            grid.Controls.Add(combo, 1, rowIdx);
        }

        private void SetStatusLine(string text, bool isError)
        {
            if (string.IsNullOrWhiteSpace(text))
            {
                _lblStatusLine.Visible = false;
                _lblStatusLine.Text = "";
                return;
            }
            _lblStatusLine.Text = text;
            _lblStatusLine.ForeColor = isError ? Color.FromArgb(185, 28, 28) : Color.FromArgb(15, 118, 110);
            _lblStatusLine.Visible = true;
        }

        public void RefreshFromActiveDocument()
        {
            if (this.InvokeRequired)
            {
                this.BeginInvoke(new Action(RefreshFromActiveDocument));
                return;
            }

            _isLoadingUi = true;
            try
            {
                ActiveDocInfo info = SolidWorksSyncService.GetActiveDocumentInfo(_swApp);

                if (!info.HasDocument)
                {
                    _lblDocBadge.Text = "SEM DOCUMENTO";
                    _lblDocBadge.BackColor = Color.FromArgb(100, 116, 139);
                    _lblDocName.Text = "Abra uma Peca ou Montagem";
                    _lblCurrentTxt.Text = "GVL (.txt): (nenhum vinculado)";
                    _lblCurrentLinkStatus.Text = "Planilha: nao configurada";
                    _pnlAssemblyOptions.Visible = false;
                    _btnSaveAndLink.Enabled = false;
                    return;
                }

                _lblDocName.Text = info.Title;
                if (info.IsAssembly)
                {
                    _lblDocBadge.Text = "MONTAGEM";
                    _lblDocBadge.BackColor = Color.FromArgb(124, 58, 237);
                    _pnlAssemblyOptions.Visible = true;
                    _btnSaveAndLink.Enabled = true;
                }
                else if (info.IsPart)
                {
                    _lblDocBadge.Text = "PECA";
                    _lblDocBadge.BackColor = Color.FromArgb(2, 132, 199);
                    _pnlAssemblyOptions.Visible = false;
                    _btnSaveAndLink.Enabled = true;
                }
                else
                {
                    _lblDocBadge.Text = "OUTRO";
                    _lblDocBadge.BackColor = Color.FromArgb(100, 116, 139);
                    _pnlAssemblyOptions.Visible = false;
                    _btnSaveAndLink.Enabled = false;
                }

                if (info.IsLinkedToTxt)
                {
                    _lblCurrentTxt.Text = "GVL (.txt): " + Path.GetFileName(info.LinkedTxtPath);
                    _txtOutputTxtPath.Text = info.LinkedTxtPath;
                }
                else
                {
                    _lblCurrentTxt.Text = "GVL (.txt): (nenhum vinculado)";
                    string baseName = !string.IsNullOrEmpty(info.FilePath)
                        ? Path.GetFileNameWithoutExtension(info.FilePath)
                        : Path.GetFileNameWithoutExtension(info.Title);
                    string suggestedFile = (string.IsNullOrWhiteSpace(baseName) ? "Projeto" : baseName) + "_GVL.txt";
                    _txtOutputTxtPath.Text = !string.IsNullOrEmpty(info.DirectoryPath)
                        ? Path.Combine(info.DirectoryPath, suggestedFile)
                        : "";
                }

                if (info.ExistingLinkConfig != null)
                {
                    string resolvedSrc = info.ExistingLinkConfig.ResolveSourcePath(info.ReferencePathForRelative);
                    _lblCurrentLinkStatus.Text = string.Format("Planilha: {0} -> Aba '{1}'",
                        GetShortSourceName(resolvedSrc), info.ExistingLinkConfig.SheetName);
                    _lblCurrentLinkStatus.ForeColor = Color.FromArgb(16, 137, 62);

                    _txtSourcePath.Text = resolvedSrc;
                    LoadSheetsFromSource(info.ExistingLinkConfig.SheetName, info.ExistingLinkConfig.Columns);
                }
                else
                {
                    _lblCurrentLinkStatus.Text = "Planilha: nao configurada";
                    _lblCurrentLinkStatus.ForeColor = Color.FromArgb(148, 163, 184);
                    _lastLoadedSource = "";
                    _txtSourcePath.Text = "";
                    _cmbSheets.Items.Clear();
                    ResetHeaderCombos();
                    SetHeaderAlert("Selecione ou crie uma planilha para verificar os cabecalhos.", false, false);
                }
            }
            catch (Exception ex)
            {
                SetStatusLine("Erro: " + ex.Message, true);
            }
            finally
            {
                _isLoadingUi = false;
            }
        }

        private static string GetShortSourceName(string src)
        {
            if (string.IsNullOrWhiteSpace(src)) return "";
            if (src.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                src.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
                return "Google Sheets (URL)";
            return Path.GetFileName(src);
        }

        private void AutoLoadSheetsIfSourceChanged()
        {
            if (_isLoadingUi) return;
            string current = (_txtSourcePath.Text ?? "").Trim();
            if (string.IsNullOrEmpty(current)) return;
            if (string.Equals(current, _lastLoadedSource, StringComparison.OrdinalIgnoreCase)) return;

            LoadSheetsFromSource(null, null);
        }

        private void BrowseSpreadsheetFile()
        {
            using (var dlg = new OpenFileDialog())
            {
                dlg.Title = "Selecionar Planilha (Excel, ONLYOFFICE, LibreOffice ou Google Sheets)";
                dlg.Filter = "Planilhas (*.xlsx;*.xlsm;*.ods;*.gsheet)|*.xlsx;*.xlsm;*.ods;*.gsheet|Todos os arquivos (*.*)|*.*";
                string dir = GetBestInitialDirectory();
                if (!string.IsNullOrEmpty(dir))
                    dlg.InitialDirectory = dir;

                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    _txtSourcePath.Text = dlg.FileName;
                    LoadSheetsFromSource(null, null);
                }
            }
        }

        /// <summary>Cria uma nova planilha .xlsx limpa (Variavel | Valor / Equacao | Comentario) e oferece abrir no editor padrao.</summary>
        private void CreateNewSpreadsheetFile()
        {
            ActiveDocInfo info = SolidWorksSyncService.GetActiveDocumentInfo(_swApp);
            string baseName = "Projeto";
            if (info.HasDocument)
            {
                string docBase = !string.IsNullOrEmpty(info.FilePath)
                    ? Path.GetFileNameWithoutExtension(info.FilePath)
                    : Path.GetFileNameWithoutExtension(info.Title);
                if (!string.IsNullOrWhiteSpace(docBase))
                    baseName = docBase;
            }

            using (var dlg = new SaveFileDialog())
            {
                dlg.Title = "Criar Nova Planilha .xlsx de Variaveis";
                dlg.Filter = "Planilha Excel / ONLYOFFICE (*.xlsx)|*.xlsx";
                dlg.DefaultExt = "xlsx";
                dlg.AddExtension = true;
                dlg.FileName = baseName + "_Planilha.xlsx";

                string initialDir = GetBestInitialDirectory();
                if (!string.IsNullOrEmpty(initialDir))
                    dlg.InitialDirectory = initialDir;

                if (dlg.ShowDialog() != DialogResult.OK)
                    return;

                try
                {
                    SpreadsheetReader.CreateMinimalXlsx(dlg.FileName, baseName);
                    _txtSourcePath.Text = dlg.FileName;
                    if (string.IsNullOrWhiteSpace(_txtOutputTxtPath.Text))
                        _txtOutputTxtPath.Text = Path.Combine(Path.GetDirectoryName(dlg.FileName) ?? "", baseName + "_GVL.txt");

                    LoadSheetsFromSource(baseName, null);
                    SetStatusLine("Planilha criada: " + Path.GetFileName(dlg.FileName), false);

                    var openNow = MessageBox.Show(
                        "Planilha criada com sucesso!\r\nDeseja abrir agora no seu editor padrao (ONLYOFFICE / Excel)?",
                        "Nova Planilha .xlsx",
                        MessageBoxButtons.YesNo,
                        MessageBoxIcon.Question);

                    if (openNow == DialogResult.Yes)
                        LaunchFileOrUrl(dlg.FileName);
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Erro ao criar planilha:\r\n" + ex.Message,
                        "Nova Planilha .xlsx", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        /// <summary>Abre o SaveFileDialog moderno do Windows para escolher pasta e nome do arquivo GVL (.txt).</summary>
        private string PromptSaveTxtPath(string currentPath, string suggestedSheetName)
        {
            using (var dlg = new SaveFileDialog())
            {
                dlg.Title = "Salvar arquivo GVL do SOLIDWORKS (.txt)";
                dlg.Filter = "Arquivo GVL SolidWorks (*.txt)|*.txt";
                dlg.DefaultExt = "txt";
                dlg.AddExtension = true;
                dlg.OverwritePrompt = false;

                string initialDir = "";
                string initialFile = "";

                if (!string.IsNullOrWhiteSpace(currentPath))
                {
                    try
                    {
                        initialDir = Path.GetDirectoryName(currentPath) ?? "";
                        initialFile = Path.GetFileName(currentPath) ?? "";
                    }
                    catch { }
                }

                if (string.IsNullOrEmpty(initialDir) || !Directory.Exists(initialDir))
                    initialDir = GetBestInitialDirectory();

                if (string.IsNullOrEmpty(initialFile))
                {
                    string safe = string.IsNullOrWhiteSpace(suggestedSheetName) ? "Projeto" : suggestedSheetName.Trim();
                    foreach (char bad in Path.GetInvalidFileNameChars())
                        safe = safe.Replace(bad, '_');
                    initialFile = safe.EndsWith("_GVL", StringComparison.OrdinalIgnoreCase)
                        ? safe + ".txt"
                        : safe + "_GVL.txt";
                }

                if (!string.IsNullOrEmpty(initialDir) && Directory.Exists(initialDir))
                    dlg.InitialDirectory = initialDir;
                dlg.FileName = initialFile;

                return dlg.ShowDialog() == DialogResult.OK ? dlg.FileName : "";
            }
        }

        private void BrowseOutputTxtFile()
        {
            string chosen = PromptSaveTxtPath(_txtOutputTxtPath.Text, _cmbSheets.SelectedItem as string);
            if (!string.IsNullOrEmpty(chosen))
                _txtOutputTxtPath.Text = chosen;
        }

        private string GetBestInitialDirectory()
        {
            if (!string.IsNullOrWhiteSpace(_txtOutputTxtPath.Text))
            {
                try
                {
                    string d = Path.GetDirectoryName(_txtOutputTxtPath.Text.Trim());
                    if (!string.IsNullOrEmpty(d) && Directory.Exists(d)) return d;
                }
                catch { }
            }
            if (!string.IsNullOrWhiteSpace(_txtSourcePath.Text))
            {
                try
                {
                    string s = _txtSourcePath.Text.Trim();
                    if (!s.StartsWith("http", StringComparison.OrdinalIgnoreCase))
                    {
                        string d = Path.GetDirectoryName(s);
                        if (!string.IsNullOrEmpty(d) && Directory.Exists(d)) return d;
                    }
                }
                catch { }
            }
            ActiveDocInfo info = SolidWorksSyncService.GetActiveDocumentInfo(_swApp);
            if (!string.IsNullOrEmpty(info.DirectoryPath) && Directory.Exists(info.DirectoryPath))
                return info.DirectoryPath;
            return "";
        }

        private void LoadSheetsFromSource(string preferredSheet, GvlColumnMapping preferredColumns)
        {
            string src = (_txtSourcePath.Text ?? "").Trim();
            if (string.IsNullOrEmpty(src)) return;

            bool prevLoading = _isLoadingUi;
            _isLoadingUi = true;
            try
            {
                Cursor.Current = Cursors.WaitCursor;
                List<string> sheets = SpreadsheetReader.GetSheetNames(src);
                _lastLoadedSource = src;
                _cmbSheets.Items.Clear();

                foreach (string s in sheets)
                    _cmbSheets.Items.Add(s);

                if (_cmbSheets.Items.Count == 0)
                {
                    SetHeaderAlert("Nenhuma aba visivel encontrada nessa planilha.", true, false);
                    return;
                }

                // Por padrao, seleciona sempre a primeira aba (indice 0), ou a aba ja salva no vinculo
                int selectIdx = 0;
                if (!string.IsNullOrEmpty(preferredSheet))
                {
                    for (int i = 0; i < sheets.Count; i++)
                    {
                        if (string.Equals(sheets[i], preferredSheet, StringComparison.OrdinalIgnoreCase))
                        {
                            selectIdx = i;
                            break;
                        }
                    }
                }

                _cmbSheets.SelectedIndex = selectIdx;
                OnSelectedSheetChanged(preferredColumns);
            }
            catch (Exception ex)
            {
                SetHeaderAlert("Erro ao ler planilha: " + ex.Message, true, false);
            }
            finally
            {
                Cursor.Current = Cursors.Default;
                _isLoadingUi = prevLoading;
            }
        }

        private void OnSelectedSheetChanged(GvlColumnMapping preferredColumns)
        {
            string src = (_txtSourcePath.Text ?? "").Trim();
            string sheet = _cmbSheets.SelectedItem as string;
            if (string.IsNullOrEmpty(src) || string.IsNullOrEmpty(sheet)) return;

            try
            {
                Cursor.Current = Cursors.WaitCursor;
                HeaderInspectionResult res = SpreadsheetReader.InspectSheetHeaders(src, sheet, preferredColumns);

                PopulateHeaderCombo(_cmbColName, res.AvailableHeaders, res.MatchedNameHeader, false);
                PopulateHeaderCombo(_cmbColValue, res.AvailableHeaders, res.MatchedValueHeader, false);
                PopulateHeaderCombo(_cmbColComment, res.AvailableHeaders, res.MatchedCommentHeader, true);

                // Se ainda nao houver .txt vinculado, sugere <NomeDaAba>_GVL.txt na pasta do projeto
                ActiveDocInfo info = SolidWorksSyncService.GetActiveDocumentInfo(_swApp);
                if (!info.IsLinkedToTxt)
                {
                    string safeName = sheet.Trim();
                    foreach (char bad in Path.GetInvalidFileNameChars())
                        safeName = safeName.Replace(bad, '_');
                    string suggestedTxt = safeName.EndsWith("_GVL", StringComparison.OrdinalIgnoreCase)
                        ? safeName + ".txt"
                        : safeName + "_GVL.txt";
                    string dir = GetBestInitialDirectory();
                    _txtOutputTxtPath.Text = !string.IsNullOrEmpty(dir)
                        ? Path.Combine(dir, suggestedTxt)
                        : suggestedTxt;
                }

                HighlightMissing(_cmbColName, !res.FoundName);
                HighlightMissing(_cmbColValue, !res.FoundValue);
                HighlightMissing(_cmbColComment, !res.FoundComment);

                var missing = new List<string>();
                if (!res.FoundName) missing.Add("Variavel");
                if (!res.FoundValue) missing.Add("Valor / Equacao");
                if (!res.FoundComment) missing.Add("Comentario");

                if (missing.Count == 0)
                {
                    SetHeaderAlert(string.Format("Cabecalhos OK (linha {0}): Variavel, Valor / Equacao e Comentario.", res.HeaderRowNumber), false, true);
                }
                else
                {
                    SetHeaderAlert(string.Format(
                        "Atencao: nao encontrei automaticamente: {0}. Selecione ou edite o nome da coluna nos campos destacados.",
                        string.Join(", ", missing)), true, false);
                }

                RefreshEvaluatesToGrid();
            }
            catch (Exception ex)
            {
                SetHeaderAlert("Erro ao inspecionar aba: " + ex.Message, true, false);
            }
            finally
            {
                Cursor.Current = Cursors.Default;
            }
        }

        private void ResetHeaderCombos()
        {
            foreach (var cb in new[] { _cmbColName, _cmbColValue, _cmbColComment })
            {
                cb.Items.Clear();
                cb.Text = "";
                cb.BackColor = Color.White;
            }
            if (_gridEval != null)
                _gridEval.Rows.Clear();
        }

        private void RefreshEvaluatesToGrid()
        {
            if (_gridEval == null) return;
            _gridEval.Rows.Clear();

            string src = (_txtSourcePath.Text ?? "").Trim();
            string sheet = _cmbSheets.SelectedItem as string;
            if (string.IsNullOrEmpty(src) || string.IsNullOrEmpty(sheet)) return;

            var map = new GvlColumnMapping
            {
                NameColumn = (_cmbColName.Text ?? "").Trim(),
                ValueColumn = (_cmbColValue.Text ?? "").Trim(),
                CommentColumn = (_cmbColComment.Text ?? "").Trim()
            };
            if (string.IsNullOrEmpty(map.NameColumn) || string.IsNullOrEmpty(map.ValueColumn))
                return;

            try
            {
                SwLinearUnit targetUnit = SolidWorksSyncService.GetActiveDocumentLinearUnit(_swApp);
                List<EvaluatedVariableRow> evalRows = SpreadsheetReader.PreviewSheetEvaluation(src, sheet, map, targetUnit);
                PopulateEvalGrid(evalRows);
            }
            catch { }
        }

        private void PopulateEvalGrid(List<EvaluatedVariableRow> evalRows)
        {
            if (_gridEval == null) return;
            _gridEval.Rows.Clear();
            if (evalRows == null) return;

            foreach (var er in evalRows)
            {
                int idx = _gridEval.Rows.Add(er.VarName, er.RawExpression, er.EvaluatesTo);
                if (er.HasError)
                {
                    _gridEval.Rows[idx].Cells[2].Style.BackColor = Color.FromArgb(254, 226, 226);
                    _gridEval.Rows[idx].Cells[2].Style.ForeColor = Color.FromArgb(185, 28, 28);
                }
            }
        }

        private static void PopulateHeaderCombo(ComboBox cb, List<string> headers, string matched, bool allowEmptyOption)
        {
            cb.Items.Clear();
            if (allowEmptyOption)
                cb.Items.Add("");
            foreach (string h in headers)
                cb.Items.Add(h);
            cb.Text = matched ?? "";
        }

        private static void HighlightMissing(ComboBox cb, bool isMissing)
        {
            cb.BackColor = isMissing ? Color.FromArgb(254, 243, 199) : Color.White;
        }

        private void SetHeaderAlert(string text, bool isWarning, bool isSuccess)
        {
            _lblHeaderAlert.Text = text;
            if (isWarning)
            {
                _lblHeaderAlert.BackColor = Color.FromArgb(254, 243, 199);
                _lblHeaderAlert.ForeColor = Color.FromArgb(146, 64, 14);
            }
            else if (isSuccess)
            {
                _lblHeaderAlert.BackColor = Color.FromArgb(220, 252, 231);
                _lblHeaderAlert.ForeColor = Color.FromArgb(22, 101, 52);
            }
            else
            {
                _lblHeaderAlert.BackColor = Color.FromArgb(241, 245, 249);
                _lblHeaderAlert.ForeColor = Color.FromArgb(71, 85, 105);
            }
        }

        /// <summary>
        /// Exporta o .txt, salva o .txt.gvl.json e vincula no SOLIDWORKS.
        /// Se 'alwaysPromptPathWhenMissing' for true (chamado via Atualizar GVL sem .txt vinculado),
        /// abre o SaveFileDialog moderno do Windows para o usuario confirmar onde criar o .txt.
        /// </summary>
        public bool ExecuteSaveAndLink(bool promptSaveDialog)
        {
            AutoLoadSheetsIfSourceChanged();

            string src = (_txtSourcePath.Text ?? "").Trim();
            string sheet = _cmbSheets.SelectedItem as string;

            if (string.IsNullOrEmpty(src) || string.IsNullOrEmpty(sheet))
            {
                MessageBox.Show("Selecione uma planilha e uma aba antes de vincular.", "GVL Planilha",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return false;
            }

            string colName = (_cmbColName.Text ?? "").Trim();
            string colValue = (_cmbColValue.Text ?? "").Trim();
            string colComment = (_cmbColComment.Text ?? "").Trim();

            if (string.IsNullOrEmpty(colName) || string.IsNullOrEmpty(colValue))
            {
                MessageBox.Show("Informe o nome do cabecalho para 'Variavel' e 'Valor / Equacao' antes de exportar.",
                    "Colunas obrigatorias", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                HighlightMissing(_cmbColName, string.IsNullOrEmpty(colName));
                HighlightMissing(_cmbColValue, string.IsNullOrEmpty(colValue));
                return false;
            }

            if (string.IsNullOrEmpty(colComment))
            {
                var confirm = MessageBox.Show(
                    "A coluna de Comentario esta vazia. Deseja exportar e vincular sem comentarios?",
                    "Coluna de Comentario vazia",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question);
                if (confirm != DialogResult.Yes) return false;
            }

            string fullTxtPath = (_txtOutputTxtPath.Text ?? "").Trim();
            if (promptSaveDialog || string.IsNullOrEmpty(fullTxtPath) || !Path.IsPathRooted(fullTxtPath))
            {
                string chosen = PromptSaveTxtPath(fullTxtPath, sheet);
                if (string.IsNullOrEmpty(chosen)) return false;
                fullTxtPath = chosen;
                _txtOutputTxtPath.Text = fullTxtPath;
            }

            if (!fullTxtPath.EndsWith(".txt", StringComparison.OrdinalIgnoreCase))
                fullTxtPath += ".txt";

            var mapping = new GvlColumnMapping
            {
                NameColumn = colName,
                ValueColumn = colValue,
                CommentColumn = colComment
            };

            try
            {
                Cursor.Current = Cursors.WaitCursor;
                ExportResult exp = SolidWorksSyncService.ConfigureExportAndLinkActiveDoc(
                    _swApp, src, sheet, mapping, fullTxtPath, "UTF8BOM");

                PopulateEvalGrid(exp.EvaluatedRows);
                SetStatusLine(string.Format("Atualizado ({0}): {1} ({2} var.)",
                    DateTime.Now.ToString("HH:mm:ss"), Path.GetFileName(exp.TxtPath), exp.VariableCount), false);

                if (exp.Warnings.Count > 0)
                {
                    MessageBox.Show(string.Join("\r\n", exp.Warnings),
                        "GVL Planilha - Avisos", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }

                RefreshFromActiveDocument();
                return true;
            }
            catch (Exception ex)
            {
                SetStatusLine("Erro: " + ex.Message, true);
                MessageBox.Show(ex.Message, "Erro ao salvar e vincular GVL", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }
            finally
            {
                Cursor.Current = Cursors.Default;
            }
        }

        /// <summary>
        /// Acao do botao principal "Atualizar GVL" do CommandManager:
        /// - Se ja existe .txt vinculado (ou montagem com pecas vinculadas): atualiza os .txt e reconstroi tudo.
        /// - Se a peca ainda NAO tem .txt vinculado, mas tem uma planilha selecionada no painel:
        ///   abre o SaveFileDialog moderno do Windows perguntando onde salvar o .txt, cria, vincula e reconstroi!
        /// - Se nao tem nem planilha nem .txt: abre o painel de configuracao e orienta o usuario.
        /// </summary>
        public void ExecutePrimaryUpdate(Action showTaskPaneAction)
        {
            ActiveDocInfo info = SolidWorksSyncService.GetActiveDocumentInfo(_swApp);
            if (!info.HasDocument || (!info.IsPart && !info.IsAssembly))
            {
                MessageBox.Show("Abra uma Peca (.SLDPRT) ou Montagem (.SLDASM) para atualizar o GVL.",
                    "Atualizar GVL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            // Caso 1: Peca sem .txt vinculado (ou .txt sem .gvl.json), mas com planilha ja selecionada no painel
            if (info.IsPart && (!info.IsLinkedToTxt || info.ExistingLinkConfig == null))
            {
                string srcInPanel = (_txtSourcePath.Text ?? "").Trim();
                if (!string.IsNullOrEmpty(srcInPanel))
                {
                    // Se o .txt ainda nao existe/nao esta vinculado, pergunta onde salvar usando o SaveFileDialog do Windows
                    bool needPrompt = !info.IsLinkedToTxt;
                    ExecuteSaveAndLink(needPrompt);
                    return;
                }

                if (showTaskPaneAction != null) showTaskPaneAction();
                MessageBox.Show(
                    "Esta peca ainda nao tem uma planilha vinculada.\r\nSelecione ou crie uma planilha no painel 'GVL Planilha'.",
                    "Atualizar GVL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            // Caso 2: Atualizacao normal de Peca ja vinculada ou Montagem inteira
            try
            {
                Cursor.Current = Cursors.WaitCursor;
                SyncReport report = SolidWorksSyncService.UpdateActiveDocumentOrAssembly(
                    _swApp, ResolveLightweightEnabled);

                if (report.LastEvaluatedRows != null && report.LastEvaluatedRows.Count > 0)
                    PopulateEvalGrid(report.LastEvaluatedRows);

                // Se for uma montagem sem nenhuma peca vinculada, mas ha uma planilha selecionada no painel para a raiz
                if (info.IsAssembly && report.UpdatedTxtCount == 0 && report.Errors.Count == 0 &&
                    !string.IsNullOrWhiteSpace(_txtSourcePath.Text))
                {
                    ExecuteSaveAndLink(!info.IsLinkedToTxt);
                    return;
                }

                if (report.UpdatedTxtCount > 0)
                {
                    SetStatusLine(string.Format("Atualizado ({0}): {1} .txt | {2} modelo(s) | {3} var.",
                        DateTime.Now.ToString("HH:mm:ss"),
                        report.UpdatedTxtCount,
                        report.UpdatedModelCount,
                        report.TotalVariablesExported), false);
                }

                if (report.Errors.Count > 0)
                {
                    SetStatusLine("Erros ao atualizar GVL.", true);
                    MessageBox.Show(string.Join("\r\n", report.Errors),
                        "Atualizar GVL - Erros", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                else if (report.UpdatedTxtCount == 0 && report.Warnings.Count > 0)
                {
                    if (showTaskPaneAction != null) showTaskPaneAction();
                    MessageBox.Show(string.Join("\r\n", report.Warnings),
                        "Atualizar GVL", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else if (report.Warnings.Count > 0)
                {
                    MessageBox.Show(string.Join("\r\n", report.Warnings),
                        "Atualizar GVL - Avisos", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (Exception ex)
            {
                SetStatusLine("Erro: " + ex.Message, true);
                MessageBox.Show(ex.Message, "Atualizar GVL", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                Cursor.Current = Cursors.Default;
            }
        }

        /// <summary>
        /// Acao do botao principal "Abrir Planilha" do CommandManager:
        /// Abre no ONLYOFFICE / Excel / Navegador a planilha vinculada ao documento ativo
        /// (ou a planilha geral usada pelas pecas da montagem aberta).
        /// </summary>
        public void ExecuteOpenLinkedSpreadsheet(Action showTaskPaneAction)
        {
            ActiveDocInfo info = SolidWorksSyncService.GetActiveDocumentInfo(_swApp);

            // 1. Documento ativo tem vinculo salvo na propria peca/montagem
            if (info.ExistingLinkConfig != null)
            {
                string resolved = info.ExistingLinkConfig.ResolveSourcePath(info.ReferencePathForRelative);
                if (!string.IsNullOrWhiteSpace(resolved))
                {
                    LaunchFileOrUrl(resolved);
                    return;
                }
            }

            // 2. Ha uma planilha preenchida no painel de configuracao
            string panelSrc = (_txtSourcePath.Text ?? "").Trim();
            if (!string.IsNullOrEmpty(panelSrc))
            {
                LaunchFileOrUrl(panelSrc);
                return;
            }

            // 3. Se for Montagem sem planilha na raiz, procura planilhas vinculadas as pecas da montagem
            if (info.IsAssembly)
            {
                AssemblyScanResult scan = SolidWorksSyncService.ScanActiveAssembly(_swApp, ResolveLightweightEnabled);
                var uniqueSources = scan.LinkedTxts
                    .Where(t => t.HasSpreadsheetLink && t.LinkConfig != null)
                    .Select(t => t.LinkConfig.ResolveSourcePath(t.ReferenceFileForSource))
                    .Where(p => !string.IsNullOrWhiteSpace(p))
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .ToList();

                if (uniqueSources.Count == 1)
                {
                    LaunchFileOrUrl(uniqueSources[0]);
                    return;
                }

                if (uniqueSources.Count > 1)
                {
                    string picked = ShowPickSpreadsheetDialog(uniqueSources);
                    if (!string.IsNullOrEmpty(picked))
                        LaunchFileOrUrl(picked);
                    return;
                }
            }

            if (showTaskPaneAction != null) showTaskPaneAction();
            MessageBox.Show(
                "Nenhuma planilha vinculada encontrada para o documento ativo.\r\nSelecione ou crie uma planilha no painel 'GVL Planilha'.",
                "Abrir Planilha", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }

        private static string ShowPickSpreadsheetDialog(List<string> sources)
        {
            using (var form = new Form())
            {
                form.Text = "Abrir Planilha da Montagem";
                form.Width = 460;
                form.Height = 250;
                form.StartPosition = FormStartPosition.CenterParent;
                form.FormBorderStyle = FormBorderStyle.FixedDialog;
                form.MaximizeBox = false;
                form.MinimizeBox = false;

                var lbl = new Label
                {
                    Text = "Esta montagem utiliza mais de uma planilha. Escolha qual abrir:",
                    Dock = DockStyle.Top,
                    Height = 32,
                    Padding = new Padding(10, 8, 10, 0)
                };

                var list = new ListBox
                {
                    Dock = DockStyle.Fill,
                    Margin = new Padding(10)
                };
                foreach (string s in sources) list.Items.Add(s);
                if (list.Items.Count > 0) list.SelectedIndex = 0;

                var btnPanel = new FlowLayoutPanel
                {
                    Dock = DockStyle.Bottom,
                    FlowDirection = FlowDirection.RightToLeft,
                    Height = 42,
                    Padding = new Padding(8)
                };
                var btnOk = new Button { Text = "Abrir", DialogResult = DialogResult.OK, Width = 85 };
                var btnCancel = new Button { Text = "Cancelar", DialogResult = DialogResult.Cancel, Width = 85 };
                btnPanel.Controls.Add(btnCancel);
                btnPanel.Controls.Add(btnOk);

                list.DoubleClick += (s, e) => { form.DialogResult = DialogResult.OK; form.Close(); };

                form.Controls.Add(list);
                form.Controls.Add(lbl);
                form.Controls.Add(btnPanel);
                form.AcceptButton = btnOk;
                form.CancelButton = btnCancel;

                return form.ShowDialog() == DialogResult.OK ? (list.SelectedItem as string) : "";
            }
        }

        private void ShowAssemblyScanDialog()
        {
            try
            {
                Cursor.Current = Cursors.WaitCursor;
                AssemblyScanResult scan = SolidWorksSyncService.ScanActiveAssembly(_swApp, ResolveLightweightEnabled);
                var sb = new StringBuilder();
                sb.AppendLine(string.Format("Montagem: {0} ({1} modelos unicos)", scan.RootTitle, scan.TotalUniqueModelsScanned));
                sb.AppendLine();

                if (scan.LinkedTxts.Count == 0)
                {
                    sb.AppendLine("Nenhum arquivo GVL (.txt) externo vinculado encontrado.");
                }
                else
                {
                    foreach (LinkedTxtEntry entry in scan.LinkedTxts)
                    {
                        if (entry.HasSpreadsheetLink)
                        {
                            string srcShort = GetShortSourceName(entry.LinkConfig.ResolveSourcePath(entry.ReferenceFileForSource));
                            sb.AppendLine(string.Format("• [PLANILHA] {0}", Path.GetFileName(entry.TxtPath)));
                            sb.AppendLine(string.Format("   Origem: {0}  |  Aba: '{1}'", srcShort, entry.LinkConfig.SheetName));
                            sb.AppendLine(string.Format("   Pecas: {0}", string.Join(", ", entry.ComponentNames)));
                            sb.AppendLine();
                        }
                        else
                        {
                            sb.AppendLine(string.Format("• [TXT SEM PLANILHA] {0}", Path.GetFileName(entry.TxtPath)));
                            sb.AppendLine(string.Format("   Pecas: {0}", string.Join(", ", entry.ComponentNames)));
                            sb.AppendLine();
                        }
                    }
                }

                if (scan.LightweightSkippedCount > 0)
                    sb.AppendLine(string.Format("Nota: {0} componente(s) leve(s) (Lightweight) ignorado(s).", scan.LightweightSkippedCount));

                MessageBox.Show(sb.ToString().Trim(), "Pecas Vinculadas na Montagem", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Erro ao inspecionar montagem", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                Cursor.Current = Cursors.Default;
            }
        }

        private static void LaunchFileOrUrl(string target)
        {
            try
            {
                Process.Start(new ProcessStartInfo(target) { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                MessageBox.Show("Nao foi possivel abrir a planilha:\r\n" + ex.Message,
                    "Abrir Planilha", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}
