using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using SolidWorks.Interop.sldworks;

namespace SwGvlSheetSync
{
    /// <summary>
    /// Painel lateral WinForms hospedado no Task Pane do SOLIDWORKS 2025 via DisplayWindowFromHandlex64.
    /// Organizado em 5 blocos:
    /// 1. Card de contexto do documento ativo (Peca ou Montagem + vinculo atual)
    /// 2. Acoes rapidas (Atualizar GVL da Peca ou Montagem inteira + Listar pecas vinculadas)
    /// 3. Configuracao de vinculo (Planilha, Nova .xlsx, Abrir, Aba, Mapeamento dos 3 cabecalhos e pasta .txt)
    /// 4. Grade somente leitura 'Evaluates to' com conversao automatica de unidades em tempo real
    /// 5. Log de sincronizacao
    /// </summary>
    public class GvlTaskPaneControl : UserControl
    {
        private ISldWorks _swApp;
        private bool _isLoadingUi;

        // Bloco 1: Cabecalho do documento ativo
        private Label _lblDocBadge;
        private Label _lblDocName;
        private Label _lblCurrentTxt;
        private Label _lblCurrentLinkStatus;

        // Bloco 2: Acoes rapidas
        private Button _btnUpdateNow;
        private Button _btnScanAssembly;
        private CheckBox _chkResolveLightweight;

        // Bloco 3: Configuracao / Troca de planilha e aba
        private TextBox _txtSourcePath;
        private Button _btnBrowseSource;
        private Button _btnCreateXlsx;
        private Button _btnOpenSource;
        private Button _btnLoadSheets;
        private ComboBox _cmbSheets;

        // Mapeamento das 3 colunas principais (sem coluna separada de unidade)
        private Label _lblHeaderAlert;
        private ComboBox _cmbColName;
        private ComboBox _cmbColValue;
        private ComboBox _cmbColComment;

        // Destino TXT
        private TextBox _txtOutputFolder;
        private Button _btnBrowseFolder;
        private TextBox _txtOutputFileName;
        private Button _btnSaveAndLink;

        // Bloco 4: Previa Evaluates to (somente leitura)
        private DataGridView _gridEval;

        // Bloco 5: Log
        private TextBox _txtLog;

        public GvlTaskPaneControl()
        {
            InitializeLayout();
        }

        /// <summary>Recebe a instancia ativa do SOLIDWORKS e carrega imediatamente o estado do documento aberto.</summary>
        public void AttachSolidWorks(ISldWorks swApp)
        {
            _swApp = swApp;
            RefreshFromActiveDocument();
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

            // --- 1. Card Documento Ativo ---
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
                Text = "TXT atual: (nenhum)",
                AutoSize = true,
                MaximumSize = new Size(280, 0),
                ForeColor = Color.FromArgb(71, 85, 105),
                Margin = new Padding(0, 4, 0, 2)
            };

            _lblCurrentLinkStatus = new Label
            {
                Text = "Planilha: nao vinculada",
                AutoSize = true,
                MaximumSize = new Size(280, 0),
                ForeColor = Color.FromArgb(148, 163, 184),
                Font = new Font("Segoe UI", 8.25f, FontStyle.Italic),
                Margin = new Padding(0, 0, 0, 2)
            };

            docTable.Controls.Add(topRow);
            docTable.Controls.Add(_lblCurrentTxt);
            docTable.Controls.Add(_lblCurrentLinkStatus);
            pnlDoc.Controls.Add(docTable);
            mainLayout.Controls.Add(pnlDoc);

            // --- 2. Botao Principal de Atualizacao ---
            _btnUpdateNow = new Button
            {
                Text = "Atualizar GVL Agora",
                Dock = DockStyle.Top,
                Height = 36,
                BackColor = Color.FromArgb(22, 119, 255),
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat,
                Font = new Font("Segoe UI", 9.5f, FontStyle.Bold),
                Cursor = Cursors.Hand,
                Margin = new Padding(0, 0, 0, 4)
            };
            _btnUpdateNow.FlatAppearance.BorderSize = 0;
            _btnUpdateNow.Click += (s, e) => ExecuteSyncNow();
            mainLayout.Controls.Add(_btnUpdateNow);

            _chkResolveLightweight = new CheckBox
            {
                Text = "Resolver pecas leves (Lightweight) na montagem",
                Checked = true,
                AutoSize = true,
                ForeColor = Color.FromArgb(51, 65, 85),
                Margin = new Padding(2, 0, 0, 4)
            };
            mainLayout.Controls.Add(_chkResolveLightweight);

            _btnScanAssembly = new Button
            {
                Text = "Listar Pecas com Planilha nesta Montagem",
                Dock = DockStyle.Top,
                Height = 27,
                BackColor = Color.White,
                ForeColor = Color.FromArgb(30, 41, 59),
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand,
                Margin = new Padding(0, 0, 0, 10)
            };
            _btnScanAssembly.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
            _btnScanAssembly.Click += (s, e) => ExecuteScanAssembly();
            mainLayout.Controls.Add(_btnScanAssembly);

            // --- 3. Grupo Configuracao / Troca de Planilha ---
            var grpConfig = new GroupBox
            {
                Text = "Vincular / Trocar Planilha deste Documento",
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

            cfgTable.Controls.Add(MakeFieldLabel("1. Planilha (.xlsx, .ods, .gsheet ou link Google Sheets):"));

            var srcRow = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 2,
                Margin = new Padding(0, 0, 0, 4)
            };
            srcRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            srcRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            _txtSourcePath = new TextBox { Dock = DockStyle.Fill, Margin = new Padding(0, 1, 4, 0) };
            _btnBrowseSource = new Button { Text = "...", Width = 32, Height = 23, FlatStyle = FlatStyle.System, Margin = new Padding(0) };
            _btnBrowseSource.Click += (s, e) => BrowseSpreadsheetFile();

            srcRow.Controls.Add(_txtSourcePath, 0, 0);
            srcRow.Controls.Add(_btnBrowseSource, 1, 0);
            cfgTable.Controls.Add(srcRow);

            var sheetActionsRow = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 3,
                Margin = new Padding(0, 0, 0, 6)
            };
            sheetActionsRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 42f));
            sheetActionsRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 32f));
            sheetActionsRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 26f));

            _btnLoadSheets = new Button
            {
                Text = "Carregar Abas",
                Dock = DockStyle.Fill,
                Height = 25,
                BackColor = Color.FromArgb(241, 245, 249),
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand,
                Margin = new Padding(0, 0, 4, 0)
            };
            _btnLoadSheets.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
            _btnLoadSheets.Click += (s, e) => LoadSheetsFromSource(null, null);

            _btnCreateXlsx = new Button
            {
                Text = "Nova .xlsx",
                Dock = DockStyle.Fill,
                Height = 25,
                BackColor = Color.FromArgb(239, 246, 255),
                ForeColor = Color.FromArgb(29, 78, 216),
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand,
                Margin = new Padding(0, 0, 4, 0)
            };
            _btnCreateXlsx.FlatAppearance.BorderColor = Color.FromArgb(147, 197, 253);
            _btnCreateXlsx.Click += (s, e) => CreateNewSpreadsheetFile();

            _btnOpenSource = new Button
            {
                Text = "Abrir",
                Dock = DockStyle.Fill,
                Height = 25,
                BackColor = Color.White,
                ForeColor = Color.FromArgb(30, 41, 59),
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand,
                Margin = new Padding(0)
            };
            _btnOpenSource.FlatAppearance.BorderColor = Color.FromArgb(203, 213, 225);
            _btnOpenSource.Click += (s, e) => OpenCurrentSpreadsheet();

            sheetActionsRow.Controls.Add(_btnLoadSheets, 0, 0);
            sheetActionsRow.Controls.Add(_btnCreateXlsx, 1, 0);
            sheetActionsRow.Controls.Add(_btnOpenSource, 2, 0);
            cfgTable.Controls.Add(sheetActionsRow);

            cfgTable.Controls.Add(MakeFieldLabel("2. Aba da Planilha (1 aba = 1 arquivo .txt):"));
            _cmbSheets = new ComboBox
            {
                Dock = DockStyle.Top,
                DropDownStyle = ComboBoxStyle.DropDownList,
                Margin = new Padding(0, 0, 0, 6)
            };
            _cmbSheets.SelectedIndexChanged += (s, e) =>
            {
                if (!_isLoadingUi) OnSelectedSheetChanged(null);
            };
            cfgTable.Controls.Add(_cmbSheets);

            _lblHeaderAlert = new Label
            {
                Text = "Selecione uma planilha e uma aba para verificar os cabecalhos.",
                AutoSize = true,
                MaximumSize = new Size(275, 0),
                BackColor = Color.FromArgb(241, 245, 249),
                ForeColor = Color.FromArgb(71, 85, 105),
                Padding = new Padding(6, 4, 6, 4),
                Margin = new Padding(0, 2, 0, 6)
            };
            cfgTable.Controls.Add(_lblHeaderAlert);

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

            cfgTable.Controls.Add(MakeFieldLabel("3. Pasta de saida do arquivo .txt:"));
            var dirRow = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                ColumnCount = 2,
                Margin = new Padding(0, 0, 0, 4)
            };
            dirRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100f));
            dirRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            _txtOutputFolder = new TextBox { Dock = DockStyle.Fill, Margin = new Padding(0, 1, 4, 0) };
            _btnBrowseFolder = new Button { Text = "...", Width = 32, Height = 23, FlatStyle = FlatStyle.System, Margin = new Padding(0) };
            _btnBrowseFolder.Click += (s, e) => BrowseOutputFolder();

            dirRow.Controls.Add(_txtOutputFolder, 0, 0);
            dirRow.Controls.Add(_btnBrowseFolder, 1, 0);
            cfgTable.Controls.Add(dirRow);

            cfgTable.Controls.Add(MakeFieldLabel("Nome do arquivo .txt:"));
            _txtOutputFileName = new TextBox { Dock = DockStyle.Top, Margin = new Padding(0, 0, 0, 8) };
            cfgTable.Controls.Add(_txtOutputFileName);

            _btnSaveAndLink = new Button
            {
                Text = "Salvar Vinculo, Exportar .txt e Vincular",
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
            _btnSaveAndLink.Click += (s, e) => ExecuteSaveAndLink();
            cfgTable.Controls.Add(_btnSaveAndLink);

            grpConfig.Controls.Add(cfgTable);
            mainLayout.Controls.Add(grpConfig);

            // --- 4. Tabela Evaluates to (somente leitura) ---
            mainLayout.Controls.Add(MakeFieldLabel("Evaluates to (Previa calculada na unidade do documento):"));
            _gridEval = new DataGridView
            {
                Dock = DockStyle.Top,
                Height = 145,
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
                Margin = new Padding(0, 0, 0, 8)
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

            // --- 5. Log de Sincronizacao ---
            mainLayout.Controls.Add(MakeFieldLabel("Log de Sincronizacao:"));
            _txtLog = new TextBox
            {
                Dock = DockStyle.Top,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                Height = 110,
                BackColor = Color.White,
                Font = new Font("Consolas", 8.25f),
                ForeColor = Color.FromArgb(30, 41, 59)
            };
            mainLayout.Controls.Add(_txtLog);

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

        /// <summary>
        /// Sincroniza a interface com o documento atualmente ativo no SOLIDWORKS.
        /// Chamado automaticamente nos eventos ActiveModelDocChangeNotify e FileOpenPostNotify.
        /// </summary>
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
                    _lblCurrentTxt.Text = "TXT atual: (nenhum)";
                    _lblCurrentLinkStatus.Text = "Planilha: nao vinculada";
                    _btnUpdateNow.Enabled = false;
                    _btnScanAssembly.Visible = false;
                    _chkResolveLightweight.Visible = false;
                    _btnSaveAndLink.Enabled = false;
                    return;
                }

                _lblDocName.Text = info.Title;
                if (info.IsAssembly)
                {
                    _lblDocBadge.Text = "MONTAGEM";
                    _lblDocBadge.BackColor = Color.FromArgb(124, 58, 237);
                    _btnUpdateNow.Text = "Atualizar GVL da Montagem (Todas as Pecas)";
                    _btnUpdateNow.Enabled = true;
                    _btnScanAssembly.Visible = true;
                    _chkResolveLightweight.Visible = true;
                    _btnSaveAndLink.Enabled = true;
                }
                else if (info.IsPart)
                {
                    _lblDocBadge.Text = "PECA";
                    _lblDocBadge.BackColor = Color.FromArgb(2, 132, 199);
                    _btnUpdateNow.Text = "Atualizar GVL desta Peca";
                    _btnUpdateNow.Enabled = true;
                    _btnScanAssembly.Visible = false;
                    _chkResolveLightweight.Visible = false;
                    _btnSaveAndLink.Enabled = true;
                }
                else
                {
                    _lblDocBadge.Text = "OUTRO";
                    _lblDocBadge.BackColor = Color.FromArgb(100, 116, 139);
                    _btnUpdateNow.Enabled = false;
                    _btnScanAssembly.Visible = false;
                    _chkResolveLightweight.Visible = false;
                    _btnSaveAndLink.Enabled = false;
                }

                if (info.IsLinkedToTxt)
                {
                    _lblCurrentTxt.Text = "TXT atual: " + Path.GetFileName(info.LinkedTxtPath);
                    _txtOutputFolder.Text = Path.GetDirectoryName(info.LinkedTxtPath) ?? "";
                    _txtOutputFileName.Text = Path.GetFileName(info.LinkedTxtPath);
                }
                else
                {
                    _lblCurrentTxt.Text = "TXT atual: (nenhum vinculado)";
                    _txtOutputFolder.Text = info.DirectoryPath ?? "";
                    string baseName = !string.IsNullOrEmpty(info.FilePath)
                        ? Path.GetFileNameWithoutExtension(info.FilePath)
                        : Path.GetFileNameWithoutExtension(info.Title);
                    _txtOutputFileName.Text = (string.IsNullOrWhiteSpace(baseName) ? "GVL" : baseName) + ".txt";
                }

                if (info.ExistingLinkConfig != null)
                {
                    string resolvedSrc = info.ExistingLinkConfig.ResolveSourcePath(info.LinkedTxtPath);
                    _lblCurrentLinkStatus.Text = string.Format("Vinculo: {0} -> Aba '{1}'",
                        GetShortSourceName(resolvedSrc), info.ExistingLinkConfig.SheetName);
                    _lblCurrentLinkStatus.ForeColor = Color.FromArgb(16, 137, 62);

                    _txtSourcePath.Text = resolvedSrc;
                    LoadSheetsFromSource(info.ExistingLinkConfig.SheetName, info.ExistingLinkConfig.Columns);
                }
                else
                {
                    _lblCurrentLinkStatus.Text = "Planilha: nao vinculada a este documento";
                    _lblCurrentLinkStatus.ForeColor = Color.FromArgb(148, 163, 184);
                    _cmbSheets.Items.Clear();
                    ResetHeaderCombos();
                    SetHeaderAlert("Selecione uma planilha e uma aba para verificar os cabecalhos.", false, false);
                }
            }
            catch (Exception ex)
            {
                AppendLog("[ERRO] " + ex.Message);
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

        private void BrowseSpreadsheetFile()
        {
            using (var dlg = new OpenFileDialog())
            {
                dlg.Title = "Selecionar Planilha (Excel, ONLYOFFICE, LibreOffice ou Google Sheets)";
                dlg.Filter = "Planilhas (*.xlsx;*.xlsm;*.ods;*.gsheet)|*.xlsx;*.xlsm;*.ods;*.gsheet|Todos os arquivos (*.*)|*.*";
                if (!string.IsNullOrEmpty(_txtOutputFolder.Text) && Directory.Exists(_txtOutputFolder.Text))
                    dlg.InitialDirectory = _txtOutputFolder.Text;

                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    _txtSourcePath.Text = dlg.FileName;
                    LoadSheetsFromSource(null, null);
                }
            }
        }

        /// <summary>Cria uma nova planilha .xlsx limpa no padrao do Equations do SOLIDWORKS e oferece abri-la imediatamente.</summary>
        private void CreateNewSpreadsheetFile()
        {
            ActiveDocInfo info = SolidWorksSyncService.GetActiveDocumentInfo(_swApp);
            string baseName = "GVL_Projeto";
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
                dlg.FileName = baseName + "_GVL.xlsx";

                string initialDir = !string.IsNullOrEmpty(_txtOutputFolder.Text) && Directory.Exists(_txtOutputFolder.Text)
                    ? _txtOutputFolder.Text
                    : info.DirectoryPath;
                if (!string.IsNullOrEmpty(initialDir) && Directory.Exists(initialDir))
                    dlg.InitialDirectory = initialDir;

                if (dlg.ShowDialog() != DialogResult.OK)
                    return;

                try
                {
                    SpreadsheetReader.CreateMinimalXlsx(dlg.FileName, baseName);
                    _txtSourcePath.Text = dlg.FileName;
                    if (string.IsNullOrWhiteSpace(_txtOutputFolder.Text))
                        _txtOutputFolder.Text = Path.GetDirectoryName(dlg.FileName) ?? "";

                    LoadSheetsFromSource(baseName, null);
                    AppendLog(string.Format("[{0}] Planilha criada: {1}",
                        DateTime.Now.ToString("HH:mm:ss"), Path.GetFileName(dlg.FileName)));

                    var openNow = MessageBox.Show(
                        "Planilha criada com sucesso!\r\nDeseja abrir agora no seu editor padrao (ONLYOFFICE / Excel)?",
                        "Nova Planilha .xlsx",
                        MessageBoxButtons.YesNo,
                        MessageBoxIcon.Question);

                    if (openNow == DialogResult.Yes)
                        OpenCurrentSpreadsheet();
                }
                catch (Exception ex)
                {
                    AppendLog("[ERRO] " + ex.Message);
                    MessageBox.Show("Erro ao criar planilha:\r\n" + ex.Message,
                        "Nova Planilha .xlsx", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        private void OpenCurrentSpreadsheet()
        {
            string src = (_txtSourcePath.Text ?? "").Trim();
            if (string.IsNullOrEmpty(src))
            {
                MessageBox.Show("Nenhuma planilha selecionada para abrir.",
                    "GVL Planilha", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            try
            {
                Process.Start(new ProcessStartInfo(src) { UseShellExecute = true });
            }
            catch (Exception ex)
            {
                MessageBox.Show("Nao foi possivel abrir a planilha:\r\n" + ex.Message,
                    "GVL Planilha", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BrowseOutputFolder()
        {
            using (var dlg = new FolderBrowserDialog())
            {
                dlg.Description = "Escolha a pasta onde o arquivo .txt de variaveis sera salvo";
                if (!string.IsNullOrEmpty(_txtOutputFolder.Text) && Directory.Exists(_txtOutputFolder.Text))
                    dlg.SelectedPath = _txtOutputFolder.Text;

                if (dlg.ShowDialog() == DialogResult.OK)
                    _txtOutputFolder.Text = dlg.SelectedPath;
            }
        }

        private void LoadSheetsFromSource(string preferredSheet, GvlColumnMapping preferredColumns)
        {
            string src = (_txtSourcePath.Text ?? "").Trim();
            if (string.IsNullOrEmpty(src))
            {
                MessageBox.Show("Informe o caminho de uma planilha (.xlsx, .ods, .gsheet) ou cole um link do Google Sheets.",
                    "GVL Planilha", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            bool prevLoading = _isLoadingUi;
            _isLoadingUi = true;
            try
            {
                Cursor.Current = Cursors.WaitCursor;
                List<string> sheets = SpreadsheetReader.GetSheetNames(src);
                _cmbSheets.Items.Clear();

                foreach (string s in sheets)
                    _cmbSheets.Items.Add(s);

                if (_cmbSheets.Items.Count == 0)
                {
                    SetHeaderAlert("Nenhuma aba visivel encontrada nessa planilha.", true, false);
                    return;
                }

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
                AppendLog("[ERRO] " + ex.Message);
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

                ActiveDocInfo info = SolidWorksSyncService.GetActiveDocumentInfo(_swApp);
                if (!info.IsLinkedToTxt)
                {
                    string safeName = sheet.Trim();
                    foreach (char bad in Path.GetInvalidFileNameChars())
                        safeName = safeName.Replace(bad, '_');
                    _txtOutputFileName.Text = safeName + ".txt";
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
                    string msg = string.Format("Cabecalhos OK (linha {0}): Variavel, Valor / Equacao e Comentario.", res.HeaderRowNumber);
                    if (!string.IsNullOrEmpty(res.MatchedEvaluatesToHeader))
                        msg += " (+ Evaluates to)";
                    SetHeaderAlert(msg, false, true);
                }
                else
                {
                    string msg = string.Format(
                        "Atencao: nao encontrei automaticamente: {0}. Selecione ou edite o nome da coluna nos campos destacados.",
                        string.Join(", ", missing));
                    SetHeaderAlert(msg, true, false);
                }

                RefreshEvaluatesToGrid();
            }
            catch (Exception ex)
            {
                SetHeaderAlert("Erro ao inspecionar aba: " + ex.Message, true, false);
                AppendLog("[ERRO] " + ex.Message);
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
            catch
            {
                // Ignora durante digitacao parcial de cabecalho
            }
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

        private void ExecuteSaveAndLink()
        {
            string src = (_txtSourcePath.Text ?? "").Trim();
            string sheet = _cmbSheets.SelectedItem as string;
            string outDir = (_txtOutputFolder.Text ?? "").Trim();
            string outFile = (_txtOutputFileName.Text ?? "").Trim();

            if (string.IsNullOrEmpty(src) || string.IsNullOrEmpty(sheet))
            {
                MessageBox.Show("Selecione uma planilha e uma aba antes de salvar.", "GVL Planilha",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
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
                return;
            }

            if (string.IsNullOrEmpty(colComment))
            {
                var confirm = MessageBox.Show(
                    "A coluna de Comentario esta vazia. Deseja exportar e vincular sem comentarios?",
                    "Coluna de Comentario vazia",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question);
                if (confirm != DialogResult.Yes) return;
            }

            if (string.IsNullOrEmpty(outDir))
            {
                MessageBox.Show("Escolha a pasta de saida onde o arquivo .txt sera salvo.",
                    "Pasta de saida", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (string.IsNullOrEmpty(outFile))
                outFile = sheet + ".txt";
            if (!outFile.EndsWith(".txt", StringComparison.OrdinalIgnoreCase))
                outFile += ".txt";

            string fullTxtPath = Path.Combine(outDir, outFile);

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
                AppendLog(string.Format("[{0}] Vinculado e exportado: {1} ({2} variaveis) <- Aba '{3}'{4}",
                    DateTime.Now.ToString("HH:mm:ss"),
                    Path.GetFileName(exp.TxtPath),
                    exp.VariableCount,
                    exp.SheetName,
                    exp.EvaluatesToWrittenToSheet ? " [Evaluates to gravado na .xlsx]" : ""));
                foreach (string w in exp.Warnings)
                    AppendLog("  [AVISO] " + w);

                RefreshFromActiveDocument();
            }
            catch (Exception ex)
            {
                AppendLog("[ERRO] " + ex.Message);
                MessageBox.Show(ex.Message, "Erro ao vincular planilha", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                Cursor.Current = Cursors.Default;
            }
        }

        /// <summary>Executa a atualizacao da peca ativa ou de toda a montagem aberta.</summary>
        public void ExecuteSyncNow()
        {
            try
            {
                Cursor.Current = Cursors.WaitCursor;
                SyncReport report = SolidWorksSyncService.UpdateActiveDocumentOrAssembly(
                    _swApp, _chkResolveLightweight.Checked);

                string ts = DateTime.Now.ToString("HH:mm:ss");
                if (report.LastEvaluatedRows != null && report.LastEvaluatedRows.Count > 0)
                    PopulateEvalGrid(report.LastEvaluatedRows);

                if (report.UpdatedTxtCount > 0)
                {
                    AppendLog(string.Format("[{0}] CONCLUIDO: {1} .txt(s) | {2} modelo(s) | {3} variaveis",
                        ts, report.UpdatedTxtCount, report.UpdatedModelCount, report.TotalVariablesExported));
                }

                foreach (string m in report.Messages) AppendLog("  + " + m);
                foreach (string w in report.Warnings) AppendLog("  [AVISO] " + w);
                foreach (string e in report.Errors) AppendLog("  [ERRO] " + e);

                if (report.Errors.Count > 0)
                {
                    MessageBox.Show(string.Join("\r\n", report.Errors),
                        "GVL Planilha - Erros na atualizacao", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
                else if (report.UpdatedTxtCount == 0 && report.Warnings.Count > 0)
                {
                    MessageBox.Show(string.Join("\r\n", report.Warnings),
                        "GVL Planilha", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                AppendLog("[ERRO] " + ex.Message);
                MessageBox.Show(ex.Message, "GVL Planilha", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                Cursor.Current = Cursors.Default;
            }
        }

        private void ExecuteScanAssembly()
        {
            try
            {
                Cursor.Current = Cursors.WaitCursor;
                AssemblyScanResult scan = SolidWorksSyncService.ScanActiveAssembly(_swApp, _chkResolveLightweight.Checked);
                AppendLog(string.Format("=== Montagem '{0}' ({1} modelos unicos) ===",
                    scan.RootTitle, scan.TotalUniqueModelsScanned));

                if (scan.LinkedTxts.Count == 0)
                {
                    AppendLog("  Nenhum arquivo .txt externo vinculado encontrado.");
                }
                else
                {
                    foreach (LinkedTxtEntry entry in scan.LinkedTxts)
                    {
                        if (entry.HasSpreadsheetLink)
                        {
                            string srcShort = GetShortSourceName(entry.LinkConfig.ResolveSourcePath(entry.TxtPath));
                            AppendLog(string.Format("  [PLANILHA] {0} <- {1} (Aba '{2}') | Usado em: {3}",
                                Path.GetFileName(entry.TxtPath),
                                srcShort,
                                entry.LinkConfig.SheetName,
                                string.Join(", ", entry.ComponentNames)));
                        }
                        else
                        {
                            AppendLog(string.Format("  [TXT MANUAL] {0} (sem .gvl.json) | Usado em: {1}",
                                Path.GetFileName(entry.TxtPath),
                                string.Join(", ", entry.ComponentNames)));
                        }
                    }
                }

                if (scan.LightweightSkippedCount > 0)
                    AppendLog(string.Format("  [INFO] {0} componente(s) leve(s) nao inspecionado(s).", scan.LightweightSkippedCount));
            }
            catch (Exception ex)
            {
                AppendLog("[ERRO] " + ex.Message);
            }
            finally
            {
                Cursor.Current = Cursors.Default;
            }
        }

        private void AppendLog(string line)
        {
            if (this.InvokeRequired)
            {
                this.BeginInvoke(new Action<string>(AppendLog), line);
                return;
            }
            if (_txtLog.TextLength > 0)
                _txtLog.AppendText("\r\n");
            _txtLog.AppendText(line);
            _txtLog.SelectionStart = _txtLog.TextLength;
            _txtLog.ScrollToCaret();
        }
    }
}
