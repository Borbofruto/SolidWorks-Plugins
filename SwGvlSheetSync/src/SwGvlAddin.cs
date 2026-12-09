using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using Microsoft.Win32;
using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swconst;
using SolidWorks.Interop.swpublished;

namespace SwGvlSheetSync
{
    /// <summary>
    /// Classe principal do Add-in COM nativo para SOLIDWORKS 2025 (implementa ISwAddin).
    ///
    /// Interface registrada no SOLIDWORKS:
    /// - CommandManager / Menu "GVL Planilha" com 3 botoes principais:
    ///   1. Atualizar GVL  (atualiza .txt vinculado de peca/montagem, ou cria+vincula via SaveFileDialog)
    ///   2. Configurar GVL (abre o painel lateral Task Pane)
    ///   3. Abrir Planilha (abre a planilha vinculada direto no ONLYOFFICE / Excel / Navegador)
    /// - Task Pane lateral ("GVL Planilha") hospedado via DisplayWindowFromHandlex64.
    /// </summary>
    [Guid("7F3D9B2A-4C61-4E8B-9A15-2D8F6E01C450")]
    [ComVisible(true)]
    public class SwGvlAddin : ISwAddin
    {
        private const string AddinTitle = "GVL Planilha Sync";
        private const string AddinDescription = "Sincroniza variaveis globais (GVL) entre planilhas (.xlsx/.ods/.gsheet) e arquivos .txt do SOLIDWORKS";

        private const int MainCmdGroupId = 19450;
        private const int CmdIdUpdate = 19451;
        private const int CmdIdConfigure = 19452;
        private const int CmdIdOpenSheet = 19453;

        private ISldWorks _swApp;
        private SldWorks _swAppEvents;
        private int _addinCookie;
        private ICommandManager _cmdMgr;
        private ITaskpaneView _taskpaneView;
        private GvlTaskPaneControl _taskpaneControl;

        public bool ConnectToSW(object ThisSW, int Cookie)
        {
            try
            {
                _swApp = (ISldWorks)ThisSW;
                _addinCookie = Cookie;

                _swApp.SetAddinCallbackInfo2(0, this, _addinCookie);
                _cmdMgr = _swApp.GetCommandManager(_addinCookie);

                CreateTaskPane();
                CreateCommandManagerUi();
                AttachEvents();

                return true;
            }
            catch (Exception ex)
            {
                try
                {
                    System.Windows.Forms.MessageBox.Show(
                        "Erro ao iniciar Add-in GVL Planilha Sync:\r\n" + ex.Message,
                        AddinTitle,
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Error);
                }
                catch { }
                return false;
            }
        }

        public bool DisconnectFromSW()
        {
            try
            {
                DetachEvents();

                if (_cmdMgr != null)
                {
                    try { _cmdMgr.RemoveCommandGroup2(MainCmdGroupId, false); } catch { }
                    _cmdMgr = null;
                }

                if (_taskpaneView != null)
                {
                    try { _taskpaneView.DeleteView(); } catch { }
                    _taskpaneView = null;
                }

                if (_taskpaneControl != null)
                {
                    try { _taskpaneControl.Dispose(); } catch { }
                    _taskpaneControl = null;
                }

                _swApp = null;
                GC.Collect();
                GC.WaitForPendingFinalizers();
                return true;
            }
            catch
            {
                return false;
            }
        }

        private string GetAssetPath(string fileName)
        {
            string dllDir = Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location) ?? "";
            string full = Path.Combine(dllDir, "icons", fileName);
            return File.Exists(full) ? full : "";
        }

        private void CreateTaskPane()
        {
            string[] tpIcons = new[]
            {
                GetAssetPath("taskpane_20.png"),
                GetAssetPath("taskpane_32.png"),
                GetAssetPath("taskpane_40.png"),
                GetAssetPath("taskpane_64.png"),
                GetAssetPath("taskpane_96.png"),
                GetAssetPath("taskpane_128.png")
            };

            bool hasAllIcons = true;
            foreach (string p in tpIcons)
            {
                if (string.IsNullOrEmpty(p)) { hasAllIcons = false; break; }
            }

            if (hasAllIcons)
                _taskpaneView = _swApp.CreateTaskpaneView3(tpIcons, "GVL Planilha");
            else
                _taskpaneView = _swApp.CreateTaskpaneView2(GetAssetPath("taskpane_20.png"), "GVL Planilha");

            _taskpaneControl = new GvlTaskPaneControl();
            _taskpaneControl.CreateControl();
            _taskpaneView.DisplayWindowFromHandlex64(_taskpaneControl.Handle.ToInt64());
            _taskpaneControl.AttachSolidWorks(_swApp);
        }

        private void CreateCommandManagerUi()
        {
            if (_cmdMgr == null) return;

            int cmdGroupErr = 0;
            ICommandGroup cmdGroup = _cmdMgr.CreateCommandGroup2(
                MainCmdGroupId,
                "GVL Planilha",
                "Sincronizar variaveis globais (GVL) via Planilha",
                "Atualiza arquivos .txt de variaveis globais a partir de planilhas",
                -1,
                true,
                ref cmdGroupErr);

            // Faixa de 3 icones: [0] Atualizar GVL, [1] Configurar GVL, [2] Abrir Planilha
            string[] iconList = new[]
            {
                GetAssetPath("toolbar_20.png"),
                GetAssetPath("toolbar_32.png"),
                GetAssetPath("toolbar_40.png"),
                GetAssetPath("toolbar_64.png"),
                GetAssetPath("toolbar_96.png"),
                GetAssetPath("toolbar_128.png")
            };

            string[] mainIconList = new[]
            {
                GetAssetPath("taskpane_20.png"),
                GetAssetPath("taskpane_32.png"),
                GetAssetPath("taskpane_40.png"),
                GetAssetPath("taskpane_64.png"),
                GetAssetPath("taskpane_96.png"),
                GetAssetPath("taskpane_128.png")
            };

            bool iconsOk = true;
            foreach (string p in iconList) if (string.IsNullOrEmpty(p)) iconsOk = false;
            if (iconsOk)
            {
                cmdGroup.IconList = iconList;
                cmdGroup.MainIconList = mainIconList;
            }

            int menuToolbarOption = (int)(swCommandItemType_e.swMenuItem | swCommandItemType_e.swToolbarItem);

            int idxUpdate = cmdGroup.AddCommandItem2(
                "Atualizar GVL",
                -1,
                "Atualiza o arquivo .txt da peca (ou de toda a montagem) a partir da planilha vinculada",
                "Atualizar GVL",
                0,
                "CmdUpdateGvl",
                "EnableWhenModelOpen",
                CmdIdUpdate,
                menuToolbarOption);

            int idxConfig = cmdGroup.AddCommandItem2(
                "Configurar GVL",
                -1,
                "Abre o painel lateral para vincular, criar ou trocar planilha, aba e colunas",
                "Configurar GVL",
                1,
                "CmdOpenTaskPane",
                "",
                CmdIdConfigure,
                menuToolbarOption);

            int idxOpenSheet = cmdGroup.AddCommandItem2(
                "Abrir Planilha",
                -1,
                "Abre a planilha vinculada a esta peca ou montagem no seu editor padrao",
                "Abrir Planilha",
                2,
                "CmdOpenSpreadsheet",
                "EnableWhenModelOpen",
                CmdIdOpenSheet,
                menuToolbarOption);

            cmdGroup.HasToolbar = true;
            cmdGroup.HasMenu = true;
            cmdGroup.Activate();

            int[] docTypes = new[] { (int)swDocumentTypes_e.swDocPART, (int)swDocumentTypes_e.swDocASSEMBLY };
            foreach (int dt in docTypes)
            {
                CommandTab existingTab = _cmdMgr.GetCommandTab(dt, "GVL Planilha");
                if (existingTab != null)
                {
                    try { _cmdMgr.RemoveCommandTab(existingTab); } catch { }
                }

                CommandTab tab = _cmdMgr.AddCommandTab(dt, "GVL Planilha");
                if (tab != null)
                {
                    ICommandTabBox box = tab.AddCommandTabBox();
                    int[] cmdIDs = new[]
                    {
                        cmdGroup.get_CommandID(idxUpdate),
                        cmdGroup.get_CommandID(idxConfig),
                        cmdGroup.get_CommandID(idxOpenSheet)
                    };
                    int[] textTypes = new[]
                    {
                        (int)swCommandTabButtonTextDisplay_e.swCommandTabButton_TextBelow,
                        (int)swCommandTabButtonTextDisplay_e.swCommandTabButton_TextBelow,
                        (int)swCommandTabButtonTextDisplay_e.swCommandTabButton_TextBelow
                    };
                    box.AddCommands(cmdIDs, textTypes);
                }
            }
        }

        private void AttachEvents()
        {
            _swAppEvents = _swApp as SldWorks;
            if (_swAppEvents != null)
            {
                _swAppEvents.ActiveModelDocChangeNotify += OnActiveModelDocChanged;
                _swAppEvents.FileOpenPostNotify += OnFileOpenPost;
            }
        }

        private void DetachEvents()
        {
            if (_swAppEvents != null)
            {
                try { _swAppEvents.ActiveModelDocChangeNotify -= OnActiveModelDocChanged; } catch { }
                try { _swAppEvents.FileOpenPostNotify -= OnFileOpenPost; } catch { }
                _swAppEvents = null;
            }
        }

        private int OnActiveModelDocChanged()
        {
            try
            {
                if (_taskpaneControl != null)
                    _taskpaneControl.RefreshFromActiveDocument();
            }
            catch { }
            return 0;
        }

        private int OnFileOpenPost(string fileName)
        {
            try
            {
                if (_taskpaneControl != null)
                    _taskpaneControl.RefreshFromActiveDocument();
            }
            catch { }
            return 0;
        }

        // --- Callbacks dos 3 botoes principais ---

        public void CmdUpdateGvl()
        {
            try
            {
                if (_taskpaneControl != null)
                    _taskpaneControl.ExecutePrimaryUpdate(ShowTaskPaneSafe);
            }
            catch { }
        }

        public void CmdOpenTaskPane()
        {
            try
            {
                ShowTaskPaneSafe();
                if (_taskpaneControl != null)
                    _taskpaneControl.RefreshFromActiveDocument();
            }
            catch { }
        }

        public void CmdOpenSpreadsheet()
        {
            try
            {
                if (_taskpaneControl != null)
                    _taskpaneControl.ExecuteOpenLinkedSpreadsheet(ShowTaskPaneSafe);
            }
            catch { }
        }

        private void ShowTaskPaneSafe()
        {
            try
            {
                if (_taskpaneView != null)
                    _taskpaneView.ShowView();
            }
            catch { }
        }

        public int EnableWhenModelOpen()
        {
            try
            {
                IModelDoc2 doc = _swApp != null ? _swApp.ActiveDoc as IModelDoc2 : null;
                if (doc == null) return 0;
                int t = doc.GetType();
                return (t == (int)swDocumentTypes_e.swDocPART || t == (int)swDocumentTypes_e.swDocASSEMBLY) ? 1 : 0;
            }
            catch
            {
                return 0;
            }
        }

        // --- Registro COM automatico via RegAsm.exe /codebase ---

        [ComRegisterFunction]
        public static void RegisterFunction(Type t)
        {
            string guidStr = "{" + t.GUID.ToString().ToUpperInvariant() + "}";
            string hklmPath = @"SOFTWARE\SolidWorks\Addins\" + guidStr;

            using (RegistryKey key = Registry.LocalMachine.CreateSubKey(hklmPath))
            {
                if (key != null)
                {
                    key.SetValue(null, 1, RegistryValueKind.DWord);
                    key.SetValue("Title", AddinTitle, RegistryValueKind.String);
                    key.SetValue("Description", AddinDescription, RegistryValueKind.String);
                }
            }

            string hkcuPath = @"Software\SolidWorks\AddInsStartup\" + guidStr;
            using (RegistryKey key = Registry.CurrentUser.CreateSubKey(hkcuPath))
            {
                if (key != null)
                    key.SetValue(null, 1, RegistryValueKind.DWord);
            }
        }

        [ComUnregisterFunction]
        public static void UnregisterFunction(Type t)
        {
            string guidStr = "{" + t.GUID.ToString().ToUpperInvariant() + "}";
            try { Registry.LocalMachine.DeleteSubKeyTree(@"SOFTWARE\SolidWorks\Addins\" + guidStr, false); } catch { }
            try { Registry.CurrentUser.DeleteSubKeyTree(@"Software\SolidWorks\AddInsStartup\" + guidStr, false); } catch { }
        }
    }
}
