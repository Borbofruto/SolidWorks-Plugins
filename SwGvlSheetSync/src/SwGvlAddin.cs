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
    /// Ciclo de vida no SOLIDWORKS:
    /// 1. Registro COM: RegAsm.exe /codebase executa RegisterFunction() criando as chaves de registro
    ///    em HKLM\SOFTWARE\SolidWorks\Addins\{GUID} e HKCU\Software\SolidWorks\AddInsStartup\{GUID}.
    /// 2. Inicializacao: SOLIDWORKS instancia esta classe via COM e chama ConnectToSW(ThisSW, Cookie).
    /// 3. UI criada: Task Pane lateral ("GVL Planilha") + Aba/Toolbar no CommandManager ("GVL Planilha").
    /// 4. Eventos: escuta troca de documento ativo para atualizar o painel automaticamente.
    /// 5. Encerramento: DisconnectFromSW() libera eventos, CommandGroup e Task Pane com seguranca.
    /// </summary>
    [Guid("7F3D9B2A-4C61-4E8B-9A15-2D8F6E01C450")]
    [ComVisible(true)]
    public class SwGvlAddin : ISwAddin
    {
        private const string AddinTitle = "GVL Planilha Sync";
        private const string AddinDescription = "Sincroniza variaveis globais (GVL) entre planilhas (.xlsx/.ods/.gsheet) e arquivos .txt do SOLIDWORKS";

        // IDs unicos do CommandManager (nao altere se quiser manter atalhos salvos pelo usuario)
        private const int MainCmdGroupId = 19450;
        private const int CmdIdUpdate = 19451;
        private const int CmdIdOpenPane = 19452;

        private ISldWorks _swApp;
        private SldWorks _swAppEvents;
        private int _addinCookie;
        private ICommandManager _cmdMgr;
        private ITaskpaneView _taskpaneView;
        private GvlTaskPaneControl _taskpaneControl;

        /// <summary>Chamado automaticamente pelo SOLIDWORKS ao carregar o Add-in.</summary>
        public bool ConnectToSW(object ThisSW, int Cookie)
        {
            try
            {
                _swApp = (ISldWorks)ThisSW;
                _addinCookie = Cookie;

                // Informa ao SOLIDWORKS que os callbacks de botoes (CmdUpdateGvl, CmdOpenTaskPane, etc.) estao nesta instancia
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

        /// <summary>Chamado pelo SOLIDWORKS ao desmarcar o Add-in ou fechar o aplicativo.</summary>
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

        /// <summary>Cria o painel lateral (Task Pane) com icones multi-DPI e hospeda o controle WinForms via HWND 64-bit.</summary>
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

        /// <summary>Registra o menu, toolbar e aba "GVL Planilha" no CommandManager para Pecas e Montagens.</summary>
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
                "Atualiza os arquivos .txt vinculados de uma peca ou de todas as pecas da montagem",
                "Atualizar GVL",
                0,
                "CmdUpdateGvl",
                "EnableWhenModelOpen",
                CmdIdUpdate,
                menuToolbarOption);

            int idxPane = cmdGroup.AddCommandItem2(
                "Configurar Planilha",
                -1,
                "Abre o painel lateral GVL Planilha para vincular ou trocar planilha/aba",
                "Configurar GVL",
                1,
                "CmdOpenTaskPane",
                "",
                CmdIdOpenPane,
                menuToolbarOption);

            cmdGroup.HasToolbar = true;
            cmdGroup.HasMenu = true;
            cmdGroup.Activate();

            // Recria a aba de forma limpa para evitar botoes duplicados entre reinicializacoes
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
                    int[] cmdIDs = new[] { cmdGroup.get_CommandID(idxUpdate), cmdGroup.get_CommandID(idxPane) };
                    int[] textTypes = new[]
                    {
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

        // --- Callbacks publicos invocados diretamente pelos botoes do CommandManager / Menu ---

        public void CmdUpdateGvl()
        {
            try
            {
                if (_taskpaneControl != null)
                {
                    _taskpaneControl.RefreshFromActiveDocument();
                    _taskpaneControl.ExecuteSyncNow();
                }
            }
            catch { }
        }

        public void CmdOpenTaskPane()
        {
            try
            {
                if (_taskpaneView != null)
                    _taskpaneView.ShowView();
                if (_taskpaneControl != null)
                    _taskpaneControl.RefreshFromActiveDocument();
            }
            catch { }
        }

        /// <summary>Habilita o botao "Atualizar GVL" apenas quando ha uma Peca ou Montagem aberta.</summary>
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

        // --- Registro COM executado automaticamente pelo RegAsm.exe /codebase ---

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
