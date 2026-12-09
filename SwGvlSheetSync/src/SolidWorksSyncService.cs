using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swconst;

namespace SwGvlSheetSync
{
    /// <summary>Snapshot do documento atualmente aberto no SOLIDWORKS e seu eventual vinculo GVL.</summary>
    public class ActiveDocInfo
    {
        public bool HasDocument { get; set; }
        public int DocType { get; set; }
        public bool IsPart { get { return DocType == (int)swDocumentTypes_e.swDocPART; } }
        public bool IsAssembly { get { return DocType == (int)swDocumentTypes_e.swDocASSEMBLY; } }
        public string Title { get; set; }
        public string FilePath { get; set; }
        public string DirectoryPath { get; set; }
        public bool IsLinkedToTxt { get; set; }
        public string LinkedTxtPath { get; set; }
        public GvlLinkConfig ExistingLinkConfig { get; set; }
    }

    /// <summary>Agrupa todos os componentes de uma montagem que consomem o mesmo arquivo .txt externo.</summary>
    public class LinkedTxtEntry
    {
        public string TxtPath { get; set; }
        public bool HasSpreadsheetLink { get; set; }
        public GvlLinkConfig LinkConfig { get; set; }
        public List<string> ComponentNames { get; set; }
        public List<IModelDoc2> ModelDocs { get; set; }

        public LinkedTxtEntry()
        {
            ComponentNames = new List<string>();
            ModelDocs = new List<IModelDoc2>();
        }
    }

    /// <summary>Resultado da varredura de uma montagem aberta em busca de arquivos .txt vinculados.</summary>
    public class AssemblyScanResult
    {
        public string RootTitle { get; set; }
        public int TotalUniqueModelsScanned { get; set; }
        public int LightweightSkippedCount { get; set; }
        public List<LinkedTxtEntry> LinkedTxts { get; set; }

        public AssemblyScanResult()
        {
            LinkedTxts = new List<LinkedTxtEntry>();
        }
    }

    /// <summary>Relatorio final exibido no Log/UI apos atualizar uma Peca ou Montagem inteira.</summary>
    public class SyncReport
    {
        public bool Success { get; set; }
        public int UpdatedTxtCount { get; set; }
        public int UpdatedModelCount { get; set; }
        public int TotalVariablesExported { get; set; }
        public int LightweightSkippedCount { get; set; }
        public List<EvaluatedVariableRow> LastEvaluatedRows { get; set; }
        public List<string> Messages { get; set; }
        public List<string> Warnings { get; set; }
        public List<string> Errors { get; set; }

        public SyncReport()
        {
            LastEvaluatedRows = new List<EvaluatedVariableRow>();
            Messages = new List<string>();
            Warnings = new List<string>();
            Errors = new List<string>();
        }
    }

    /// <summary>
    /// Camada de integracao com a API COM do SOLIDWORKS 2025.
    /// Centraliza toda interacao com IModelDoc2, IAssemblyDoc, IComponent2 e IEquationMgr:
    /// - Leitura da unidade linear do documento ativo (mm, cm, m, in, ft, um)
    /// - Vinculacao automatica de um .txt no Equation Manager + Rebuild
    /// - Varredura recursiva de montagens deduplicando .txt compartilhados por varias pecas
    /// - Atualizacao em lote: reexporta .txt -> recarrega equacoes em cada peca -> reconstroi montagem
    /// </summary>
    public static class SolidWorksSyncService
    {
        public static SwLinearUnit GetActiveDocumentLinearUnit(ISldWorks swApp)
        {
            if (swApp == null) return SwLinearUnit.Millimeters;
            IModelDoc2 doc = swApp.ActiveDoc as IModelDoc2;
            return GetDocumentLinearUnit(doc);
        }

        /// <summary>Consulta a preferencia de unidade linear configurada no documento SOLIDWORKS.</summary>
        public static SwLinearUnit GetDocumentLinearUnit(IModelDoc2 doc)
        {
            if (doc == null) return SwLinearUnit.Millimeters;
            try
            {
                int u = doc.GetUserPreferenceIntegerValue((int)swUserPreferenceIntegerValue_e.swUnitsLinear);
                switch (u)
                {
                    case (int)swLengthUnit_e.swMM: return SwLinearUnit.Millimeters;
                    case (int)swLengthUnit_e.swCM: return SwLinearUnit.Centimeters;
                    case (int)swLengthUnit_e.swMETER: return SwLinearUnit.Meters;
                    case (int)swLengthUnit_e.swINCHES: return SwLinearUnit.Inches;
                    case (int)swLengthUnit_e.swFEET:
                    case (int)swLengthUnit_e.swFEETINCHES: return SwLinearUnit.Feet;
                    case (int)swLengthUnit_e.swMICRON: return SwLinearUnit.Microns;
                    default: return SwLinearUnit.Millimeters;
                }
            }
            catch
            {
                return SwLinearUnit.Millimeters;
            }
        }

        /// <summary>Coleta informacoes do documento ativo e carrega o .txt.gvl.json caso ja exista vinculo.</summary>
        public static ActiveDocInfo GetActiveDocumentInfo(ISldWorks swApp)
        {
            var info = new ActiveDocInfo();
            if (swApp == null) return info;

            IModelDoc2 doc = swApp.ActiveDoc as IModelDoc2;
            if (doc == null) return info;

            info.HasDocument = true;
            info.DocType = doc.GetType();
            info.Title = doc.GetTitle() ?? "";
            info.FilePath = doc.GetPathName() ?? "";
            info.DirectoryPath = !string.IsNullOrEmpty(info.FilePath)
                ? Path.GetDirectoryName(info.FilePath)
                : "";

            if (info.IsPart || info.IsAssembly)
            {
                IEquationMgr eqMgr = doc.GetEquationMgr();
                if (eqMgr != null)
                {
                    string fp = eqMgr.FilePath ?? "";
                    info.LinkedTxtPath = fp.Trim();
                    info.IsLinkedToTxt = eqMgr.LinkToFile && !string.IsNullOrEmpty(info.LinkedTxtPath);
                    if (!string.IsNullOrEmpty(info.LinkedTxtPath))
                    {
                        try { info.ExistingLinkConfig = GvlLinkConfig.LoadForTxt(info.LinkedTxtPath); }
                        catch { info.ExistingLinkConfig = null; }
                    }
                }
            }

            return info;
        }

        /// <summary>
        /// Fluxo completo de vinculacao: exporta a aba escolhida para .txt, grava o sidecar .txt.gvl.json,
        /// conecta o .txt no Equation Manager do documento ativo e dispara Rebuild.
        /// </summary>
        public static ExportResult ConfigureExportAndLinkActiveDoc(
            ISldWorks swApp,
            string sourcePathOrUrl,
            string sheetName,
            GvlColumnMapping mapping,
            string outputTxtPath,
            string encodingMode)
        {
            if (swApp == null) throw new InvalidOperationException("SOLIDWORKS nao conectado.");
            IModelDoc2 doc = swApp.ActiveDoc as IModelDoc2;
            if (doc == null) throw new InvalidOperationException("Nenhum documento aberto no SOLIDWORKS.");

            int docType = doc.GetType();
            if (docType != (int)swDocumentTypes_e.swDocPART && docType != (int)swDocumentTypes_e.swDocASSEMBLY)
                throw new InvalidOperationException("Abra uma Peca (.SLDPRT) ou Montagem (.SLDASM) para vincular variaveis globais.");

            string fullTxtPath = Path.GetFullPath(outputTxtPath);
            SwLinearUnit docUnit = GetDocumentLinearUnit(doc);

            // 1. Exporta a aba escolhida para .txt e avalia Evaluates to na unidade do documento
            ExportResult exp = SpreadsheetReader.ExportSheetToTxt(
                sourcePathOrUrl,
                sheetName,
                mapping,
                fullTxtPath,
                encodingMode,
                docUnit);

            // 2. Grava o arquivo de vinculo (.txt.gvl.json) ao lado do .txt
            var cfg = new GvlLinkConfig
            {
                Version = 1,
                SourcePath = GvlLinkConfig.MakeRelativeIfPossible(sourcePathOrUrl, fullTxtPath),
                SheetName = sheetName,
                Columns = mapping ?? new GvlColumnMapping(),
                EncodingMode = string.IsNullOrEmpty(encodingMode) ? "UTF8BOM" : encodingMode
            };
            cfg.SaveForTxt(fullTxtPath);

            // 3. Vincula no Equation Manager da peca/montagem ativa (ordem obrigatoria: FilePath -> LinkToFile -> Update -> Evaluate -> Rebuild)
            IEquationMgr eqMgr = doc.GetEquationMgr();
            if (eqMgr == null)
                throw new InvalidOperationException("Nao foi possivel acessar o Equation Manager do documento ativo.");

            eqMgr.FilePath = fullTxtPath;
            eqMgr.LinkToFile = true;
            eqMgr.UpdateValuesFromExternalEquationFile();
            eqMgr.EvaluateAll();
            doc.ForceRebuild3(false);

            return exp;
        }

        /// <summary>
        /// Varre a montagem ativa (incluindo a montagem raiz e todos os subcomponentes nao suprimidos)
        /// e agrupa os arquivos .txt externos encontrados, identificando quais possuem .gvl.json.
        /// </summary>
        public static AssemblyScanResult ScanActiveAssembly(ISldWorks swApp, bool resolveLightweight)
        {
            var scan = new AssemblyScanResult();
            if (swApp == null) return scan;

            IModelDoc2 rootDoc = swApp.ActiveDoc as IModelDoc2;
            if (rootDoc == null || rootDoc.GetType() != (int)swDocumentTypes_e.swDocASSEMBLY)
                return scan;

            scan.RootTitle = rootDoc.GetTitle() ?? "";
            IAssemblyDoc assyDoc = (IAssemblyDoc)rootDoc;

            if (resolveLightweight)
            {
                try { assyDoc.ResolveAllLightWeightComponents(false); }
                catch { }
            }

            var seenModelKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var txtMap = new Dictionary<string, LinkedTxtEntry>(StringComparer.OrdinalIgnoreCase);

            // Verifica a propria montagem raiz
            InspectModelForTxt(rootDoc, seenModelKeys, txtMap, scan);

            // GetComponents(false) retorna todos os niveis da arvore (pecas e submontagens)
            object[] comps = assyDoc.GetComponents(false) as object[];
            if (comps != null)
            {
                foreach (object item in comps)
                {
                    IComponent2 comp = item as IComponent2;
                    if (comp == null) continue;

                    int supp = comp.GetSuppression2();
                    if (supp == (int)swComponentSuppressionState_e.swComponentSuppressed)
                        continue;

                    if (supp == (int)swComponentSuppressionState_e.swComponentLightweight ||
                        supp == (int)swComponentSuppressionState_e.swComponentFullyLightweight)
                    {
                        scan.LightweightSkippedCount++;
                        continue;
                    }

                    IModelDoc2 compDoc = comp.GetModelDoc2() as IModelDoc2;
                    if (compDoc == null) continue;

                    InspectModelForTxt(compDoc, seenModelKeys, txtMap, scan);
                }
            }

            scan.LinkedTxts = txtMap.Values
                .OrderByDescending(e => e.HasSpreadsheetLink)
                .ThenBy(e => Path.GetFileName(e.TxtPath), StringComparer.OrdinalIgnoreCase)
                .ToList();

            return scan;
        }

        private static void InspectModelForTxt(
            IModelDoc2 modelDoc,
            HashSet<string> seenModelKeys,
            Dictionary<string, LinkedTxtEntry> txtMap,
            AssemblyScanResult scan)
        {
            if (modelDoc == null) return;
            int docType = modelDoc.GetType();
            if (docType != (int)swDocumentTypes_e.swDocPART && docType != (int)swDocumentTypes_e.swDocASSEMBLY)
                return;

            string modelKey = modelDoc.GetPathName();
            if (string.IsNullOrWhiteSpace(modelKey))
                modelKey = modelDoc.GetTitle() ?? Guid.NewGuid().ToString();

            if (!seenModelKeys.Add(modelKey))
                return;

            scan.TotalUniqueModelsScanned++;

            IEquationMgr eqMgr = modelDoc.GetEquationMgr();
            if (eqMgr == null) return;

            string fp = (eqMgr.FilePath ?? "").Trim();
            if (string.IsNullOrEmpty(fp) || !eqMgr.LinkToFile)
                return;

            string fullTxt = fp;
            try { fullTxt = Path.GetFullPath(fp); } catch { }

            LinkedTxtEntry entry;
            if (!txtMap.TryGetValue(fullTxt, out entry))
            {
                GvlLinkConfig cfg = null;
                try { cfg = GvlLinkConfig.LoadForTxt(fullTxt); } catch { }

                entry = new LinkedTxtEntry
                {
                    TxtPath = fullTxt,
                    HasSpreadsheetLink = (cfg != null),
                    LinkConfig = cfg
                };
                txtMap[fullTxt] = entry;
            }

            string displayName = !string.IsNullOrEmpty(modelDoc.GetPathName())
                ? Path.GetFileName(modelDoc.GetPathName())
                : modelDoc.GetTitle();

            entry.ComponentNames.Add(displayName);
            entry.ModelDocs.Add(modelDoc);
        }

        /// <summary>Ponto de entrada do botao "Atualizar GVL": detecta automaticamente se e Peca ou Montagem.</summary>
        public static SyncReport UpdateActiveDocumentOrAssembly(ISldWorks swApp, bool resolveLightweight)
        {
            var report = new SyncReport();
            if (swApp == null)
            {
                report.Errors.Add("SOLIDWORKS nao conectado.");
                return report;
            }

            IModelDoc2 activeDoc = swApp.ActiveDoc as IModelDoc2;
            if (activeDoc == null)
            {
                report.Errors.Add("Nenhum documento aberto no SOLIDWORKS.");
                return report;
            }

            int docType = activeDoc.GetType();
            if (docType == (int)swDocumentTypes_e.swDocPART)
            {
                UpdateSinglePart(activeDoc, report);
                report.Success = report.Errors.Count == 0;
                return report;
            }

            if (docType == (int)swDocumentTypes_e.swDocASSEMBLY)
            {
                UpdateFullAssembly(swApp, activeDoc, resolveLightweight, report);
                report.Success = report.Errors.Count == 0;
                return report;
            }

            report.Errors.Add("Documento ativo nao e Peca (.SLDPRT) nem Montagem (.SLDASM).");
            return report;
        }

        private static void UpdateSinglePart(IModelDoc2 partDoc, SyncReport report)
        {
            IEquationMgr eqMgr = partDoc.GetEquationMgr();
            if (eqMgr == null)
            {
                report.Errors.Add("Nao foi possivel acessar o Equation Manager da peca.");
                return;
            }

            string txtPath = (eqMgr.FilePath ?? "").Trim();
            if (string.IsNullOrEmpty(txtPath) || !eqMgr.LinkToFile)
            {
                report.Warnings.Add("Esta peca nao possui nenhum arquivo .txt externo vinculado. Use o painel abaixo para configurar uma planilha.");
                return;
            }

            GvlLinkConfig cfg = GvlLinkConfig.LoadForTxt(txtPath);
            if (cfg == null)
            {
                report.Warnings.Add(string.Format(
                    "O arquivo '{0}' nao possui vinculo de planilha (.gvl.json). Configure a planilha no painel para habilita-lo.",
                    Path.GetFileName(txtPath)));
                return;
            }

            string resolvedSource = cfg.ResolveSourcePath(txtPath);
            SwLinearUnit docUnit = GetDocumentLinearUnit(partDoc);
            try
            {
                ExportResult exp = SpreadsheetReader.ExportSheetToTxt(
                    resolvedSource,
                    cfg.SheetName,
                    cfg.Columns,
                    txtPath,
                    cfg.EncodingMode,
                    docUnit);

                cfg.SaveForTxt(txtPath);

                eqMgr.UpdateValuesFromExternalEquationFile();
                eqMgr.EvaluateAll();
                partDoc.ForceRebuild3(false);

                report.UpdatedTxtCount = 1;
                report.UpdatedModelCount = 1;
                report.TotalVariablesExported = exp.VariableCount;
                report.LastEvaluatedRows = exp.EvaluatedRows;
                report.Messages.Add(string.Format("Atualizado: {0} ({1} var.) <- Aba '{2}'{3}",
                    Path.GetFileName(txtPath),
                    exp.VariableCount,
                    cfg.SheetName,
                    exp.EvaluatesToWrittenToSheet ? " [Evaluates to gravado na .xlsx]" : ""));

                foreach (string w in exp.Warnings) report.Warnings.Add(w);
            }
            catch (Exception ex)
            {
                report.Errors.Add(string.Format("Erro ao atualizar '{0}': {1}", Path.GetFileName(txtPath), ex.Message));
            }
        }

        private static void UpdateFullAssembly(ISldWorks swApp, IModelDoc2 assyRootDoc, bool resolveLightweight, SyncReport report)
        {
            AssemblyScanResult scan = ScanActiveAssembly(swApp, resolveLightweight);
            report.LightweightSkippedCount = scan.LightweightSkippedCount;

            if (scan.LightweightSkippedCount > 0)
            {
                report.Warnings.Add(string.Format(
                    "{0} componente(s) leve(s) (Lightweight) ignorado(s). Marque 'Resolver pecas leves' para inclui-los.",
                    scan.LightweightSkippedCount));
            }

            var linkedWithSheet = scan.LinkedTxts.Where(t => t.HasSpreadsheetLink).ToList();
            if (linkedWithSheet.Count == 0)
            {
                report.Warnings.Add(string.Format(
                    "Nenhum .txt com vinculo de planilha encontrado entre {0} modelo(s) da montagem.",
                    scan.TotalUniqueModelsScanned));
                return;
            }

            var updatedDocs = new HashSet<IModelDoc2>();

            // Atualiza cada .txt unico uma unica vez e propaga para todos os componentes que o consomem
            foreach (LinkedTxtEntry entry in linkedWithSheet)
            {
                GvlLinkConfig cfg = entry.LinkConfig;
                string resolvedSource = cfg.ResolveSourcePath(entry.TxtPath);
                SwLinearUnit targetUnit = entry.ModelDocs.Count > 0
                    ? GetDocumentLinearUnit(entry.ModelDocs[0])
                    : GetDocumentLinearUnit(assyRootDoc);
                try
                {
                    ExportResult exp = SpreadsheetReader.ExportSheetToTxt(
                        resolvedSource,
                        cfg.SheetName,
                        cfg.Columns,
                        entry.TxtPath,
                        cfg.EncodingMode,
                        targetUnit);

                    cfg.SaveForTxt(entry.TxtPath);

                    foreach (IModelDoc2 mDoc in entry.ModelDocs)
                    {
                        IEquationMgr eqMgr = mDoc.GetEquationMgr();
                        if (eqMgr != null)
                        {
                            eqMgr.UpdateValuesFromExternalEquationFile();
                            eqMgr.EvaluateAll();
                            updatedDocs.Add(mDoc);
                        }
                    }

                    report.UpdatedTxtCount++;
                    report.TotalVariablesExported += exp.VariableCount;
                    report.LastEvaluatedRows = exp.EvaluatedRows;
                    report.Messages.Add(string.Format("{0} ({1} var.) <- '{2}' [Pecas: {3}]",
                        Path.GetFileName(entry.TxtPath),
                        exp.VariableCount,
                        cfg.SheetName,
                        string.Join(", ", entry.ComponentNames)));

                    foreach (string w in exp.Warnings) report.Warnings.Add(w);
                }
                catch (Exception ex)
                {
                    report.Errors.Add(string.Format("Erro em '{0}' (aba '{1}'): {2}",
                        Path.GetFileName(entry.TxtPath), cfg.SheetName, ex.Message));
                }
            }

            // Reconstroi primeiro os filhos afetados e por ultimo a montagem raiz para propagar posicionamentos
            foreach (IModelDoc2 mDoc in updatedDocs)
            {
                if (!object.ReferenceEquals(mDoc, assyRootDoc))
                {
                    try { mDoc.ForceRebuild3(false); } catch { }
                }
            }

            try { assyRootDoc.ForceRebuild3(false); } catch { }
            report.UpdatedModelCount = updatedDocs.Count;
        }
    }
}
