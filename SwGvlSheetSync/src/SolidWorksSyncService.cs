using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using SolidWorks.Interop.sldworks;
using SolidWorks.Interop.swconst;

namespace SwGvlSheetSync
{
    /// <summary>Snapshot do documento atualmente aberto no SOLIDWORKS e seu eventual vinculo salvo na peca/montagem.</summary>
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

        /// <summary>Arquivo de referencia usado para resolver caminhos relativos da planilha (a propria peca ou o .txt).</summary>
        public string ReferencePathForRelative
        {
            get
            {
                if (!string.IsNullOrWhiteSpace(FilePath)) return FilePath;
                if (!string.IsNullOrWhiteSpace(LinkedTxtPath)) return LinkedTxtPath;
                return "";
            }
        }
    }

    /// <summary>Agrupa todos os componentes de uma montagem que consomem o mesmo arquivo GVL (.txt) externo.</summary>
    public class LinkedTxtEntry
    {
        public string TxtPath { get; set; }
        public bool HasSpreadsheetLink { get; set; }
        public GvlLinkConfig LinkConfig { get; set; }
        public string ReferenceFileForSource { get; set; }
        public List<string> ComponentNames { get; set; }
        public List<IModelDoc2> ModelDocs { get; set; }

        public LinkedTxtEntry()
        {
            ComponentNames = new List<string>();
            ModelDocs = new List<IModelDoc2>();
        }
    }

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
    /// O vinculo com a planilha/aba e armazenado diretamente na Custom Property "_GVL_Sync"
    /// da propria Peca (.SLDPRT) ou Montagem (.SLDASM) — zero arquivos extras na pasta do projeto.
    /// </summary>
    public static class SolidWorksSyncService
    {
        public static SwLinearUnit GetActiveDocumentLinearUnit(ISldWorks swApp)
        {
            if (swApp == null) return SwLinearUnit.Millimeters;
            IModelDoc2 doc = swApp.ActiveDoc as IModelDoc2;
            return GetDocumentLinearUnit(doc);
        }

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

        /// <summary>Le o vinculo GVL salvo na propriedade personalizada "_GVL_Sync" do modelo SOLIDWORKS.</summary>
        public static GvlLinkConfig LoadLinkConfigFromModel(IModelDoc2 doc)
        {
            if (doc == null) return null;
            try
            {
                CustomPropertyManager cpm = doc.Extension.get_CustomPropertyManager("");
                if (cpm == null) return null;

                string valOut = "";
                string resolvedOut = "";
                bool wasResolved = false;
                bool linkToProp = false;
                cpm.Get6(GvlLinkConfig.CustomPropertyName, false, out valOut, out resolvedOut, out wasResolved, out linkToProp);

                if (string.IsNullOrWhiteSpace(valOut))
                    return null;

                return GvlLinkConfig.FromJson(valOut);
            }
            catch
            {
                return null;
            }
        }

        /// <summary>Grava o vinculo GVL na propriedade personalizada "_GVL_Sync" do modelo SOLIDWORKS e marca documento como modificado.</summary>
        public static void SaveLinkConfigToModel(IModelDoc2 doc, GvlLinkConfig cfg)
        {
            if (doc == null || cfg == null) return;
            CustomPropertyManager cpm = doc.Extension.get_CustomPropertyManager("");
            if (cpm == null)
                throw new InvalidOperationException("Nao foi possivel acessar as Propriedades Personalizadas do documento.");

            cpm.Add3(
                GvlLinkConfig.CustomPropertyName,
                (int)swCustomInfoType_e.swCustomInfoText,
                cfg.ToJson(),
                (int)swCustomPropertyAddOption_e.swCustomPropertyDeleteAndAdd);

            // Marca o documento com '*' para o usuario lembrar de salvar a peca/montagem (Ctrl+S)
            doc.SetSaveFlag();
        }

        /// <summary>
        /// Repara automaticamente caminhos de .txt quebrados quando a pasta do projeto foi renomeada ou movida
        /// (o SOLIDWORKS salva EquationMgr.FilePath como caminho absoluto, ficando desatualizado ao renomear pastas).
        /// </summary>
        private static string ResolveTxtPathForModel(IModelDoc2 doc, string rawTxtPath)
        {
            string fp = (rawTxtPath ?? "").Trim();
            if (string.IsNullOrEmpty(fp)) return "";

            string fullTxt = fp;
            try { fullTxt = Path.GetFullPath(fp); } catch { }

            // Se o arquivo .txt ja existe exatamente onde o SOLIDWORKS aponta, mantem intacto
            if (File.Exists(fullTxt))
                return fullTxt;

            string modelPath = doc != null ? (doc.GetPathName() ?? "") : "";
            string modelDir = !string.IsNullOrWhiteSpace(modelPath) ? (Path.GetDirectoryName(modelPath) ?? "") : "";
            string fileName = Path.GetFileName(fullTxt);

            if (!string.IsNullOrEmpty(modelDir) && Directory.Exists(modelDir) && !string.IsNullOrEmpty(fileName))
            {
                // 1. Verifica se o .txt foi movido junto com a peca para a mesma pasta
                string inModelDir = Path.Combine(modelDir, fileName);
                if (File.Exists(inModelDir))
                    return inModelDir;

                // 2. Verifica se o .txt compartilhado esta na pasta pai da pasta atual da peca
                DirectoryInfo parentInfo = Directory.GetParent(modelDir);
                if (parentInfo != null && parentInfo.Exists)
                {
                    string inParentDir = Path.Combine(parentInfo.FullName, fileName);
                    if (File.Exists(inParentDir))
                        return inParentDir;
                }

                // 3. Se a pasta antiga do .txt nem existe mais, redireciona automaticamente para a pasta atual da peca
                string oldDir = Path.GetDirectoryName(fullTxt) ?? "";
                if (string.IsNullOrEmpty(oldDir) || !Directory.Exists(oldDir))
                    return inModelDir;
            }

            return fullTxt;
        }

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
                    string fp = ResolveTxtPathForModel(doc, eqMgr.FilePath);
                    info.LinkedTxtPath = fp;
                    info.IsLinkedToTxt = eqMgr.LinkToFile && !string.IsNullOrEmpty(info.LinkedTxtPath);
                }

                info.ExistingLinkConfig = LoadLinkConfigFromModel(doc);
            }

            return info;
        }

        /// <summary>
        /// Fluxo completo de vinculacao: exporta a aba escolhida para .txt, grava o vinculo dentro
        /// da propria Peca/Montagem (_GVL_Sync), conecta o .txt no Equation Manager e dispara Rebuild.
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

            // 2. Grava o vinculo diretamente na Custom Property da propria peca/montagem (sem criar .json em disco)
            string refPath = !string.IsNullOrWhiteSpace(doc.GetPathName()) ? doc.GetPathName() : fullTxtPath;
            var cfg = new GvlLinkConfig
            {
                Version = 1,
                SourcePath = GvlLinkConfig.MakeRelativeIfPossible(sourcePathOrUrl, refPath),
                SheetName = sheetName,
                Columns = mapping ?? new GvlColumnMapping(),
                EncodingMode = string.IsNullOrEmpty(encodingMode) ? "UTF8BOM" : encodingMode
            };
            SaveLinkConfigToModel(doc, cfg);

            // 3. Injeta/atualiza todas as variaveis no Equation Manager, vincula o .txt e reconstroi
            SyncEquationsIntoModel(doc, fullTxtPath, exp.GeneratedLines, exp.Warnings);
            doc.ForceRebuild3(false);

            return exp;
        }

        /// <summary>
        /// Sincroniza as linhas do .txt diretamente no IEquationMgr do SOLIDWORKS:
        /// - UpdateValuesFromExternalEquationFile() sozinho NAO importa variaveis novas em pecas vazias ou editadas.
        /// - Este metodo desvincula temporariamente, atualiza variaveis globais existentes (preservando cotas de esboco),
        ///   insere quaisquer variaveis novas via Add2 e reestabelece o vinculo externo com o .txt.
        /// </summary>
        private static void SyncEquationsIntoModel(IModelDoc2 doc, string fullTxtPath, List<string> generatedLines, List<string> warnings)
        {
            IEquationMgr eqMgr = doc.GetEquationMgr();
            if (eqMgr == null)
                throw new InvalidOperationException("Nao foi possivel acessar o Equation Manager do documento.");

            // Desvincula temporariamente para liberar edicao/adicao via API
            try { eqMgr.LinkToFile = false; } catch { }
            try { eqMgr.AutomaticSolveOrder = true; } catch { }

            // Mapeia variaveis globais ja existentes no modelo (sem mexer em equacoes de dimensoes D1@Sketch1)
            var existingByName = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            int existingCount = eqMgr.GetCount();
            for (int i = 0; i < existingCount; i++)
            {
                bool isGlobal = false;
                try { isGlobal = eqMgr.get_GlobalVariable(i); } catch { }
                if (!isGlobal) continue;

                string eqText = eqMgr.get_Equation(i) ?? "";
                string varName = ExtractVariableNameFromEquation(eqText);
                if (!string.IsNullOrEmpty(varName) && !existingByName.ContainsKey(varName))
                    existingByName[varName] = i;
            }

            // Atualiza variaveis existentes e adiciona as novas
            if (generatedLines != null)
            {
                foreach (string line in generatedLines)
                {
                    if (string.IsNullOrWhiteSpace(line)) continue;
                    string varName = ExtractVariableNameFromEquation(line);
                    if (string.IsNullOrEmpty(varName)) continue;

                    int existingIdx;
                    if (existingByName.TryGetValue(varName, out existingIdx))
                    {
                        eqMgr.set_Equation(existingIdx, line);
                    }
                    else
                    {
                        int addedIdx = eqMgr.Add2(-1, line, false);
                        if (addedIdx < 0)
                        {
                            // Fallback caso algum comentario tenha caractere rejeitado pelo Add2
                            int commentPos = line.IndexOf('\'');
                            if (commentPos > 0)
                                addedIdx = eqMgr.Add2(-1, line.Substring(0, commentPos).Trim(), false);
                        }

                        if (addedIdx >= 0)
                            existingByName[varName] = addedIdx;
                        else if (warnings != null)
                            warnings.Add("SOLIDWORKS rejeitou a equacao: " + line);
                    }
                }
            }

            // Reestabelece o vinculo com o .txt externo e avalia tudo
            eqMgr.FilePath = fullTxtPath;
            eqMgr.LinkToFile = true;
            eqMgr.UpdateValuesFromExternalEquationFile();
            eqMgr.EvaluateAll();
            doc.SetSaveFlag();
        }

        private static string ExtractVariableNameFromEquation(string eqLine)
        {
            if (string.IsNullOrWhiteSpace(eqLine)) return "";
            int eqPos = eqLine.IndexOf('=');
            if (eqPos <= 0) return "";

            string lhs = eqLine.Substring(0, eqPos).Trim();
            if (lhs.StartsWith("\"") && lhs.EndsWith("\"") && lhs.Length >= 2)
                lhs = lhs.Substring(1, lhs.Length - 2).Trim();

            // Ignora dimensoes de esboco/recurso (ex: D1@Sketch1)
            if (lhs.Contains("@")) return "";
            return lhs;
        }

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

            // Percorre todos os componentes (pecas e submontagens)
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

            string modelPath = modelDoc.GetPathName() ?? "";
            string modelKey = !string.IsNullOrWhiteSpace(modelPath)
                ? modelPath
                : (modelDoc.GetTitle() ?? Guid.NewGuid().ToString());

            if (!seenModelKeys.Add(modelKey))
                return;

            scan.TotalUniqueModelsScanned++;

            IEquationMgr eqMgr = modelDoc.GetEquationMgr();
            if (eqMgr == null) return;

            string fp = (eqMgr.FilePath ?? "").Trim();
            if (string.IsNullOrEmpty(fp) || !eqMgr.LinkToFile)
                return;

            string fullTxt = ResolveTxtPathForModel(modelDoc, fp);

            GvlLinkConfig modelCfg = LoadLinkConfigFromModel(modelDoc);
            string refFile = !string.IsNullOrWhiteSpace(modelPath) ? modelPath : fullTxt;

            LinkedTxtEntry entry;
            if (!txtMap.TryGetValue(fullTxt, out entry))
            {
                entry = new LinkedTxtEntry
                {
                    TxtPath = fullTxt,
                    HasSpreadsheetLink = (modelCfg != null),
                    LinkConfig = modelCfg,
                    ReferenceFileForSource = refFile
                };
                txtMap[fullTxt] = entry;
            }
            else if (!entry.HasSpreadsheetLink && modelCfg != null)
            {
                // Se outra peca da montagem tambem usa o mesmo .txt e possui o vinculo salvo, aproveita-o
                entry.HasSpreadsheetLink = true;
                entry.LinkConfig = modelCfg;
                entry.ReferenceFileForSource = refFile;
            }

            string displayName = !string.IsNullOrEmpty(modelPath)
                ? Path.GetFileName(modelPath)
                : modelDoc.GetTitle();

            entry.ComponentNames.Add(displayName);
            entry.ModelDocs.Add(modelDoc);
        }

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

            string rawTxtPath = (eqMgr.FilePath ?? "").Trim();
            if (string.IsNullOrEmpty(rawTxtPath) || !eqMgr.LinkToFile)
            {
                report.Warnings.Add("Esta peca nao possui nenhum arquivo GVL (.txt) externo vinculado.");
                return;
            }

            string txtPath = ResolveTxtPathForModel(partDoc, rawTxtPath);

            GvlLinkConfig cfg = LoadLinkConfigFromModel(partDoc);
            if (cfg == null)
            {
                report.Warnings.Add(string.Format(
                    "Esta peca usa '{0}', mas ainda nao tem planilha vinculada. Use 'Configurar GVL' para vincular.",
                    Path.GetFileName(txtPath)));
                return;
            }

            string refFile = !string.IsNullOrWhiteSpace(partDoc.GetPathName()) ? partDoc.GetPathName() : txtPath;
            string resolvedSource = cfg.ResolveSourcePath(refFile);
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

                SyncEquationsIntoModel(partDoc, txtPath, exp.GeneratedLines, exp.Warnings);
                partDoc.ForceRebuild3(false);

                report.UpdatedTxtCount = 1;
                report.UpdatedModelCount = 1;
                report.TotalVariablesExported = exp.VariableCount;
                report.LastEvaluatedRows = exp.EvaluatedRows;
                report.Messages.Add(string.Format("Atualizado: {0} ({1} var.) <- Aba '{2}'",
                    Path.GetFileName(txtPath), exp.VariableCount, cfg.SheetName));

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
                    "Nenhuma peca com planilha vinculada encontrada entre {0} modelo(s) da montagem.",
                    scan.TotalUniqueModelsScanned));
                return;
            }

            var updatedDocs = new HashSet<IModelDoc2>();

            foreach (LinkedTxtEntry entry in linkedWithSheet)
            {
                GvlLinkConfig cfg = entry.LinkConfig;
                string resolvedSource = cfg.ResolveSourcePath(entry.ReferenceFileForSource);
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

                    foreach (IModelDoc2 mDoc in entry.ModelDocs)
                    {
                        SyncEquationsIntoModel(mDoc, entry.TxtPath, exp.GeneratedLines, exp.Warnings);
                        updatedDocs.Add(mDoc);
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
