using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web.Script.Serialization;
using System.Xml;

namespace SwGvlSheetSync
{
    /// <summary>Linha bruta extraida de uma planilha, indexada pelo numero da linha (1-based) e coluna (0-based).</summary>
    internal class SheetRowData
    {
        public int RowNumber { get; set; }
        public Dictionary<int, string> Cells { get; set; }

        public SheetRowData(int rowNumber)
        {
            RowNumber = rowNumber;
            Cells = new Dictionary<int, string>();
        }
    }

    /// <summary>Representacao em memoria de uma pasta de trabalho (.xlsx, .ods ou Google Sheets exportado).</summary>
    internal class ParsedWorkbook
    {
        public List<string> SheetOrder { get; set; }
        public Dictionary<string, List<SheetRowData>> Sheets { get; set; }

        public ParsedWorkbook()
        {
            SheetOrder = new List<string>();
            Sheets = new Dictionary<string, List<SheetRowData>>(StringComparer.OrdinalIgnoreCase);
        }
    }

    /// <summary>
    /// Motor universal de leitura e escrita de planilhas sem dependencias externas (zero NuGet/Excel COM).
    ///
    /// Formatos suportados:
    /// - .xlsx / .xlsm (ONLYOFFICE, Excel, Google Drive local): lido via OpenXML (ZipArchive + XmlDocument)
    /// - .ods (ONLYOFFICE, LibreOffice Calc): lido via OpenDocument (content.xml)
    /// - .gsheet (atalho local do Google Drive for Desktop) e URLs https://docs.google.com/spreadsheets/d/...
    ///
    /// Detalhe critico de engenharia:
    /// - Arquivos locais sao abertos com FileShare.ReadWrite e copiados rapidamente para MemoryStream,
    ///   permitindo ler a planilha enquanto ONLYOFFICE ou Excel ainda estao com o arquivo aberto.
    /// - O arquivo .txt gerado segue estritamente as regras do SOLIDWORKS Equations:
    ///   codificacao UTF-8 com BOM, quebras de linha CRLF e sem linha vazia sobrando no final.
    /// </summary>
    public static class SpreadsheetReader
    {
        // Aliases normalizados (sem acento, minusculos, espacos colapsados) para deteccao automatica dos cabecalhos.
        // Para adicionar um novo apelido padrao no futuro, basta inclui-lo na lista correspondente.
        private static readonly string[] DefaultNameAliases = new[]
        {
            "variavel", "nome", "name", "var", "gvl", "global variable", "nome variavel", "nome da variavel", "variavel global"
        };

        private static readonly string[] DefaultValueAliases = new[]
        {
            "valor equacao", "value equation", "valor", "value", "equacao", "equation", "expressao",
            "valor sw", "valor expressao", "valor expressao sw", "valor ou expressao", "valor ou equacao", "formula", "formula sw"
        };

        private static readonly string[] DefaultUnitAliases = new[]
        {
            "unidade", "unidades", "unid", "un"
        };

        private static readonly string[] DefaultCommentAliases = new[]
        {
            "comentario", "comentarios", "comment", "comments", "comentario sw", "descricao", "obs", "observacao", "observacoes"
        };

        private static readonly string[] DefaultEvaluatesToAliases = new[]
        {
            "evaluates to", "avalia para", "avaliado", "avaliacao", "resultado"
        };

        private static readonly string[] DefaultActiveAliases = new[]
        {
            "ativo", "exportar", "usar", "habilitado", "incluir"
        };

        // Valores reconhecidos como "desativado" quando o usuario opta por ter uma coluna Ativo/Exportar.
        private static readonly HashSet<string> InactiveFlags = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "nao", "n", "0", "false", "inativo", "ignorar", "off", "desativado"
        };

        private static readonly HashSet<string> IgnoredUnits = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "", "-", "--", "n/a", "na", "adim", "adimensional", "nenhuma", "sem unidade"
        };

        private static readonly Regex PlainNumberRegex = new Regex(
            @"^[+-]?(\d+([.,]\d+)?|[.,]\d+)([eE][+-]?\d+)?$",
            RegexOptions.Compiled);

        private static readonly Regex ColLettersRegex = new Regex(@"^([A-Za-z]+)", RegexOptions.Compiled);
        private static readonly Regex GoogleSheetIdRegex = new Regex(@"/spreadsheets/d/([a-zA-Z0-9-_]+)", RegexOptions.Compiled);
        private static readonly Regex GoogleOpenIdRegex = new Regex(@"[?&]id=([a-zA-Z0-9-_]+)", RegexOptions.Compiled);

        /// <summary>
        /// Normaliza um texto removendo acentos, pontuacao, espacos extras e convertendo para minusculas.
        /// Usado para comparar nomes de cabecalhos de forma resiliente (ex: "  VARIÁVEL  " == "variavel").
        /// </summary>
        public static string NormalizeText(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return "";
            string formD = text.Normalize(NormalizationForm.FormD);
            var sb = new StringBuilder(formD.Length);
            foreach (char ch in formD)
            {
                if (CharUnicodeInfo.GetUnicodeCategory(ch) != UnicodeCategory.NonSpacingMark)
                    sb.Append(ch);
            }
            string noAccents = sb.ToString().Normalize(NormalizationForm.FormC).ToLowerInvariant();
            return Regex.Replace(noAccents, @"[^a-z0-9]+", " ").Trim();
        }

        /// <summary>Lista os nomes de todas as abas visiveis da planilha.</summary>
        public static List<string> GetSheetNames(string sourcePathOrUrl)
        {
            var wb = LoadWorkbook(sourcePathOrUrl);
            return new List<string>(wb.SheetOrder);
        }

        /// <summary>
        /// Cria uma planilha .xlsx minimalista no padrao nativo do SOLIDWORKS Equations:
        /// Variavel | Valor / Equacao | Evaluates to (visualmente somente leitura) | Comentario.
        /// Sem travar a planilha com protecao, permitindo adicionar quantas colunas extras o usuario quiser.
        /// </summary>
        public static void CreateMinimalXlsx(string filePath, string initialSheetName)
        {
            if (string.IsNullOrWhiteSpace(filePath))
                throw new ArgumentException("Caminho da nova planilha nao informado.");

            // Limpa caracteres proibidos pelo Excel/ONLYOFFICE em nomes de abas (limite de 31 caracteres)
            string sheetName = string.IsNullOrWhiteSpace(initialSheetName) ? "GVL" : initialSheetName.Trim();
            foreach (char bad in new[] { '\\', '/', '?', '*', '[', ']', ':' })
                sheetName = sheetName.Replace(bad, '_');
            if (sheetName.Length > 31)
                sheetName = sheetName.Substring(0, 31);
            if (string.IsNullOrWhiteSpace(sheetName))
                sheetName = "GVL";

            string escSheetName = System.Security.SecurityElement.Escape(sheetName);

            string contentTypesXml =
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
                "<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>" +
                "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" +
                "</Types>";

            string rootRelsXml =
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                "</Relationships>";

            string workbookXml =
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                "<sheets><sheet name=\"" + escSheetName + "\" sheetId=\"1\" r:id=\"rId1\"/></sheets>" +
                "</workbook>";

            string workbookRelsXml =
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>" +
                "</Relationships>";

            // s=0: padrao | s=1: cabecalho negrito | s=2: cabecalho Evaluates to | s=3: celula Evaluates to (fundo cinza suave)
            string stylesXml =
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                "<fonts count=\"4\">" +
                "<font><sz val=\"11\"/><name val=\"Calibri\"/></font>" +
                "<font><b/><sz val=\"11\"/><name val=\"Calibri\"/></font>" +
                "<font><b/><sz val=\"11\"/><color rgb=\"FF475569\"/><name val=\"Calibri\"/></font>" +
                "<font><sz val=\"10.5\"/><color rgb=\"FF475569\"/><name val=\"Consolas\"/></font>" +
                "</fonts>" +
                "<fills count=\"3\">" +
                "<fill><patternFill patternType=\"none\"/></fill>" +
                "<fill><patternFill patternType=\"gray125\"/></fill>" +
                "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFF1F5F9\"/></patternFill></fill>" +
                "</fills>" +
                "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>" +
                "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
                "<cellXfs count=\"4\">" +
                "<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>" +
                "<xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"0\" xfId=\"0\" applyFont=\"1\"/>" +
                "<xf numFmtId=\"0\" fontId=\"2\" fillId=\"2\" borderId=\"0\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\"/>" +
                "<xf numFmtId=\"0\" fontId=\"3\" fillId=\"2\" borderId=\"0\" xfId=\"0\" applyFont=\"1\" applyFill=\"1\"/>" +
                "</cellXfs>" +
                "</styleSheet>";

            string sheet1Xml =
                "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                "<cols>" +
                "<col min=\"1\" max=\"1\" width=\"24\" customWidth=\"1\"/>" +
                "<col min=\"2\" max=\"2\" width=\"30\" customWidth=\"1\"/>" +
                "<col min=\"3\" max=\"3\" width=\"18\" style=\"3\" customWidth=\"1\"/>" +
                "<col min=\"4\" max=\"4\" width=\"34\" customWidth=\"1\"/>" +
                "</cols>" +
                "<sheetData><row r=\"1\">" +
                "<c r=\"A1\" s=\"1\" t=\"inlineStr\"><is><t>Vari\u00E1vel</t></is></c>" +
                "<c r=\"B1\" s=\"1\" t=\"inlineStr\"><is><t>Valor / Equa\u00E7\u00E3o</t></is></c>" +
                "<c r=\"C1\" s=\"2\" t=\"inlineStr\"><is><t>Evaluates to</t></is></c>" +
                "<c r=\"D1\" s=\"1\" t=\"inlineStr\"><is><t>Coment\u00E1rio</t></is></c>" +
                "</row></sheetData></worksheet>";

            string dir = Path.GetDirectoryName(filePath);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                Directory.CreateDirectory(dir);

            var utf8NoBom = new UTF8Encoding(false);
            using (var fs = new FileStream(filePath, FileMode.Create, FileAccess.ReadWrite))
            using (var zip = new ZipArchive(fs, ZipArchiveMode.Create, false))
            {
                WriteZipTextEntry(zip, "[Content_Types].xml", contentTypesXml, utf8NoBom);
                WriteZipTextEntry(zip, "_rels/.rels", rootRelsXml, utf8NoBom);
                WriteZipTextEntry(zip, "xl/workbook.xml", workbookXml, utf8NoBom);
                WriteZipTextEntry(zip, "xl/_rels/workbook.xml.rels", workbookRelsXml, utf8NoBom);
                WriteZipTextEntry(zip, "xl/styles.xml", stylesXml, utf8NoBom);
                WriteZipTextEntry(zip, "xl/worksheets/sheet1.xml", sheet1Xml, utf8NoBom);
            }
        }

        private static void WriteZipTextEntry(ZipArchive zip, string entryName, string content, Encoding enc)
        {
            var entry = zip.CreateEntry(entryName, CompressionLevel.Optimal);
            using (var s = entry.Open())
            {
                byte[] bytes = enc.GetBytes(content);
                s.Write(bytes, 0, bytes.Length);
            }
        }

        /// <summary>Inspeciona os cabecalhos de uma aba para verificar se as 3 colunas principais foram encontradas.</summary>
        public static HeaderInspectionResult InspectSheetHeaders(string sourcePathOrUrl, string sheetName, GvlColumnMapping preferredMapping)
        {
            var wb = LoadWorkbook(sourcePathOrUrl);
            List<SheetRowData> rows = GetSheetRowsOrThrow(wb, sheetName);
            return InspectRows(rows, preferredMapping);
        }

        /// <summary>Calcula uma previa completa (Evaluates to) de uma aba sem gravar arquivos em disco.</summary>
        public static List<EvaluatedVariableRow> PreviewSheetEvaluation(
            string sourcePathOrUrl,
            string sheetName,
            GvlColumnMapping mapping,
            SwLinearUnit targetUnit)
        {
            var wb = LoadWorkbook(sourcePathOrUrl);
            List<SheetRowData> rows = GetSheetRowsOrThrow(wb, sheetName);
            var inspection = InspectRows(rows, mapping);
            if (!inspection.FoundName || !inspection.FoundValue)
                return new List<EvaluatedVariableRow>();

            List<string> lines;
            List<string> warnings;
            List<EvaluatedVariableRow> evalRows;
            ExtractAndEvaluateRows(rows, inspection, sheetName, targetUnit, out lines, out warnings, out evalRows);
            return evalRows;
        }

        /// <summary>Exporta uma aba para .txt usando milimetros como unidade padrao de avaliacao.</summary>
        public static ExportResult ExportSheetToTxt(
            string sourcePathOrUrl,
            string sheetName,
            GvlColumnMapping mapping,
            string outputTxtPath,
            string encodingMode)
        {
            return ExportSheetToTxt(sourcePathOrUrl, sheetName, mapping, outputTxtPath, encodingMode, SwLinearUnit.Millimeters);
        }

        /// <summary>
        /// Exporta uma aba especifica para .txt no formato SOLIDWORKS Global Variables,
        /// avalia todas as equacoes em 'targetUnit' e, caso a .xlsx local possua a coluna 'Evaluates to'
        /// e nao esteja travada pelo editor, grava os resultados avaliados de volta na planilha.
        /// </summary>
        public static ExportResult ExportSheetToTxt(
            string sourcePathOrUrl,
            string sheetName,
            GvlColumnMapping mapping,
            string outputTxtPath,
            string encodingMode,
            SwLinearUnit targetUnit)
        {
            if (string.IsNullOrWhiteSpace(outputTxtPath))
                throw new ArgumentException("Caminho do arquivo .txt de saida nao informado.");

            var wb = LoadWorkbook(sourcePathOrUrl);
            List<SheetRowData> rows = GetSheetRowsOrThrow(wb, sheetName);
            var inspection = InspectRows(rows, mapping);

            if (!inspection.FoundName || !inspection.FoundValue)
            {
                var missing = new List<string>();
                if (!inspection.FoundName) missing.Add("Variavel");
                if (!inspection.FoundValue) missing.Add("Valor / Equacao");
                throw new InvalidOperationException(
                    string.Format("Na aba '{0}', nao foi possivel localizar a(s) coluna(s): {1}. Cabecalhos encontrados: {2}",
                        sheetName,
                        string.Join(", ", missing),
                        inspection.AvailableHeaders.Count > 0 ? string.Join(" | ", inspection.AvailableHeaders) : "(nenhum)"));
            }

            List<string> lines;
            List<string> warnings;
            List<EvaluatedVariableRow> evalRows;
            ExtractAndEvaluateRows(rows, inspection, sheetName, targetUnit, out lines, out warnings, out evalRows);

            string outDir = Path.GetDirectoryName(outputTxtPath);
            if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                Directory.CreateDirectory(outDir);

            // SOLIDWORKS exige quebras CRLF sem linha vazia extra no fim e UTF-8 com BOM (ou ANSI)
            string content = string.Join("\r\n", lines);
            Encoding enc = string.Equals(encodingMode, "ANSI", StringComparison.OrdinalIgnoreCase)
                ? Encoding.Default
                : new UTF8Encoding(true);

            File.WriteAllText(outputTxtPath, content, enc);

            // Write-back opcional e seguro da coluna 'Evaluates to' na .xlsx local quando nao estiver travada
            bool wroteEvalToSheet = false;
            if (!string.IsNullOrEmpty(inspection.MatchedEvaluatesToHeader) &&
                evalRows.Count > 0 &&
                !sourcePathOrUrl.StartsWith("http://", StringComparison.OrdinalIgnoreCase) &&
                !sourcePathOrUrl.StartsWith("https://", StringComparison.OrdinalIgnoreCase) &&
                string.Equals(Path.GetExtension(sourcePathOrUrl), ".xlsx", StringComparison.OrdinalIgnoreCase))
            {
                SheetRowData headerRow = rows.First(r => r.RowNumber == inspection.HeaderRowNumber);
                int evalColIdx = FindColumnIndex(headerRow, inspection.MatchedEvaluatesToHeader);
                if (evalColIdx >= 0)
                {
                    var rowValues = new Dictionary<int, string>();
                    foreach (var er in evalRows)
                        rowValues[er.RowNumber] = er.EvaluatesTo ?? "";

                    wroteEvalToSheet = TryWriteEvaluatesToInXlsx(sourcePathOrUrl, sheetName, evalColIdx, rowValues);
                }
            }

            return new ExportResult
            {
                TxtPath = outputTxtPath,
                SheetName = sheetName,
                SourcePath = sourcePathOrUrl,
                VariableCount = lines.Count,
                EvaluatesToWrittenToSheet = wroteEvalToSheet,
                EvaluatedRows = evalRows,
                Warnings = warnings
            };
        }

        private static void ExtractAndEvaluateRows(
            List<SheetRowData> rows,
            HeaderInspectionResult inspection,
            string sheetName,
            SwLinearUnit targetUnit,
            out List<string> lines,
            out List<string> warnings,
            out List<EvaluatedVariableRow> evalRows)
        {
            SheetRowData headerRow = rows.First(r => r.RowNumber == inspection.HeaderRowNumber);
            int headerArrayIdx = rows.IndexOf(headerRow);

            int nameColIdx = FindColumnIndex(headerRow, inspection.MatchedNameHeader);
            int valueColIdx = FindColumnIndex(headerRow, inspection.MatchedValueHeader);
            int unitColIdx = FindColumnIndex(headerRow, inspection.MatchedUnitHeader);
            int commentColIdx = FindColumnIndex(headerRow, inspection.MatchedCommentHeader);
            int activeColIdx = FindColumnIndex(headerRow, inspection.MatchedActiveHeader);

            lines = new List<string>();
            warnings = new List<string>();
            evalRows = new List<EvaluatedVariableRow>();
            var seenVars = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

            for (int i = headerArrayIdx + 1; i < rows.Count; i++)
            {
                var row = rows[i];
                string rawName = GetCell(row, nameColIdx);
                if (string.IsNullOrWhiteSpace(rawName))
                    continue;

                if (activeColIdx >= 0)
                {
                    string activeVal = NormalizeText(GetCell(row, activeColIdx));
                    if (!string.IsNullOrEmpty(activeVal) && InactiveFlags.Contains(activeVal))
                        continue;
                }

                string rawVal = GetCell(row, valueColIdx);
                string rawUnit = unitColIdx >= 0 ? GetCell(row, unitColIdx) : "";
                string rawComment = commentColIdx >= 0 ? GetCell(row, commentColIdx) : "";

                string cleanVarName;
                string cleanExpr;
                string cleanComment;
                string formatted = FormatSolidWorksLine(rawName, rawVal, rawUnit, rawComment, out cleanVarName, out cleanExpr, out cleanComment);
                if (formatted == null)
                    continue;

                int prevRow;
                if (seenVars.TryGetValue(cleanVarName, out prevRow))
                {
                    warnings.Add(string.Format("Aba '{0}': variavel '{1}' duplicada nas linhas {2} e {3}.",
                        sheetName, cleanVarName, prevRow, row.RowNumber));
                }
                else
                {
                    seenVars[cleanVarName] = row.RowNumber;
                }

                lines.Add(formatted);
                evalRows.Add(new EvaluatedVariableRow
                {
                    RowNumber = row.RowNumber,
                    VarName = cleanVarName,
                    RawExpression = cleanExpr,
                    Comment = cleanComment
                });
            }

            SolidWorksExpressionEvaluator.EvaluateAll(evalRows, targetUnit);
        }

        private static string IndexToColLetters(int colIndex0Based)
        {
            int n = colIndex0Based + 1;
            string res = "";
            while (n > 0)
            {
                int rem = (n - 1) % 26;
                res = (char)('A' + rem) + res;
                n = (n - 1) / 26;
            }
            return res;
        }

        /// <summary>
        /// Atualiza apenas as celulas da coluna 'Evaluates to' no XML da aba dentro da .xlsx,
        /// preservando intactas todas as demais abas, colunas, formulas e formatacoes do usuario.
        /// Se o arquivo estiver aberto/bloqueado por ONLYOFFICE ou Excel, retorna false silenciosamente.
        /// </summary>
        private static bool TryWriteEvaluatesToInXlsx(
            string xlsxPath,
            string sheetName,
            int evalColIdx,
            Dictionary<int, string> rowValues)
        {
            try
            {
                using (var fs = new FileStream(xlsxPath, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                using (var zip = new ZipArchive(fs, ZipArchiveMode.Update, false))
                {
                    var wbDoc = LoadXmlFromZip(zip, "xl/workbook.xml");
                    var relsDoc = LoadXmlFromZip(zip, "xl/_rels/workbook.xml.rels");
                    if (wbDoc == null || relsDoc == null) return false;

                    var relMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                    foreach (XmlNode node in relsDoc.DocumentElement.ChildNodes)
                    {
                        var el = node as XmlElement;
                        if (el == null || el.LocalName != "Relationship") continue;
                        string target = el.GetAttribute("Target").Replace('\\', '/');
                        if (target.StartsWith("/")) target = target.TrimStart('/');
                        else if (!target.StartsWith("xl/", StringComparison.OrdinalIgnoreCase)) target = "xl/" + target;
                        relMap[el.GetAttribute("Id")] = target;
                    }

                    var wbNs = new XmlNamespaceManager(wbDoc.NameTable);
                    wbNs.AddNamespace("d", wbDoc.DocumentElement.NamespaceURI);
                    wbNs.AddNamespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");

                    string targetSheetPath = null;
                    string targetNorm = NormalizeText(sheetName);
                    var sheetNodes = wbDoc.SelectNodes("//d:sheets/d:sheet", wbNs);
                    if (sheetNodes != null)
                    {
                        foreach (XmlElement sh in sheetNodes)
                        {
                            string nm = sh.GetAttribute("name");
                            if (string.Equals(nm, sheetName, StringComparison.OrdinalIgnoreCase) || NormalizeText(nm) == targetNorm)
                            {
                                string rId = sh.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
                                relMap.TryGetValue(rId, out targetSheetPath);
                                break;
                            }
                        }
                    }

                    if (string.IsNullOrEmpty(targetSheetPath)) return false;

                    var sheetDoc = LoadXmlFromZip(zip, targetSheetPath);
                    if (sheetDoc == null || sheetDoc.DocumentElement == null) return false;

                    string mainNs = sheetDoc.DocumentElement.NamespaceURI;
                    var shNs = new XmlNamespaceManager(sheetDoc.NameTable);
                    shNs.AddNamespace("d", mainNs);

                    string evalColLet = IndexToColLetters(evalColIdx);
                    var rowNodes = sheetDoc.SelectNodes("//d:sheetData/d:row", shNs);
                    if (rowNodes == null) return false;

                    foreach (XmlElement rowEl in rowNodes)
                    {
                        int rNum;
                        if (!int.TryParse(rowEl.GetAttribute("r"), out rNum)) continue;
                        string evalText;
                        if (!rowValues.TryGetValue(rNum, out evalText)) continue;

                        string cellRef = evalColLet + rNum;
                        XmlElement existingCell = null;
                        XmlElement insertBeforeCell = null;

                        foreach (XmlNode child in rowEl.ChildNodes)
                        {
                            var cEl = child as XmlElement;
                            if (cEl == null || cEl.LocalName != "c") continue;
                            int idx = ColRefToIndex(cEl.GetAttribute("r"));
                            if (idx == evalColIdx)
                            {
                                existingCell = cEl;
                                break;
                            }
                            if (idx > evalColIdx && insertBeforeCell == null)
                                insertBeforeCell = cEl;
                        }

                        if (existingCell == null)
                        {
                            existingCell = sheetDoc.CreateElement("c", mainNs);
                            existingCell.SetAttribute("r", cellRef);
                            if (insertBeforeCell != null)
                                rowEl.InsertBefore(existingCell, insertBeforeCell);
                            else
                                rowEl.AppendChild(existingCell);
                        }

                        // Preserva o estilo 's' da celula e grava o resultado como inlineStr (sem alterar sharedStrings.xml)
                        string prevStyle = existingCell.GetAttribute("s");
                        existingCell.RemoveAllAttributes();
                        existingCell.SetAttribute("r", cellRef);
                        if (!string.IsNullOrEmpty(prevStyle))
                            existingCell.SetAttribute("s", prevStyle);
                        existingCell.SetAttribute("t", "inlineStr");
                        existingCell.RemoveAll();
                        XmlElement isEl = sheetDoc.CreateElement("is", mainNs);
                        XmlElement tEl = sheetDoc.CreateElement("t", mainNs);
                        tEl.InnerText = evalText ?? "";
                        isEl.AppendChild(tEl);
                        existingCell.AppendChild(isEl);
                    }

                    ZipArchiveEntry oldEntry = zip.Entries.FirstOrDefault(
                        e => string.Equals(e.FullName.Replace('\\', '/'), targetSheetPath, StringComparison.OrdinalIgnoreCase));
                    if (oldEntry != null) oldEntry.Delete();

                    ZipArchiveEntry newEntry = zip.CreateEntry(targetSheetPath, CompressionLevel.Optimal);
                    using (var outStream = newEntry.Open())
                    using (var sw = new StreamWriter(outStream, new UTF8Encoding(false)))
                    {
                        sheetDoc.Save(sw);
                    }
                }
                return true;
            }
            catch
            {
                return false;
            }
        }

        private static string GetCell(SheetRowData row, int colIdx)
        {
            if (colIdx < 0) return "";
            string val;
            return row.Cells.TryGetValue(colIdx, out val) ? val : "";
        }

        private static int FindColumnIndex(SheetRowData headerRow, string matchedHeader)
        {
            if (string.IsNullOrWhiteSpace(matchedHeader)) return -1;
            string targetNorm = NormalizeText(matchedHeader);
            foreach (var kv in headerRow.Cells.OrderBy(k => k.Key))
            {
                if (NormalizeText(kv.Value) == targetNorm)
                    return kv.Key;
            }
            return -1;
        }

        /// <summary>
        /// Varre ate as primeiras 50 linhas preenchidas buscando a linha de cabecalho com melhor pontuacao.
        /// Se nenhum cabecalho padrao bater, seleciona a linha com mais colunas para alimentar os seletores da UI.
        /// </summary>
        private static HeaderInspectionResult InspectRows(List<SheetRowData> rows, GvlColumnMapping preferred)
        {
            var result = new HeaderInspectionResult();
            if (rows == null || rows.Count == 0)
                return result;

            string prefName = preferred != null ? NormalizeText(preferred.NameColumn) : "";
            string prefVal = preferred != null ? NormalizeText(preferred.ValueColumn) : "";
            string prefUnit = preferred != null ? NormalizeText(preferred.UnitColumn) : "";
            string prefComment = preferred != null ? NormalizeText(preferred.CommentColumn) : "";
            string prefEval = preferred != null ? NormalizeText(preferred.EvaluatesToColumn) : "";
            string prefActive = preferred != null ? NormalizeText(preferred.ActiveColumn) : "";

            int scanLimit = Math.Min(rows.Count, 50);
            int bestScore = -1;
            int bestRowIdx = 0;

            for (int i = 0; i < scanLimit; i++)
            {
                var r = rows[i];
                int score = 0;
                bool hasName = false;
                bool hasVal = false;
                bool hasComment = false;
                bool hasUnit = false;

                foreach (var kv in r.Cells)
                {
                    string h = NormalizeText(kv.Value);
                    if (string.IsNullOrEmpty(h)) continue;

                    if (!hasName && MatchesColumn(h, prefName, DefaultNameAliases, true))
                    {
                        hasName = true;
                        score += 10;
                    }
                    else if (!hasVal && MatchesColumn(h, prefVal, DefaultValueAliases, true))
                    {
                        hasVal = true;
                        score += 10;
                    }
                    else if (!hasComment && MatchesColumn(h, prefComment, DefaultCommentAliases, false))
                    {
                        hasComment = true;
                        score += 4;
                    }
                    else if (!hasUnit && MatchesColumn(h, prefUnit, DefaultUnitAliases, false))
                    {
                        hasUnit = true;
                        score += 3;
                    }
                }

                if (score > bestScore)
                {
                    bestScore = score;
                    bestRowIdx = i;
                }
                if (hasName && hasVal && hasComment)
                {
                    bestRowIdx = i;
                    break;
                }
            }

            if (bestScore <= 0)
            {
                int maxCols = 0;
                for (int i = 0; i < Math.Min(rows.Count, 15); i++)
                {
                    if (rows[i].Cells.Count > maxCols)
                    {
                        maxCols = rows[i].Cells.Count;
                        bestRowIdx = i;
                    }
                }
            }

            SheetRowData chosen = rows[bestRowIdx];
            result.HeaderRowFound = bestScore > 0;
            result.HeaderRowNumber = chosen.RowNumber;

            var orderedCells = chosen.Cells.OrderBy(k => k.Key).ToList();
            foreach (var kv in orderedCells)
            {
                string raw = kv.Value.Trim();
                if (!string.IsNullOrEmpty(raw) && !result.AvailableHeaders.Contains(raw))
                    result.AvailableHeaders.Add(raw);
            }

            result.MatchedEvaluatesToHeader = ResolveHeader(orderedCells, prefEval, DefaultEvaluatesToAliases, false);
            result.MatchedNameHeader = ResolveHeader(orderedCells, prefName, DefaultNameAliases, true);
            result.MatchedValueHeader = ResolveHeader(orderedCells, prefVal, DefaultValueAliases, true);
            result.MatchedCommentHeader = ResolveHeader(orderedCells, prefComment, DefaultCommentAliases, false);
            result.MatchedUnitHeader = ResolveHeader(orderedCells, prefUnit, DefaultUnitAliases, false);
            result.MatchedActiveHeader = ResolveHeader(orderedCells, prefActive, DefaultActiveAliases, false);

            // Impede que a mesma coluna ocupe dois papeis distintos
            if (!string.IsNullOrEmpty(result.MatchedValueHeader) &&
                NormalizeText(result.MatchedValueHeader) == NormalizeText(result.MatchedNameHeader))
                result.MatchedValueHeader = "";

            if (!string.IsNullOrEmpty(result.MatchedCommentHeader) &&
                (NormalizeText(result.MatchedCommentHeader) == NormalizeText(result.MatchedNameHeader) ||
                 NormalizeText(result.MatchedCommentHeader) == NormalizeText(result.MatchedValueHeader)))
                result.MatchedCommentHeader = "";

            return result;
        }

        private static string ResolveHeader(
            List<KeyValuePair<int, string>> orderedCells,
            string preferredNorm,
            string[] defaultAliases,
            bool allowPrefixMatch)
        {
            if (!string.IsNullOrEmpty(preferredNorm))
            {
                foreach (var kv in orderedCells)
                {
                    if (NormalizeText(kv.Value) == preferredNorm)
                        return kv.Value.Trim();
                }
                return "";
            }

            foreach (var kv in orderedCells)
            {
                string h = NormalizeText(kv.Value);
                if (MatchesColumn(h, "", defaultAliases, allowPrefixMatch))
                    return kv.Value.Trim();
            }
            return "";
        }

        private static bool MatchesColumn(string normalizedHeader, string preferredNorm, string[] aliases, bool allowPrefix)
        {
            if (string.IsNullOrEmpty(normalizedHeader)) return false;
            if (!string.IsNullOrEmpty(preferredNorm))
                return normalizedHeader == preferredNorm;

            foreach (string alias in aliases)
            {
                if (normalizedHeader == alias)
                    return true;
                if (allowPrefix && alias.Length >= 4 && normalizedHeader.StartsWith(alias + " ", StringComparison.Ordinal))
                    return true;
            }
            return false;
        }

        /// <summary>
        /// Monta uma linha valida para o .txt do SOLIDWORKS: "[variavel]" = [valor/equacao] '[comentario].
        /// Converte aspas tipograficas curvas, remove '=' duplicado no inicio, normaliza virgula decimal em numeros
        /// e elimina quebras de linha internas nos comentarios.
        /// </summary>
        private static string FormatSolidWorksLine(
            string rawName,
            string rawValue,
            string rawUnit,
            string rawComment,
            out string cleanVarName,
            out string cleanExpr,
            out string cleanComment)
        {
            cleanVarName = "";
            cleanExpr = "";
            cleanComment = "";

            string varName = (rawName ?? "").Replace('\u201C', '"').Replace('\u201D', '"').Trim();
            if (varName.StartsWith("\"") && varName.EndsWith("\"") && varName.Length >= 2)
                varName = varName.Substring(1, varName.Length - 2).Trim();

            if (string.IsNullOrWhiteSpace(varName))
                return null;

            string val = (rawValue ?? "").Replace('\u201C', '"').Replace('\u201D', '"').Trim();
            if (val.StartsWith("="))
                val = val.Substring(1).Trim();

            if (string.IsNullOrWhiteSpace(val))
                return null;

            bool isPlainNumber = false;
            if (PlainNumberRegex.IsMatch(val))
            {
                val = val.Replace(',', '.');
                isPlainNumber = true;
            }

            string unit = (rawUnit ?? "").Trim();
            string unitOut = "";
            if (!IgnoredUnits.Contains(unit) && isPlainNumber)
                unitOut = unit;

            string commentOut = "";
            if (!string.IsNullOrWhiteSpace(rawComment))
            {
                string cClean = Regex.Replace(rawComment, @"[\r\n\t]+", " ").Trim();
                if (cClean.StartsWith("'"))
                    cClean = cClean.Substring(1).Trim();
                if (!string.IsNullOrWhiteSpace(cClean))
                {
                    cleanComment = cClean;
                    commentOut = " '" + cClean;
                }
            }

            cleanVarName = varName;
            cleanExpr = val + unitOut;
            return string.Format("\"{0}\" = {1}{2}", varName, cleanExpr, commentOut);
        }

        private static List<SheetRowData> GetSheetRowsOrThrow(ParsedWorkbook wb, string sheetName)
        {
            if (string.IsNullOrWhiteSpace(sheetName))
                throw new InvalidOperationException("Nenhuma aba selecionada.");

            List<SheetRowData> rows;
            if (wb.Sheets.TryGetValue(sheetName.Trim(), out rows))
                return rows;

            string targetNorm = NormalizeText(sheetName);
            foreach (var kv in wb.Sheets)
            {
                if (NormalizeText(kv.Key) == targetNorm)
                    return kv.Value;
            }

            throw new InvalidOperationException(
                string.Format("Aba '{0}' nao encontrada na planilha. Abas disponiveis: {1}",
                    sheetName, string.Join(", ", wb.SheetOrder)));
        }

        /// <summary>Despacha o carregamento conforme o tipo de origem (URL Google Sheets, .gsheet, .ods ou .xlsx).</summary>
        private static ParsedWorkbook LoadWorkbook(string sourcePathOrUrl)
        {
            if (string.IsNullOrWhiteSpace(sourcePathOrUrl))
                throw new ArgumentException("Caminho ou link da planilha nao informado.");

            string src = sourcePathOrUrl.Trim();

            if (src.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                src.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
            {
                string docId = ExtractGoogleDocId(src);
                if (string.IsNullOrEmpty(docId))
                    throw new InvalidOperationException("Nao foi possivel extrair o ID do Google Sheets a partir da URL informada.");

                using (var ms = DownloadGoogleSheetAsXlsx(docId))
                    return ParseXlsxStream(ms);
            }

            if (!File.Exists(src))
                throw new FileNotFoundException("Arquivo de planilha nao encontrado: " + src, src);

            string ext = Path.GetExtension(src).ToLowerInvariant();

            if (ext == ".gsheet")
            {
                string docId = ReadGoogleDocIdFromGsheetFile(src);
                if (string.IsNullOrEmpty(docId))
                    throw new InvalidOperationException("Nao foi possivel ler o doc_id dentro do arquivo .gsheet: " + src);

                using (var ms = DownloadGoogleSheetAsXlsx(docId))
                    return ParseXlsxStream(ms);
            }

            using (var ms = ReadFileUnlockedToMemory(src))
            {
                if (ext == ".ods")
                    return ParseOdsStream(ms);
                if (ext == ".xlsx" || ext == ".xlsm")
                    return ParseXlsxStream(ms);

                throw new NotSupportedException(
                    "Formato nao suportado: '" + ext + "'. Use .xlsx, .xlsm, .ods, .gsheet ou link do Google Sheets.");
            }
        }

        private static string ExtractGoogleDocId(string url)
        {
            var m = GoogleSheetIdRegex.Match(url);
            if (m.Success) return m.Groups[1].Value;
            m = GoogleOpenIdRegex.Match(url);
            if (m.Success) return m.Groups[1].Value;
            return "";
        }

        private static string ReadGoogleDocIdFromGsheetFile(string gsheetPath)
        {
            string text = File.ReadAllText(gsheetPath, Encoding.UTF8);
            var ser = new JavaScriptSerializer();
            var dict = ser.Deserialize<Dictionary<string, object>>(text);
            if (dict != null)
            {
                object docIdObj;
                if (dict.TryGetValue("doc_id", out docIdObj) && docIdObj != null)
                    return docIdObj.ToString().Trim();

                object urlObj;
                if (dict.TryGetValue("url", out urlObj) && urlObj != null)
                    return ExtractGoogleDocId(urlObj.ToString());
            }
            return "";
        }

        private static MemoryStream DownloadGoogleSheetAsXlsx(string docId)
        {
            ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
            string exportUrl = string.Format("https://docs.google.com/spreadsheets/d/{0}/export?format=xlsx", docId);

            using (var handler = new HttpClientHandler { AllowAutoRedirect = true })
            using (var client = new HttpClient(handler))
            {
                client.Timeout = TimeSpan.FromSeconds(25);
                client.DefaultRequestHeaders.UserAgent.ParseAdd("SwGvlSheetSync/1.0");
                var resp = client.GetAsync(exportUrl).GetAwaiter().GetResult();

                if (!resp.IsSuccessStatusCode)
                {
                    throw new InvalidOperationException(
                        string.Format("Falha ao baixar planilha do Google Sheets (HTTP {0}). Verifique se a planilha esta compartilhada para leitura ou salve como .xlsx local.",
                            (int)resp.StatusCode));
                }

                byte[] data = resp.Content.ReadAsByteArrayAsync().GetAwaiter().GetResult();
                // Verifica assinatura ZIP ("PK"): se retornou HTML de login, orienta o usuario
                if (data.Length < 4 || data[0] != 0x50 || data[1] != 0x4B)
                {
                    throw new InvalidOperationException(
                        "O Google Sheets exigiu login. Compartilhe como 'Qualquer pessoa com o link (Leitor)' ou salve como .xlsx local no Google Drive.");
                }

                return new MemoryStream(data, false);
            }
        }

        /// <summary>Le o arquivo em modo compartilhado (ReadWrite) com retentativas rapidas para conviver com salvamentos simultaneos do ONLYOFFICE.</summary>
        private static MemoryStream ReadFileUnlockedToMemory(string path)
        {
            const int maxRetries = 6;
            for (int attempt = 1; ; attempt++)
            {
                try
                {
                    using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                    {
                        var ms = new MemoryStream();
                        fs.CopyTo(ms);
                        ms.Position = 0;
                        return ms;
                    }
                }
                catch
                {
                    if (attempt >= maxRetries) throw;
                    Thread.Sleep(200);
                }
            }
        }

        private static XmlDocument LoadXmlFromZip(ZipArchive zip, string entryPath)
        {
            string norm = entryPath.TrimStart('/').Replace('\\', '/');
            ZipArchiveEntry entry = zip.Entries.FirstOrDefault(
                e => string.Equals(e.FullName.Replace('\\', '/'), norm, StringComparison.OrdinalIgnoreCase));
            if (entry == null) return null;

            using (var stream = entry.Open())
            using (var reader = new StreamReader(stream, Encoding.UTF8, true))
            {
                var doc = new XmlDocument { PreserveWhitespace = true };
                doc.LoadXml(reader.ReadToEnd());
                return doc;
            }
        }

        private static int ColRefToIndex(string cellRef)
        {
            if (string.IsNullOrEmpty(cellRef)) return -1;
            var m = ColLettersRegex.Match(cellRef);
            if (!m.Success) return -1;
            string letters = m.Groups[1].Value.ToUpperInvariant();
            int idx = 0;
            foreach (char ch in letters)
                idx = (idx * 26) + (ch - 'A' + 1);
            return idx - 1;
        }

        private static ParsedWorkbook ParseXlsxStream(Stream stream)
        {
            var wb = new ParsedWorkbook();
            using (var zip = new ZipArchive(stream, ZipArchiveMode.Read, true))
            {
                var sharedStrings = new List<string>();
                var ssDoc = LoadXmlFromZip(zip, "xl/sharedStrings.xml");
                if (ssDoc != null && ssDoc.DocumentElement != null)
                {
                    var ssNs = new XmlNamespaceManager(ssDoc.NameTable);
                    ssNs.AddNamespace("d", ssDoc.DocumentElement.NamespaceURI);
                    var siNodes = ssDoc.SelectNodes("//d:sst/d:si", ssNs);
                    if (siNodes != null)
                    {
                        foreach (XmlNode si in siNodes)
                        {
                            var tNodes = si.SelectNodes("./d:t | ./d:r/d:t", ssNs);
                            var sb = new StringBuilder();
                            if (tNodes != null)
                            {
                                foreach (XmlNode tn in tNodes) sb.Append(tn.InnerText);
                            }
                            sharedStrings.Add(sb.ToString());
                        }
                    }
                }

                var relsDoc = LoadXmlFromZip(zip, "xl/_rels/workbook.xml.rels");
                if (relsDoc == null || relsDoc.DocumentElement == null)
                    throw new InvalidOperationException("Arquivo .xlsx invalido: xl/_rels/workbook.xml.rels ausente.");

                var relMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                foreach (XmlNode node in relsDoc.DocumentElement.ChildNodes)
                {
                    var el = node as XmlElement;
                    if (el == null || el.LocalName != "Relationship") continue;
                    string id = el.GetAttribute("Id");
                    string target = el.GetAttribute("Target").Replace('\\', '/');
                    if (target.StartsWith("/"))
                        target = target.TrimStart('/');
                    else if (!target.StartsWith("xl/", StringComparison.OrdinalIgnoreCase))
                        target = "xl/" + target;
                    relMap[id] = target;
                }

                var wbDoc = LoadXmlFromZip(zip, "xl/workbook.xml");
                if (wbDoc == null || wbDoc.DocumentElement == null)
                    throw new InvalidOperationException("Arquivo .xlsx invalido: xl/workbook.xml ausente.");

                var wbNs = new XmlNamespaceManager(wbDoc.NameTable);
                wbNs.AddNamespace("d", wbDoc.DocumentElement.NamespaceURI);
                wbNs.AddNamespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");

                var sheetNodes = wbDoc.SelectNodes("//d:sheets/d:sheet", wbNs);
                if (sheetNodes == null) return wb;

                foreach (XmlElement sheetEl in sheetNodes)
                {
                    string sheetName = sheetEl.GetAttribute("name");
                    string state = sheetEl.GetAttribute("state");
                    if (string.Equals(state, "hidden", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(state, "veryHidden", StringComparison.OrdinalIgnoreCase))
                        continue;

                    string rId = sheetEl.GetAttribute("id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships");
                    string targetPath;
                    if (!relMap.TryGetValue(rId, out targetPath)) continue;

                    var sheetDoc = LoadXmlFromZip(zip, targetPath);
                    if (sheetDoc == null || sheetDoc.DocumentElement == null) continue;

                    var rows = ParseXlsxSheetXml(sheetDoc, sharedStrings);
                    wb.SheetOrder.Add(sheetName);
                    wb.Sheets[sheetName] = rows;
                }
            }
            return wb;
        }

        private static List<SheetRowData> ParseXlsxSheetXml(XmlDocument sheetDoc, List<string> sharedStrings)
        {
            var parsedRows = new List<SheetRowData>();
            var shNs = new XmlNamespaceManager(sheetDoc.NameTable);
            shNs.AddNamespace("d", sheetDoc.DocumentElement.NamespaceURI);

            var rowNodes = sheetDoc.SelectNodes("//d:sheetData/d:row", shNs);
            if (rowNodes == null) return parsedRows;

            foreach (XmlElement rowEl in rowNodes)
            {
                int rowNum;
                if (!int.TryParse(rowEl.GetAttribute("r"), out rowNum))
                    rowNum = parsedRows.Count + 1;

                var rowData = new SheetRowData(rowNum);
                int lastColIdx = -1;

                foreach (XmlNode child in rowEl.ChildNodes)
                {
                    var cEl = child as XmlElement;
                    if (cEl == null || cEl.LocalName != "c") continue;

                    int colIdx = ColRefToIndex(cEl.GetAttribute("r"));
                    if (colIdx < 0) colIdx = lastColIdx + 1;
                    lastColIdx = colIdx;

                    string cType = cEl.GetAttribute("t");
                    XmlNode vNode = cEl.SelectSingleNode("./d:v", shNs);
                    XmlNode fNode = cEl.SelectSingleNode("./d:f", shNs);

                    string cellText = "";
                    switch (cType)
                    {
                        case "s":
                            int ssIdx;
                            if (vNode != null && int.TryParse(vNode.InnerText, out ssIdx) && ssIdx >= 0 && ssIdx < sharedStrings.Count)
                                cellText = sharedStrings[ssIdx];
                            break;
                        case "inlineStr":
                            var tNodes = cEl.SelectNodes("./d:is/d:t | ./d:is/d:r/d:t", shNs);
                            var sb = new StringBuilder();
                            if (tNodes != null)
                            {
                                foreach (XmlNode tn in tNodes) sb.Append(tn.InnerText);
                            }
                            cellText = sb.ToString();
                            break;
                        case "str":
                            // Resultado texto ja calculado por formula dinamica da planilha (ex: CONCAT, IF, PROCV)
                            if (vNode != null) cellText = vNode.InnerText;
                            break;
                        case "b":
                            if (vNode != null) cellText = vNode.InnerText == "1" ? "TRUE" : "FALSE";
                            break;
                        case "e":
                            // Fallback inteligente: se o usuario digitou ="Largura"/2 sem apostrofo no ONLYOFFICE,
                            // o editor marca erro (#VALUE!) mas preserva o texto original dentro de <f>.
                            if (fNode != null && !string.IsNullOrWhiteSpace(fNode.InnerText))
                                cellText = fNode.InnerText.Trim();
                            else if (vNode != null)
                                cellText = vNode.InnerText;
                            break;
                        default:
                            if (vNode != null && !string.IsNullOrWhiteSpace(vNode.InnerText))
                            {
                                string rawNum = vNode.InnerText.Trim();
                                double numVal;
                                // Formata com G15 para eliminar ruido IEEE-754 (ex: 12.300000000000001 -> 12.3)
                                if (double.TryParse(rawNum, NumberStyles.Float, CultureInfo.InvariantCulture, out numVal))
                                    cellText = numVal.ToString("G15", CultureInfo.InvariantCulture);
                                else
                                    cellText = rawNum;
                            }
                            break;
                    }

                    if (!string.IsNullOrWhiteSpace(cellText))
                        rowData.Cells[colIdx] = cellText;
                }

                if (rowData.Cells.Count > 0)
                    parsedRows.Add(rowData);
            }

            return parsedRows;
        }

        private static ParsedWorkbook ParseOdsStream(Stream stream)
        {
            var wb = new ParsedWorkbook();
            using (var zip = new ZipArchive(stream, ZipArchiveMode.Read, true))
            {
                var contentDoc = LoadXmlFromZip(zip, "content.xml");
                if (contentDoc == null || contentDoc.DocumentElement == null)
                    throw new InvalidOperationException("Arquivo .ods invalido: content.xml ausente.");

                var ns = new XmlNamespaceManager(contentDoc.NameTable);
                ns.AddNamespace("office", "urn:oasis:names:tc:opendocument:xmlns:office:1.0");
                ns.AddNamespace("table", "urn:oasis:names:tc:opendocument:xmlns:table:1.0");
                ns.AddNamespace("text", "urn:oasis:names:tc:opendocument:xmlns:text:1.0");

                var tables = contentDoc.SelectNodes("//office:spreadsheet/table:table", ns);
                if (tables == null) return wb;

                foreach (XmlElement tableEl in tables)
                {
                    string sheetName = tableEl.GetAttribute("name", "urn:oasis:names:tc:opendocument:xmlns:table:1.0");
                    if (string.IsNullOrWhiteSpace(sheetName)) continue;

                    var rows = new List<SheetRowData>();
                    int currentRowNum = 0;

                    foreach (XmlNode rNode in tableEl.ChildNodes)
                    {
                        var rowEl = rNode as XmlElement;
                        if (rowEl == null || rowEl.LocalName != "table-row") continue;

                        int rowRepeat = 1;
                        int parsedRep;
                        if (int.TryParse(rowEl.GetAttribute("number-rows-repeated", "urn:oasis:names:tc:opendocument:xmlns:table:1.0"), out parsedRep) && parsedRep > 0)
                            rowRepeat = Math.Min(parsedRep, 5000);

                        var tempCells = new Dictionary<int, string>();
                        int colIdx = 0;

                        foreach (XmlNode cNode in rowEl.ChildNodes)
                        {
                            var cellEl = cNode as XmlElement;
                            if (cellEl == null || (cellEl.LocalName != "table-cell" && cellEl.LocalName != "covered-table-cell"))
                                continue;

                            int colRepeat = 1;
                            int parsedColRep;
                            if (int.TryParse(cellEl.GetAttribute("number-columns-repeated", "urn:oasis:names:tc:opendocument:xmlns:table:1.0"), out parsedColRep) && parsedColRep > 0)
                                colRepeat = Math.Min(parsedColRep, 256);

                            if (cellEl.LocalName == "table-cell")
                            {
                                string valType = cellEl.GetAttribute("value-type", "urn:oasis:names:tc:opendocument:xmlns:office:1.0");
                                string cellText = "";

                                if (valType == "float" || valType == "percentage" || valType == "currency")
                                {
                                    string rawVal = cellEl.GetAttribute("value", "urn:oasis:names:tc:opendocument:xmlns:office:1.0");
                                    double num;
                                    if (double.TryParse(rawVal, NumberStyles.Float, CultureInfo.InvariantCulture, out num))
                                        cellText = num.ToString("G15", CultureInfo.InvariantCulture);
                                }
                                else if (valType == "boolean")
                                {
                                    string rawBool = cellEl.GetAttribute("boolean-value", "urn:oasis:names:tc:opendocument:xmlns:office:1.0");
                                    cellText = string.Equals(rawBool, "true", StringComparison.OrdinalIgnoreCase) ? "TRUE" : "FALSE";
                                }

                                if (string.IsNullOrEmpty(cellText))
                                {
                                    var pNodes = cellEl.SelectNodes("./text:p", ns);
                                    if (pNodes != null && pNodes.Count > 0)
                                    {
                                        var parts = new List<string>();
                                        foreach (XmlNode pn in pNodes) parts.Add(pn.InnerText);
                                        cellText = string.Join(" ", parts);
                                    }
                                }

                                if (!string.IsNullOrWhiteSpace(cellText))
                                {
                                    int fillLimit = Math.Min(colRepeat, 20);
                                    for (int k = 0; k < fillLimit; k++)
                                        tempCells[colIdx + k] = cellText;
                                }
                            }

                            colIdx += colRepeat;
                        }

                        if (tempCells.Count > 0)
                        {
                            int repeatEmit = Math.Min(rowRepeat, 100);
                            for (int r = 0; r < repeatEmit; r++)
                            {
                                currentRowNum++;
                                var rd = new SheetRowData(currentRowNum);
                                foreach (var kv in tempCells) rd.Cells[kv.Key] = kv.Value;
                                rows.Add(rd);
                            }
                        }
                        else
                        {
                            currentRowNum += rowRepeat;
                        }
                    }

                    wb.SheetOrder.Add(sheetName);
                    wb.Sheets[sheetName] = rows;
                }
            }
            return wb;
        }
    }
}
