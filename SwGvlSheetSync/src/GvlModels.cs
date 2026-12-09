using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Web.Script.Serialization;

namespace SwGvlSheetSync
{
    /// <summary>
    /// Armazena o mapeamento de nomes de cabecalhos escolhidos pelo usuario para uma aba especifica.
    /// Quando um campo esta vazio, o SpreadsheetReader tenta detecta-lo automaticamente pelos aliases padrao.
    /// </summary>
    public class GvlColumnMapping
    {
        /// <summary>Cabecalho da coluna com o nome da variavel global no SOLIDWORKS (obrigatorio).</summary>
        public string NameColumn { get; set; }

        /// <summary>Cabecalho da coluna com o valor ou equacao do SOLIDWORKS (obrigatorio).</summary>
        public string ValueColumn { get; set; }

        /// <summary>Cabecalho opcional de unidade separada (mantido apenas para compatibilidade com planilhas antigas).</summary>
        public string UnitColumn { get; set; }

        /// <summary>Cabecalho da coluna de comentario exportado apos apostrofo (') no .txt.</summary>
        public string CommentColumn { get; set; }

        /// <summary>Cabecalho da coluna 'Evaluates to' onde o Add-in pode gravar os resultados calculados.</summary>
        public string EvaluatesToColumn { get; set; }

        /// <summary>Cabecalho opcional 'Ativo'/'Exportar' para ignorar linhas marcadas como 'Nao'.</summary>
        public string ActiveColumn { get; set; }

        public GvlColumnMapping()
        {
            NameColumn = "";
            ValueColumn = "";
            UnitColumn = "";
            CommentColumn = "";
            EvaluatesToColumn = "";
            ActiveColumn = "";
        }
    }

    /// <summary>
    /// Representa o arquivo sidecar de vinculo salvo ao lado do .txt (ex: "Chassi.txt.gvl.json").
    /// Esse arquivo e o elo entre 1 arquivo .txt operacional do SOLIDWORKS e 1 aba especifica de uma planilha.
    ///
    /// Por que salvar ao lado do .txt (e nao dentro do .SLDPRT)?
    /// - Se 5 pecas compartilham o mesmo .txt geral, voce configura o vinculo uma unica vez.
    /// - Ao abrir uma Montagem, o Add-in le EquationMgr.FilePath de cada peca e descobre instantaneamente
    ///   quais .txt tem um .gvl.json correspondente, sem precisar modificar propriedades internas da peca.
    /// </summary>
    public class GvlLinkConfig
    {
        /// <summary>Versao do schema JSON para futuras migracoes.</summary>
        public int Version { get; set; }

        /// <summary>
        /// Caminho da planilha (.xlsx, .ods, .gsheet) ou URL do Google Sheets.
        /// Sempre que possivel, e salvo de forma relativa a pasta do .txt para sobreviver a movimentacoes/Pack and Go.
        /// </summary>
        public string SourcePath { get; set; }

        /// <summary>Nome exato da aba dentro da planilha (1 aba = 1 arquivo .txt).</summary>
        public string SheetName { get; set; }

        /// <summary>Mapeamento de cabecalhos da aba vinculada.</summary>
        public GvlColumnMapping Columns { get; set; }

        /// <summary>Codificacao do .txt de saida: "UTF8BOM" (padrao recomendado no SOLIDWORKS) ou "ANSI".</summary>
        public string EncodingMode { get; set; }

        /// <summary>Timestamp ISO-8601 UTC da ultima sincronizacao bem-sucedida.</summary>
        public string LastSyncUtc { get; set; }

        public GvlLinkConfig()
        {
            Version = 1;
            SourcePath = "";
            SheetName = "";
            Columns = new GvlColumnMapping();
            EncodingMode = "UTF8BOM";
            LastSyncUtc = "";
        }

        /// <summary>Retorna o caminho do arquivo de metadados associado a um .txt.</summary>
        public static string GetSidecarPath(string txtPath)
        {
            if (string.IsNullOrWhiteSpace(txtPath)) return "";
            return txtPath + ".gvl.json";
        }

        /// <summary>Indica se um arquivo .txt possui vinculo de planilha configurado.</summary>
        public static bool HasLinkForTxt(string txtPath)
        {
            string sidecar = GetSidecarPath(txtPath);
            return !string.IsNullOrEmpty(sidecar) && File.Exists(sidecar);
        }

        /// <summary>Carrega o arquivo .txt.gvl.json correspondente, ou retorna null se nao existir.</summary>
        public static GvlLinkConfig LoadForTxt(string txtPath)
        {
            string sidecar = GetSidecarPath(txtPath);
            if (string.IsNullOrEmpty(sidecar) || !File.Exists(sidecar))
                return null;

            string json = File.ReadAllText(sidecar, Encoding.UTF8);
            var serializer = new JavaScriptSerializer();
            var cfg = serializer.Deserialize<GvlLinkConfig>(json);
            if (cfg != null && cfg.Columns == null)
                cfg.Columns = new GvlColumnMapping();
            return cfg;
        }

        /// <summary>Persiste a configuracao em JSON legivel (indentado) ao lado do .txt.</summary>
        public void SaveForTxt(string txtPath)
        {
            string sidecar = GetSidecarPath(txtPath);
            string dir = Path.GetDirectoryName(sidecar);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                Directory.CreateDirectory(dir);

            LastSyncUtc = DateTime.UtcNow.ToString("o");
            var serializer = new JavaScriptSerializer();
            string rawJson = serializer.Serialize(this);
            string pretty = FormatSimpleJson(rawJson);
            File.WriteAllText(sidecar, pretty, new UTF8Encoding(false));
        }

        /// <summary>
        /// Resolve SourcePath para um caminho absoluto (ou URL intacta), usando a pasta do .txt como base
        /// caso o caminho tenha sido gravado de forma relativa.
        /// </summary>
        public string ResolveSourcePath(string txtPath)
        {
            if (string.IsNullOrWhiteSpace(SourcePath)) return "";
            string s = SourcePath.Trim();
            if (s.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                s.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
            {
                return s;
            }

            if (Path.IsPathRooted(s))
                return s;

            string baseDir = Path.GetDirectoryName(txtPath);
            if (string.IsNullOrEmpty(baseDir))
                return Path.GetFullPath(s);

            return Path.GetFullPath(Path.Combine(baseDir, s));
        }

        /// <summary>
        /// Converte o caminho da planilha em relativo a pasta do .txt quando ambos estao no mesmo disco
        /// e a no maximo 3 niveis de distancia (mantem portabilidade de pastas de projeto).
        /// </summary>
        public static string MakeRelativeIfPossible(string sourcePath, string txtPath)
        {
            if (string.IsNullOrWhiteSpace(sourcePath)) return "";
            string s = sourcePath.Trim();
            if (s.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                s.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
            {
                return s;
            }

            try
            {
                string fullSource = Path.GetFullPath(s);
                string txtDir = Path.GetDirectoryName(Path.GetFullPath(txtPath));
                if (string.IsNullOrEmpty(txtDir)) return fullSource;

                string rootSource = Path.GetPathRoot(fullSource);
                string rootTxt = Path.GetPathRoot(txtDir);
                if (!string.Equals(rootSource, rootTxt, StringComparison.OrdinalIgnoreCase))
                    return fullSource;

                if (!txtDir.EndsWith(Path.DirectorySeparatorChar.ToString()))
                    txtDir += Path.DirectorySeparatorChar;

                Uri fromUri = new Uri(txtDir);
                Uri toUri = new Uri(fullSource);
                Uri relUri = fromUri.MakeRelativeUri(toUri);
                string relPath = Uri.UnescapeDataString(relUri.ToString()).Replace('/', Path.DirectorySeparatorChar);

                // Evita caminhos relativos excessivamente distantes (ex: discos ou arvores totalmente separados)
                if (relPath.StartsWith(@"..\..\..\..\", StringComparison.Ordinal))
                    return fullSource;

                return relPath;
            }
            catch
            {
                return s;
            }
        }

        /// <summary>
        /// Formatador JSON simples (sem depender de Newtonsoft.Json) para deixar o .gvl.json legivel em editores de texto.
        /// </summary>
        private static string FormatSimpleJson(string json)
        {
            var sb = new StringBuilder();
            bool inString = false;
            bool escaped = false;
            int indent = 0;

            foreach (char ch in json)
            {
                if (inString)
                {
                    sb.Append(ch);
                    if (escaped)
                    {
                        escaped = false;
                    }
                    else if (ch == '\\')
                    {
                        escaped = true;
                    }
                    else if (ch == '"')
                    {
                        inString = false;
                    }
                }
                else
                {
                    switch (ch)
                    {
                        case '"':
                            inString = true;
                            sb.Append(ch);
                            break;
                        case '{':
                        case '[':
                            sb.Append(ch);
                            sb.Append("\r\n");
                            indent++;
                            sb.Append(new string(' ', indent * 2));
                            break;
                        case '}':
                        case ']':
                            sb.Append("\r\n");
                            indent = Math.Max(0, indent - 1);
                            sb.Append(new string(' ', indent * 2));
                            sb.Append(ch);
                            break;
                        case ',':
                            sb.Append(ch);
                            sb.Append("\r\n");
                            sb.Append(new string(' ', indent * 2));
                            break;
                        case ':':
                            sb.Append(": ");
                            break;
                        default:
                            if (!char.IsWhiteSpace(ch))
                                sb.Append(ch);
                            break;
                    }
                }
            }
            return sb.ToString();
        }
    }

    /// <summary>
    /// Resultado da inspecao de cabecalhos de uma aba: informa quais colunas foram detectadas
    /// automaticamente e lista todos os cabecalhos reais encontrados para remapeamento na UI.
    /// </summary>
    public class HeaderInspectionResult
    {
        public bool HeaderRowFound { get; set; }
        public int HeaderRowNumber { get; set; }
        public List<string> AvailableHeaders { get; set; }

        public string MatchedNameHeader { get; set; }
        public string MatchedValueHeader { get; set; }
        public string MatchedUnitHeader { get; set; }
        public string MatchedCommentHeader { get; set; }
        public string MatchedEvaluatesToHeader { get; set; }
        public string MatchedActiveHeader { get; set; }

        public bool FoundName { get { return !string.IsNullOrEmpty(MatchedNameHeader); } }
        public bool FoundValue { get { return !string.IsNullOrEmpty(MatchedValueHeader); } }
        public bool FoundComment { get { return !string.IsNullOrEmpty(MatchedCommentHeader); } }

        public HeaderInspectionResult()
        {
            AvailableHeaders = new List<string>();
            MatchedNameHeader = "";
            MatchedValueHeader = "";
            MatchedUnitHeader = "";
            MatchedCommentHeader = "";
            MatchedEvaluatesToHeader = "";
            MatchedActiveHeader = "";
        }
    }

    /// <summary>
    /// Resumo devolvido apos exportar uma aba de planilha para .txt.
    /// </summary>
    public class ExportResult
    {
        public string TxtPath { get; set; }
        public string SheetName { get; set; }
        public string SourcePath { get; set; }
        public int VariableCount { get; set; }
        public bool EvaluatesToWrittenToSheet { get; set; }
        public List<EvaluatedVariableRow> EvaluatedRows { get; set; }
        public List<string> Warnings { get; set; }

        public ExportResult()
        {
            EvaluatedRows = new List<EvaluatedVariableRow>();
            Warnings = new List<string>();
        }
    }
}
