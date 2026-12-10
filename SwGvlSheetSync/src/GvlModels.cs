using System;
using System.Collections.Generic;
using System.IO;
using System.Web.Script.Serialization;

namespace SwGvlSheetSync
{
    /// <summary>
    /// Armazena o mapeamento de nomes de cabecalhos escolhidos pelo usuario para uma aba especifica.
    /// Quando um campo esta vazio, o SpreadsheetReader tenta detecta-lo automaticamente pelos aliases padrao.
    /// </summary>
    public class GvlColumnMapping
    {
        public string NameColumn { get; set; }
        public string ValueColumn { get; set; }
        public string UnitColumn { get; set; }
        public string CommentColumn { get; set; }
        public string ActiveColumn { get; set; }

        public GvlColumnMapping()
        {
            NameColumn = "";
            ValueColumn = "";
            UnitColumn = "";
            CommentColumn = "";
            ActiveColumn = "";
        }
    }

    /// <summary>
    /// Configuracao de vinculo salva diretamente dentro da Peca (.SLDPRT) ou Montagem (.SLDASM)
    /// na propriedade personalizada "_GVL_Sync" — sem criar nenhum arquivo .json extra na pasta do projeto.
    /// </summary>
    public class GvlLinkConfig
    {
        /// <summary>Nome da propriedade personalizada salva dentro do documento SOLIDWORKS.</summary>
        public const string CustomPropertyName = "_GVL_Sync";

        public int Version { get; set; }

        /// <summary>
        /// Caminho da planilha (.xlsx, .ods, .gsheet) ou URL do Google Sheets.
        /// Sempre que possivel, e salvo de forma relativa ao diretorio da peca/txt para manter portabilidade.
        /// </summary>
        public string SourcePath { get; set; }

        /// <summary>Nome exato da aba dentro da planilha (1 aba = 1 arquivo .txt).</summary>
        public string SheetName { get; set; }

        /// <summary>Mapeamento de cabecalhos da aba vinculada.</summary>
        public GvlColumnMapping Columns { get; set; }

        /// <summary>Codificacao do .txt de saida: "UTF8BOM" (padrao recomendado no SOLIDWORKS) ou "ANSI".</summary>
        public string EncodingMode { get; set; }

        public GvlLinkConfig()
        {
            Version = 1;
            SourcePath = "";
            SheetName = "";
            Columns = new GvlColumnMapping();
            EncodingMode = "UTF8BOM";
        }

        /// <summary>Serializa a configuracao em JSON compacto para armazenamento na Custom Property do SOLIDWORKS.</summary>
        public string ToJson()
        {
            var serializer = new JavaScriptSerializer();
            return serializer.Serialize(this);
        }

        /// <summary>Desserializa a configuracao lida da Custom Property do SOLIDWORKS, ou retorna null se invalida.</summary>
        public static GvlLinkConfig FromJson(string json)
        {
            if (string.IsNullOrWhiteSpace(json)) return null;
            try
            {
                var serializer = new JavaScriptSerializer();
                var cfg = serializer.Deserialize<GvlLinkConfig>(json);
                if (cfg == null || string.IsNullOrWhiteSpace(cfg.SourcePath))
                    return null;
                if (cfg.Columns == null)
                    cfg.Columns = new GvlColumnMapping();
                return cfg;
            }
            catch
            {
                return null;
            }
        }

        /// <summary>
        /// Resolve SourcePath para caminho absoluto (ou URL intacta), usando a pasta de referencia informada
        /// (pasta da peca ou do .txt) quando salvo de forma relativa.
        /// </summary>
        public string ResolveSourcePath(string referenceFilePath)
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

            string baseDir = !string.IsNullOrWhiteSpace(referenceFilePath)
                ? Path.GetDirectoryName(referenceFilePath)
                : "";
            if (string.IsNullOrEmpty(baseDir))
                return Path.GetFullPath(s);

            return Path.GetFullPath(Path.Combine(baseDir, s));
        }

        /// <summary>
        /// Converte o caminho da planilha em relativo a pasta do arquivo de referencia (peca ou .txt)
        /// quando ambos estao no mesmo disco e a no maximo 3 niveis de distancia.
        /// </summary>
        public static string MakeRelativeIfPossible(string sourcePath, string referenceFilePath)
        {
            if (string.IsNullOrWhiteSpace(sourcePath)) return "";
            string s = sourcePath.Trim();
            if (s.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                s.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
            {
                return s;
            }

            if (string.IsNullOrWhiteSpace(referenceFilePath))
                return Path.GetFullPath(s);

            try
            {
                string fullSource = Path.GetFullPath(s);
                string refDir = Path.GetDirectoryName(Path.GetFullPath(referenceFilePath));
                if (string.IsNullOrEmpty(refDir)) return fullSource;

                string rootSource = Path.GetPathRoot(fullSource);
                string rootRef = Path.GetPathRoot(refDir);
                if (!string.Equals(rootSource, rootRef, StringComparison.OrdinalIgnoreCase))
                    return fullSource;

                if (!refDir.EndsWith(Path.DirectorySeparatorChar.ToString()))
                    refDir += Path.DirectorySeparatorChar;

                Uri fromUri = new Uri(refDir);
                Uri toUri = new Uri(fullSource);
                Uri relUri = fromUri.MakeRelativeUri(toUri);
                string relPath = Uri.UnescapeDataString(relUri.ToString()).Replace('/', Path.DirectorySeparatorChar);

                if (relPath.StartsWith(@"..\..\..\..\", StringComparison.Ordinal))
                    return fullSource;

                return relPath;
            }
            catch
            {
                return s;
            }
        }
    }

    public class HeaderInspectionResult
    {
        public bool HeaderRowFound { get; set; }
        public int HeaderRowNumber { get; set; }
        public List<string> AvailableHeaders { get; set; }

        public string MatchedNameHeader { get; set; }
        public string MatchedValueHeader { get; set; }
        public string MatchedUnitHeader { get; set; }
        public string MatchedCommentHeader { get; set; }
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
            MatchedActiveHeader = "";
        }
    }

    public class ExportResult
    {
        public string TxtPath { get; set; }
        public string SheetName { get; set; }
        public string SourcePath { get; set; }
        public int VariableCount { get; set; }
        public List<string> GeneratedLines { get; set; }
        public List<EvaluatedVariableRow> EvaluatedRows { get; set; }
        public List<string> Warnings { get; set; }

        public ExportResult()
        {
            GeneratedLines = new List<string>();
            EvaluatedRows = new List<EvaluatedVariableRow>();
            Warnings = new List<string>();
        }
    }
}
