# Arquitetura e Guia de Manutenção — SwGvlSheetSync

Este documento explica como o **SwGvlSheetSync** funciona por dentro para facilitar manutenção, depuração e novas funcionalidades.

---

## Visão geral da arquitetura

O Add-in foi projetado com **zero dependências de terceiros** (usa exclusivamente bibliotecas nativas do `.NET Framework 4.8` + as 3 DLLs oficiais de Interop do SOLIDWORKS). Isso elimina problemas de conflito de versões de DLL (`Newtonsoft.Json`, `ClosedXML`, etc.) dentro do processo `SLDWORKS.exe`.

```mermaid
flowchart LR
    subgraph Planilhas ["Fontes de Dados (1 Aba = 1 .txt)"]
        XLSX[".xlsx / .xlsm\n(ONLYOFFICE / Excel)"]
        ODS[".ods\n(LibreOffice / ONLYOFFICE)"]
        GS[".gsheet / URL\n(Google Sheets)"]
    end

    subgraph Addin ["Add-in COM 64-bit (SwGvlSheetSync.dll)"]
        ADDIN["SwGvlAddin.cs\n(ISwAddin, CommandManager, Eventos)"]
        UI["GvlTaskPaneControl.cs\n(Task Pane WinForms + Grade Evaluates to)"]
        SYNC["SolidWorksSyncService.cs\n(API SOLIDWORKS: EquationMgr, Montagem, Rebuild)"]
        READER["SpreadsheetReader.cs\n(OpenXML / ODS / HTTP + Write-back)"]
        EVAL["SolidWorksExpressionEvaluator.cs\n(Parser Recursivo + Conversão Dimensional)"]
        MODEL["GvlModels.cs\n(Sidecar .txt.gvl.json + Caminhos Relativos)"]
    end

    subgraph Disco ["Arquivos Operacionais do Projeto CAD"]
        TXT["Peca.txt\n(UTF-8 BOM + CRLF)"]
        JSON["Peca.txt.gvl.json\n(Vínculo Planilha/Aba/Colunas)"]
    end

    SW["SOLIDWORKS 2025\n(Peças & Montagens)"]

    XLSX & ODS & GS --> READER
    READER <--> EVAL
    ADDIN --> UI
    UI --> SYNC
    SYNC --> READER
    SYNC <--> MODEL
    READER --> TXT
    MODEL <--> JSON
    TXT --> SW
    SYNC <--> SW
```

---

## Mapa dos arquivos (`src/`)

| Arquivo | Responsabilidade | Quando mexer aqui |
| --- | --- | --- |
| [`src/SwGvlAddin.cs`](../src/SwGvlAddin.cs) | Entrada COM (`ISwAddin`), registro de chaves no Windows (`ComRegisterFunction`), criação do Task Pane (`DisplayWindowFromHandlex64`), botões do CommandManager e eventos de troca de documento (`ActiveModelDocChangeNotify`, `FileOpenPostNotify`). | Para adicionar novos botões na barra do SOLIDWORKS, alterar ícones, GUID ou eventos globais. |
| [`src/GvlTaskPaneControl.cs`](../src/GvlTaskPaneControl.cs) | Interface WinForms do painel lateral: contexto do documento ativo, botões `Atualizar GVL`, `Nova .xlsx`, `Abrir`, seletores de aba e cabeçalho, grade `Evaluates to` e log. | Para mudar layout do painel, diálogos de confirmação, alertas visuais ou ações da UI. |
| [`src/SolidWorksSyncService.cs`](../src/SolidWorksSyncService.cs) | Toda comunicação com a API do SOLIDWORKS (`IModelDoc2`, `IAssemblyDoc`, `IComponent2`, `IEquationMgr`): leitura de unidades do documento, vinculação automática, varredura deduplicada de montagens, resolução de componentes *Lightweight* e ordem de Rebuild. | Para mudar comportamento de varredura de montagens, suporte a configurações ou propriedades customizadas do SW. |
| [`src/SpreadsheetReader.cs`](../src/SpreadsheetReader.cs) | Leitura sem bloqueio (`FileShare.ReadWrite`) de `.xlsx` (OpenXML), `.ods` (OpenDocument) e `.gsheet`/URL; detecção normalizada de cabeçalhos; formatação de linhas do `.txt`; criação de `.xlsx` mínima (`CreateMinimalXlsx`); write-back seguro da coluna `Evaluates to`. | Para adicionar novos apelidos padrão de colunas, suportar novos formatos (ex: `.csv`) ou ajustar regras de formatação do `.txt`. |
| [`src/SolidWorksExpressionEvaluator.cs`](../src/SolidWorksExpressionEvaluator.cs) | Tokenizer e parser descendente recursivo com rastreamento dimensional (`LengthPower`, `AnglePower`) para avaliar equações do SOLIDWORKS e converter unidades (`mm`, `cm`, `m`, `um`, `in`, `ft`, `deg`, `rad`). | Para adicionar novas funções matemáticas (ex: `log`, `exp`, `ceil`) ou novas unidades físicas. |
| [`src/GvlModels.cs`](../src/GvlModels.cs) | DTOs e persistência do sidecar `.txt.gvl.json` usando `JavaScriptSerializer` nativo + conversão inteligente para caminhos relativos (`MakeRelativeIfPossible`). | Para adicionar novos campos persistidos no `.gvl.json`. |
| [`src/AssemblyInfo.cs`](../src/AssemblyInfo.cs) | Versão, título e `[ComVisible(false)]` no nível do assembly (expondo apenas `SwGvlAddin`). | Ao incrementar versão de release. |

---

## Fluxo de dados e formato do vínculo (`.txt.gvl.json`)

Cada arquivo `.txt` vinculado pelo Add-in recebe um arquivo sidecar no mesmo diretório com o sufixo `.gvl.json` (por exemplo: `Chassi_Base.txt` → `Chassi_Base.txt.gvl.json`):

```json
{
  "Version": 1,
  "SourcePath": "..\\Parametros_Projeto.xlsx",
  "SheetName": "Chassi_Base",
  "Columns": {
    "NameColumn": "Variável",
    "ValueColumn": "Valor / Equação",
    "UnitColumn": "",
    "CommentColumn": "Comentário",
    "EvaluatesToColumn": "",
    "ActiveColumn": ""
  },
  "EncodingMode": "UTF8BOM",
  "LastSyncUtc": "2026-12-09T19:30:00.0000000Z"
}
```

### Por que guardar o vínculo ao lado do `.txt`?

1. **Compartilhamento natural**: se 8 peças diferentes em uma montagem apontam para o mesmo `Geral.txt`, o vínculo existe uma única vez.
2. **Descoberta rápida em montagens**: o `SolidWorksSyncService.ScanActiveAssembly()` apenas lê `IEquationMgr.FilePath` de cada peça única da montagem, agrupa todas pelo caminho completo do `.txt`, atualiza cada `.txt` **uma só vez** e então dispara `UpdateValuesFromExternalEquationFile()` + `EvaluateAll()` em todos os componentes que o consomem.
3. **Portabilidade**: se a planilha estiver no mesmo disco e a até 3 níveis acima da pasta do `.txt`, `SourcePath` é salvo como caminho relativo. Ao copiar a pasta do projeto para outro PC ou usar *Pack and Go*, o vínculo continua funcionando.

---

## Detalhes técnicos críticos (não quebrar na manutenção!)

### 1. Leitura sem bloquear ONLYOFFICE / Excel
Em `SpreadsheetReader.ReadFileUnlockedToMemory()`, o arquivo é aberto com:
```csharp
new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite)
```
e copiado imediatamente para um `MemoryStream`, liberando o handle do disco em poucos milissegundos (com até 6 retentativas caso o editor esteja no meio de um `Ctrl + S`). **Nunca** use `ZipFile.OpenRead(path)` diretamente, pois ele abre com `FileShare.Read` e falha quando o ONLYOFFICE está com o arquivo aberto.

### 2. Write-back seguro do `Evaluates to`
Em `TryWriteEvaluatesToInXlsx()`, a `.xlsx` só é modificada se puder ser aberta com `FileShare.None`. Se ONLYOFFICE/Excel estiver aberto, o método captura a `IOException` e retorna `false` silenciosamente sem interromper a exportação do `.txt` nem o Rebuild do SOLIDWORKS. Além disso, as células gravadas usam `t="inlineStr"` preservando o atributo `s` (estilo) para **nunca corromper `xl/sharedStrings.xml`** nem fórmulas de outras colunas.

### 3. Requisitos estritos do `.txt` no SOLIDWORKS Equations
- **Codificação**: `new UTF8Encoding(true)` (**UTF-8 com BOM**). UTF-8 *sem* BOM causa erros de sintaxe ou corrupção de acentos em versões do SOLIDWORKS.
- **Quebras de linha**: `\r\n` (CRLF), **sem** linha em branco no final do arquivo.
- **Comentários**: apóstrofo simples (`'`), sem quebras de linha internas.

### 4. Ordem obrigatória de atualização na API do SOLIDWORKS
Ao vincular ou atualizar equações externas:
1. Gravar o `.txt` no disco primeiro.
2. Definir `eqMgr.FilePath = fullTxtPath` e `eqMgr.LinkToFile = true` (na primeira vinculação).
3. Chamar `eqMgr.UpdateValuesFromExternalEquationFile()`.
4. Chamar `eqMgr.EvaluateAll()`.
5. Em montagens, reconstruir primeiro os componentes filhos afetados (`compDoc.ForceRebuild3(false)`) e por último a montagem raiz (`assyRootDoc.ForceRebuild3(false)`).

### 5. Registro COM 64-bit (`RegAsm`)
- O SOLIDWORKS é um processo **64-bit**; sempre compile com `/platform:x64` e registre com `C:\Windows\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe /codebase`.
- O `scripts/build.ps1` copia as 3 DLLs de `api\redist\` (`SolidWorks.Interop.sldworks.dll`, `swconst.dll`, `swpublished.dll`) para `bin\` localmente para que o `RegAsm` resolva `ISwAddin` durante o registro. Essas DLLs estão no `.gitignore` e **não devem ser commitadas no GitHub**.
- O GUID fixo do Add-in é `{7F3D9B2A-4C61-4E8B-9A15-2D8F6E01C450}` (em `SwGvlAddin.cs` e `Desinstalar_Addin_SolidWorks2025.bat`). Se criar um segundo Add-in neste repositório, gere sempre um **novo GUID** e novos IDs de `CommandGroup`.

---

## Como estender funcionalidades comuns

### Adicionar novos apelidos padrão para cabeçalhos
Edite os arrays estáticos no topo de `src/SpreadsheetReader.cs`:
- `DefaultNameAliases`
- `DefaultValueAliases`
- `DefaultCommentAliases`
- `DefaultEvaluatesToAliases`
- `DefaultActiveAliases`

Escreva os apelidos já normalizados (minúsculos, sem acentos, palavras separadas por espaço simples).

### Adicionar uma nova função matemática ao `Evaluates to`
Em `src/SolidWorksExpressionEvaluator.cs`, adicione um novo `case` dentro de `ExprParser.EvalFunction(string fn, List<SwQuantity> args)`.

### Adicionar uma nova unidade ao `Evaluates to`
Em `src/SolidWorksExpressionEvaluator.cs`:
1. Inclua o sufixo em `ExprParser.IsKnownUnit()`.
2. Defina o fator de conversão para `mm` (com `LengthPower = 1`) ou `deg` (com `AnglePower = 1`) em `ExprParser.MakeQuantityFromLiteral()`.

---

## Compilação e ciclo de desenvolvimento

1. Edite os arquivos em `src/`.
2. Feche o SOLIDWORKS (para liberar o lock da `bin\SwGvlSheetSync.dll`).
3. Execute `Recompilar_Addin.bat` (ou `powershell -ExecutionPolicy Bypass -File .\scripts\build.ps1`).
   - Se o SOLIDWORKS estiver em um disco diferente, passe `-SolidWorksDir "D:\Caminho\SOLIDWORKS"`.
4. Reabra o SOLIDWORKS — não é necessário rodar `Instalar_Addin_SolidWorks2025.bat` novamente enquanto o caminho da DLL e o GUID não mudarem.
