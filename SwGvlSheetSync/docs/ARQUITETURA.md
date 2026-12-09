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
        ADDIN["SwGvlAddin.cs\n(ISwAddin, 3 Botões CommandManager, Eventos)"]
        UI["GvlTaskPaneControl.cs\n(Task Pane WinForms + SaveFileDialog + Evaluates to)"]
        SYNC["SolidWorksSyncService.cs\n(API SOLIDWORKS: EquationMgr, Montagem, Rebuild)"]
        READER["SpreadsheetReader.cs\n(OpenXML / ODS / HTTP + Export .txt)"]
        EVAL["SolidWorksExpressionEvaluator.cs\n(Parser Recursivo + Conversão Dimensional)"]
        MODEL["GvlModels.cs\n(Config _GVL_Sync + Caminhos Relativos)"]
    end

    subgraph Disco ["Arquivos na Pasta do Projeto CAD"]
        TXT["Peca_GVL.txt\n(UTF-8 BOM + CRLF)"]
    end

    SW["SOLIDWORKS 2025\n(.SLDPRT/.SLDASM com Custom Property _GVL_Sync)"]

    XLSX & ODS & GS --> READER
    READER <--> EVAL
    ADDIN --> UI
    UI --> SYNC
    SYNC --> READER
    SYNC <--> MODEL
    READER --> TXT
    TXT --> SW
    SYNC <--> SW
```

---

## Mapa dos arquivos (`src/`)

| Arquivo | Responsabilidade | Quando mexer aqui |
| --- | --- | --- |
| [`src/SwGvlAddin.cs`](../src/SwGvlAddin.cs) | Entrada COM (`ISwAddin`), registro de chaves no Windows (`ComRegisterFunction`), criação do Task Pane (`DisplayWindowFromHandlex64`), botões do CommandManager e eventos de troca de documento (`ActiveModelDocChangeNotify`, `FileOpenPostNotify`). | Para adicionar novos botões na barra do SOLIDWORKS, alterar ícones, GUID ou eventos globais. |
| [`src/GvlTaskPaneControl.cs`](../src/GvlTaskPaneControl.cs) | Interface WinForms enxuta do painel lateral: contexto do documento ativo, criação de `Nova .xlsx`, carregamento automático de abas (1ª aba padrão), mapeamento de colunas, `SaveFileDialog` moderno para o `.txt` e grade somente leitura `Evaluates to`. | Para mudar layout do painel, diálogos de confirmação, alertas visuais ou ações da UI. |
| [`src/SolidWorksSyncService.cs`](../src/SolidWorksSyncService.cs) | Toda comunicação com a API do SOLIDWORKS (`IModelDoc2`, `IAssemblyDoc`, `IComponent2`, `IEquationMgr`): leitura de unidades do documento, vinculação automática, varredura deduplicada de montagens, resolução de componentes *Lightweight* e ordem de Rebuild. | Para mudar comportamento de varredura de montagens, suporte a configurações ou propriedades customizadas do SW. |
| [`src/SpreadsheetReader.cs`](../src/SpreadsheetReader.cs) | Leitura sem bloqueio (`FileShare.ReadWrite`) de `.xlsx` (OpenXML), `.ods` (OpenDocument) e `.gsheet`/URL; detecção normalizada de cabeçalhos; formatação de linhas do `.txt`; criação de `.xlsx` limpa de 3 colunas (`CreateMinimalXlsx`). | Para adicionar novos apelidos padrão de colunas, suportar novos formatos (ex: `.csv`) ou ajustar regras de formatação do `.txt`. |
| [`src/SolidWorksExpressionEvaluator.cs`](../src/SolidWorksExpressionEvaluator.cs) | Tokenizer e parser descendente recursivo com rastreamento dimensional (`LengthPower`, `AnglePower`) para avaliar equações do SOLIDWORKS e converter unidades (`mm`, `cm`, `m`, `um`, `in`, `ft`, `deg`, `rad`). | Para adicionar novas funções matemáticas (ex: `log`, `exp`, `ceil`) ou novas unidades físicas. |
| [`src/GvlModels.cs`](../src/GvlModels.cs) | DTOs e serialização JSON do vínculo `_GVL_Sync` armazenado na Custom Property do SOLIDWORKS + conversão inteligente para caminhos relativos (`MakeRelativeIfPossible`). | Para adicionar novos campos persistidos no vínculo `_GVL_Sync`. |
| [`src/AssemblyInfo.cs`](../src/AssemblyInfo.cs) | Versão, título e `[ComVisible(false)]` no nível do assembly (expondo apenas `SwGvlAddin`). | Ao incrementar versão de release. |

---

## Fluxo de dados e armazenamento do vínculo (`_GVL_Sync`)

O vínculo entre a peça/montagem e sua aba de planilha fica armazenado **diretamente dentro do arquivo `.SLDPRT` / `.SLDASM`** na Custom Property **`_GVL_Sync`** (`ICustomPropertyManager` da configuração vazia `""`), em JSON compacto:

```json
{"Version":1,"SourcePath":"Base_Planilha.xlsx","SheetName":"Base","Columns":{"NameColumn":"Variável","ValueColumn":"Valor / Equação","UnitColumn":"","CommentColumn":"Comentário","ActiveColumn":""},"EncodingMode":"UTF8BOM"}
```

### Vantagens de guardar dentro do `.SLDPRT` / `.SLDASM`

1. **Zero poluição na pasta do projeto**: não cria arquivos `.json` extras nem caches escondidos no sistema — na pasta ficam apenas a peça (`Base.SLDPRT`), o GVL (`Base_GVL.txt`) e a planilha (`Base_Planilha.xlsx`).
2. **Descoberta direta em montagens**: `SolidWorksSyncService.ScanActiveAssembly()` lê `IEquationMgr.FilePath` e `_GVL_Sync` de cada peça única da montagem, agrupa componentes que compartilham o mesmo `.txt` para atualizá-lo **uma única vez** e propaga o recarregamento para todas as peças.
3. **Portabilidade total**: o vínculo viaja embutido no próprio `.SLDPRT`/`.SLDASM` com caminho relativo (`SourcePath`), funcionando normalmente ao mover a pasta do projeto ou usar *Pack and Go*.

---

## Detalhes técnicos críticos (não quebrar na manutenção!)

### 1. Leitura sem bloquear ONLYOFFICE / Excel
Em `SpreadsheetReader.ReadFileUnlockedToMemory()`, o arquivo é aberto com:
```csharp
new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite)
```
e copiado imediatamente para um `MemoryStream`, liberando o handle do disco em poucos milissegundos (com até 6 retentativas caso o editor esteja no meio de um `Ctrl + S`). **Nunca** use `ZipFile.OpenRead(path)` diretamente, pois ele abre com `FileShare.Read` e falha quando o ONLYOFFICE está com o arquivo aberto.

### 2. Requisitos estritos do `.txt` no SOLIDWORKS Equations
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
