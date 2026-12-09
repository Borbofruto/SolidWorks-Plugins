# SwGvlSheetSync — GVL Planilha Sync para SOLIDWORKS

Add-in nativo em C# (*Task Pane* lateral + aba no *CommandManager*) que integra **planilhas** (ONLYOFFICE, Excel, LibreOffice Calc ou Google Sheets) diretamente ao **Equation Manager** do SOLIDWORKS por meio de arquivos `.txt` externos.

A ideia central é simples: **você faz toda a organização, cálculos e engenharia na planilha** (com quantas colunas extras, abas e fórmulas quiser), e o **SOLIDWORKS consome os arquivos `.txt` limpos** — mas sabendo exatamente de qual planilha e aba cada `.txt` veio, permitindo atualizar uma **montagem inteira com 1 clique**.

---

## Principais recursos

- **1 Aba da Planilha ↔ 1 Arquivo `.txt`**: uma única planilha geral do projeto pode alimentar dezenas de peças diferentes (uma aba por peça ou subconjunto, interligadas por fórmulas na própria planilha).
- **Atualização em cascata na Montagem com 1 clique**: ao clicar em **Atualizar GVL** numa montagem aberta, o Add-in varre todos os componentes (resolvendo peças *Lightweight* se desejado), identifica todos os `.txt` que possuem vínculo de planilha, atualiza cada `.txt` a partir da sua aba, recarrega as equações nas peças e reconstrói a montagem inteira.
- **Múltiplos formatos de planilha**:
  - `.xlsx` / `.xlsm` (ONLYOFFICE, Excel, arquivos sincronizados no Google Drive / OneDrive) — lidos **sem travar o editor** (pode manter a planilha aberta no ONLYOFFICE enquanto atualiza no SOLIDWORKS).
  - `.ods` (ONLYOFFICE / LibreOffice Calc).
  - `.gsheet` (atalhos locais do Google Drive for Desktop) e links diretos do **Google Sheets** (`https://docs.google.com/spreadsheets/d/...`, quando compartilhados para leitura por link).
- **Planilha 100% livre + detecção inteligente de cabeçalhos**:
  - Localiza automaticamente **`Variável`**, **`Valor / Equação`** e **`Comentário`** em qualquer posição ou ordem de coluna, ignorando espaços, acentos e maiúsculas/minúsculas.
  - Se alguma das 3 colunas não bater com os nomes padrão, o painel destaca em amarelo qual faltou e permite escolher na lista de cabeçalhos reais da aba ou digitar o nome exato.
  - Crie quantas colunas extras de organização quiser (`Tipo`, `Categoria`, `Norma`, `Peça`, `Memorial`, fórmulas auxiliares) — o Add-in exporta apenas os campos do SOLIDWORKS.
- **Prévia `Evaluates to` com conversão de unidades direto no painel do SOLIDWORKS**:
  - Botão **`Nova .xlsx`** cria uma planilha minimalista e universal com apenas 3 colunas (`Variável | Valor / Equação | Comentário`), sem coluna separada de unidade nem travas que limitem a edição em diferentes editores.
  - Avaliador próprio em C# converte unidades automaticamente (`mm`, `cm`, `m`, `um`, `in`, `ft`, `deg`, `rad`) para a unidade linear do documento ativo no SOLIDWORKS, exibindo uma grade somente leitura **`Evaluates to`** direto no painel lateral.
- **Pasta do projeto 100% limpa (zero arquivos extras)**: o vínculo (planilha + aba + colunas) fica gravado **dentro da própria peça ou montagem** (`.SLDPRT` / `.SLDASM`, na propriedade personalizada `_GVL_Sync`) usando caminho relativo sempre que possível. Na pasta do projeto ficam apenas a peça, o `.txt` (`<Peça>_GVL.txt`) e a planilha (`<Peça>_Planilha.xlsx`).

---

## Instalação (1 clique)

> **Pré-requisito**: Windows 10/11 64-bit com **SOLIDWORKS 2025** (ou compatível) instalado. Não é necessário instalar Visual Studio, .NET SDK nem Python.

1. Coloque a pasta `SwGvlSheetSync` no local definitivo onde ela ficará no seu PC (ex: `C:\Design\Addins\SwGvlSheetSync`).
   > *Importante: o registro COM do Windows aponta para o caminho da DLL; se mover a pasta depois, basta rodar o instalador novamente.*
2. Feche o SOLIDWORKS (caso esteja aberto).
3. Dê dois cliques em **`Instalar_Addin_SolidWorks2025.bat`** e aceite a permissão de Administrador.
   - Se a pasta `bin\` ainda não existir (como logo após clonar do GitHub), o instalador compila `SwGvlSheetSync.dll` automaticamente usando o compilador nativo `.NET Framework 4.8` do Windows e as Interops da sua instalação do SOLIDWORKS.
4. Abra o SOLIDWORKS. Você verá:
   - O ícone **GVL Planilha** na barra lateral direita (**Task Pane**).
   - A aba **GVL Planilha** no **CommandManager** (em Peças e Montagens) com os 3 botões principais: **Atualizar GVL**, **Configurar GVL** e **Abrir Planilha**.

### Desinstalação

Feche o SOLIDWORKS e execute **`Desinstalar_Addin_SolidWorks2025.bat`**.

---

## Como usar

### 1. Criar ou vincular uma planilha a uma Peça (ou Montagem)

1. Abra sua Peça (`.SLDPRT`) ou Montagem (`.SLDASM`) no SOLIDWORKS.
2. Clique em **Configurar GVL** no CommandManager (ou abra a aba **GVL Planilha** no Task Pane à direita).
3. Na seção **Configurar Planilha e GVL (.txt)**:
   - **Se já tem uma planilha**: clique em **`...`** para escolher o `.xlsx`, `.ods` ou `.gsheet` (ou cole a URL do Google Sheets e pressione `Enter`). As abas são carregadas automaticamente com a **1ª aba** selecionada por padrão.
   - **Se quer começar do zero**: clique em **`Nova .xlsx`** — ele sugere `<Peça>_Planilha.xlsx` na pasta da peça, cria uma planilha limpa (`Variável | Valor / Equação | Comentário`) e oferece abri-la direto no ONLYOFFICE/Excel.
4. Em **2. Aba da Planilha**, confirme ou troque a aba correspondente à peça.
   - O Add-in verifica os 3 cabeçalhos automaticamente. Se algum (`Variável`, `Valor / Equação` ou `Comentário`) não for encontrado, o campo fica destacado em amarelo para você selecionar ou editar o nome da coluna.
   - A grade **Prévia (`Evaluates to`)** abaixo mostra os valores calculados na unidade do documento ativo (e destaca em vermelho eventuais erros de sintaxe ou conflito de unidades).
5. Em **3. Arquivo GVL de saída (.txt)**, o padrão sugerido é `<Peça>_GVL.txt`; clique em **`...`** (janela padrão moderna do Windows) se quiser mudar a pasta ou o nome do `.txt`.
6. Clique em **`Salvar Configuração e Vincular`** — ou diretamente em **`Atualizar GVL`** no CommandManager (se a peça ainda não tiver `.txt` vinculado, **Atualizar GVL** abre automaticamente o diálogo do Windows perguntando onde salvar, cria o `.txt`, salva o vínculo dentro da própria peça, vincula no SOLIDWORKS e dá Rebuild).
   - Lembre-se de salvar a peça (`Ctrl + S` no SOLIDWORKS) para persistir o vínculo dentro do `.SLDPRT` / `.SLDASM`.

> Sempre que quiser editar a planilha da peça ou montagem aberta, basta clicar no botão **`Abrir Planilha`** no CommandManager.

### 2. Atualizar uma Montagem inteira com 1 clique

1. Edite seus parâmetros na planilha (no ONLYOFFICE, Excel, LibreOffice ou Google Sheets) e salve (`Ctrl + S`).
2. Com a **Montagem aberta** no SOLIDWORKS, clique em **`Atualizar GVL`** no CommandManager.
3. O Add-in automaticamente:
   - (Opcional) Resolve componentes leves (*Lightweight*) se a opção estiver marcada no painel.
   - Varre toda a árvore da montagem coletando cada `.txt` externo único.
   - Atualiza todos os `.txt` cujas peças possuem vínculo de planilha salvo (`_GVL_Sync`) a partir de suas respectivas abas.
   - Recarrega as equações em cada peça afetada e reconstrói a montagem inteira.
4. Use **`Ver peças vinculadas nesta montagem`** no painel lateral sempre que quiser auditar quais peças estão puxando de quais `.txt` e abas.

---

## Regras da planilha e sintaxe de equações

### Padrão de colunas

| Coluna | Obrigatória | Função |
| --- | :---: | --- |
| **`Variável`** *(ou `Nome`, `Var`, `GVL`)* | Sim | Nome da Global Variable no SOLIDWORKS (sem precisar digitar aspas). |
| **`Valor / Equação`** *(ou `Valor`, `Equação`, `Expressão`)* | Sim | Número com unidade (`250mm`, `0.25in`, `45deg`), número puro (`6`), equação do SOLIDWORKS (`"Largura" - 2 * "Espessura"`) ou fórmula da própria planilha (`=B2*2`). |
| **`Comentário`** *(ou `Descrição`, `Obs`)* | Opcional | Exportado após `'` no `.txt`. |
| **`Ativo`** *(ou `Exportar`, `Usar`)* | Opcional | Se você criar essa coluna e colocar `Não`, `N`, `0` ou `Inativo` em uma linha, ela é ignorada sem precisar apagar da planilha. |
| *Qualquer outra coluna* | Livre | Ignorada na exportação — use livremente para organização (`Categoria`, `Tipo`, `Peça`, `Norma`, cálculos auxiliares...). |

### Escrevendo equações do SOLIDWORKS vs. fórmulas da planilha

- **Equações do SOLIDWORKS**: digite **sem `=` no início** para o ONLYOFFICE/Excel tratar como texto — ex:
  - `"Comprimento" - 2 * "Espessura"`
  - `iif("Comprimento" > 600mm, 6, 4)`
  - `sqr("Cateto_A"^2 + "Cateto_B"^2)`
  - *(Se você acidentalmente digitar `="Comprimento"/2` e a planilha exibir `#VALUE!`, o Add-in detecta e resgata a expressão original automaticamente).*
- **Fórmulas dinâmicas da planilha**: se começar com `=` usando fórmulas válidas do ONLYOFFICE/Excel (ex: `=PROCV(...)`, `=CONCAT(B5; "mm")`, `=A2*1.5`, referências a outras abas), o Add-in lê o **valor final já calculado** pelo editor.

### Unidades e funções suportadas no `Evaluates to`

- **Comprimento**: `mm`, `cm`, `m`, `um` (`µm`), `in`, `ft` (convertidos automaticamente para a unidade do documento SOLIDWORKS ativo).
- **Ângulo**: `deg` (`°`), `rad`.
- **Operadores**: `+`, `-`, `*`, `/`, `^`, parênteses `( )`, comparações `=`, `<>`, `!=`, `<`, `<=`, `>`, `>=` e unidades pós-parênteses como `(1/4)in`.
- **Funções e constantes**: `sqr`/`sqrt`, `abs`, `int`, `round`, `sgn`, `sin`, `cos`, `tan`, `asin`, `acos`, `atan`/`atn`, `min`, `max`, `iif`/`if`, `pi`.

### Formato exato do `.txt` gerado

```text
"Comprimento" = 250mm 'Largura total externa
"Espessura" = 0.25in 'Chapa 1/4 pol
"Vao_Livre" = "Comprimento" - 2 * "Espessura" 'Vão interno livre
```

- Codificação **UTF-8 com BOM** (preserva acentos em português sem erros de sintaxe no SOLIDWORKS).
- Quebras de linha **Windows CRLF (`\r\n`)** sem linhas em branco extras ao final.

---

## Solução de problemas

- **O Add-in não apareceu no SOLIDWORKS**:
  - Vá em **Ferramentas > Suplementos** (*Tools > Add-ins*) e verifique se **GVL Planilha Sync** está marcado (na coluna da esquerda para carregar agora e na da direita para iniciar automaticamente).
  - Confirme que rodou `Instalar_Addin_SolidWorks2025.bat` aceitando a elevação de Administrador.
- **Erro "O arquivo já está sendo usado por outro processo" ao recompilar**:
  - Feche o SOLIDWORKS completamente antes de executar `Recompilar_Addin.bat`.
- **Google Sheets pediu login**:
  - Para acesso direto por URL ou `.gsheet` sem OAuth, compartilhe a planilha com *"Qualquer pessoa com o link (Leitor)"* — ou salve a planilha em formato `.xlsx` na pasta local sincronizada do Google Drive.

---

## Documentação técnica e manutenção

Para entender a arquitetura interna, estrutura de pastas, armazenamento do vínculo dentro do `.SLDPRT`/`.SLDASM`, ciclo de vida COM e como modificar ou estender o Add-in, consulte **[docs/ARQUITETURA.md](./docs/ARQUITETURA.md)**.
