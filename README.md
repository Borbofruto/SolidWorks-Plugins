# SolidWorks-Plugins

Coleção de Add-ins nativos desenvolvidos em C# (.NET Framework 4.8 / COM 64-bit) para estender o fluxo paramétrico e de engenharia no **SOLIDWORKS**.

Todos os plugins deste repositório são compilados localmente com zero dependências externas (sem NuGet, sem Visual Studio obrigatório e sem distribuir DLLs proprietárias da Dassault Systèmes).

---

## Plugins disponíveis

| Plugin | Descrição | Versão testada | Documentação |
| --- | --- | --- | --- |
| **[SwGvlSheetSync](./SwGvlSheetSync)** | Add-in nativo (*Task Pane* + *CommandManager*) para sincronizar Variáveis Globais (GVL) do SOLIDWORKS a partir de abas de planilhas (`.xlsx`, `.ods`, `.gsheet` e Google Sheets), com suporte a atualização em lote de montagens inteiras e avaliador de equações com conversão de unidades (`Evaluates to`). | SOLIDWORKS 2025 SP3.0 | [Manual do Produto](./SwGvlSheetSync/README.md) · [Arquitetura](./SwGvlSheetSync/docs/ARQUITETURA.md) |

---

## Requisitos gerais

- **Windows 10 / 11 (64-bit)** com **.NET Framework 4.8** (nativo no Windows).
- **SOLIDWORKS** instalado localmente (usado automaticamente na compilação das DLLs de Interop oficiais da própria máquina).
- Permissão de **Administrador** apenas no momento de instalar/desinstalar o registro COM (`RegAsm.exe`).

---

## Como começar rápido

1. Clone ou baixe este repositório para uma pasta definitiva no seu PC (ex: `C:\Tools\SolidWorks-Plugins`).
2. Entre na pasta do plugin desejado (ex: `SwGvlSheetSync`).
3. Dê dois cliques em `Instalar_Addin_SolidWorks2025.bat` — ele compila automaticamente e registra o Add-in no SOLIDWORKS.

---

## Licença

Distribuído sob licença [MIT](./LICENSE).
