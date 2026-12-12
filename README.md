# VBA Codes

Excel VBA macros for day-to-day data processing, plus helpers to automate **SAP GUI** from Excel.
Macro names and comments are in Portuguese.

## Repository structure

```
excel/
  colar-em-tabela-filtrada.bas     paste values into a filtered table (visible rows only)
  converter-matriz-em-tabela.bas   convert a cross-tab matrix into a flat table
  filtrar-varios-valores.bas       filter column A by a list of values selected on the sheet
  dividir-celula-em-linhas.bas     split "A/B" cells in column B into two rows
  remover-acentos-e-espacos.bas    remove accents and spaces, change capitalisation (several variants)
  po-item-por-container.bas        list "PO/item" pairs for each container (FUP CNTR sheet)
sap/
  abrir-sap-e-executar.bas         template to open SAP Logon, connect, run a recorded script, close SAP and Excel
  sap-gui-scripting.vbs            standard header of a recorded SAP GUI script
```

## How to use

1. In Excel, press **Alt + F11** to open the VBA editor and insert a new module (**Insert › Module**).
2. Copy the code from the file you need and paste it into the module.
3. Run the macro with **Alt + F8**.

Copy-pasting keeps accented characters (needed by `remover-acentos-e-espacos.bas`); **File › Import**
may not, because the files are saved as UTF-8.

These are snippets rather than ready-made modules: some files contain several versions of the same macro or a
placeholder to fill in (for example `CÓDIGO SAP SCRIPT` in `abrir-sap-e-executar.bas`), and sheet names,
ranges and the SAP connection name must be adapted to your workbook.

## Macros

| File | Macro | What it does |
|---|---|---|
| `colar-em-tabela-filtrada.bas` | `Colar_Tabela_Com_Filtro` | asks for a source and a destination range and pastes values only into visible (unfiltered) rows |
| `converter-matriz-em-tabela.bas` | `ConvertTable` | asks for column labels, row labels, data and an output cell and writes one row per value; based on an ExtendOffice/Kutools snippet |
| `filtrar-varios-valores.bas` | `filt` | applies an AutoFilter on column A with every value of a selected range |
| `dividir-celula-em-linhas.bas` | `extraircaracternovalinha` | for the first 1000 rows, splits cells of column B at `/` and inserts a row for the second part |
| `remover-acentos-e-espacos.bas` | `extraçao` | removes accents, spaces and changes capitalisation in column B (one variant uppercases everything, another capitalises each word) |
| `po-item-por-container.bas` | `Po_Linha` | for each container on sheet `FUP CNTR`, gathers the matching PO/item pairs from `Sheet1` into a single cell |
| `abrir-sap-e-executar.bas` | `main`, `SAP`, `fecharSAP` + helpers | template: `main` turns off alerts/screen updating, calls your macros, then saves and quits Excel; `SAP` opens SAP Logon if needed, connects to the system set in `sSAPConnectionName` (replace the placeholder `NOME_DA_CONEXAO_SAP` with the connection name shown in SAP Logon) and runs the recorded script; `fecharSAP` ends `saplogon.exe`; helpers find the user's SharePoint folder and the active `SAPLMEGUI` (purchase order) screen |
| `sap-gui-scripting.vbs` | — | attaches to the running SAP GUI session (start of any recorded SAP script) |

SAP macros need **SAP GUI scripting** enabled on both the client and the server.
