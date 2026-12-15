# -*- coding: utf-8 -*-
"""
Gera um script VBS que cria (ou atualiza) o Excel de análise anual com Power Query
e tabelas dinâmicas no formato do LeitorSaft:
Resumo, Vendas por documento, Motivos Isenção, Vendas por dia, Recapitulativos, Vendas por Produto.

Os dados vêm dos CSV que o conversor grava em <pasta da empresa>\\_dados\\AAAA-MM\\.
"""
import os

from saft_para_excel import PQ_FICHEIROS, PQ_TEXTO, PQ_DATA, CLS_B, CLS_I, limpar_nome

VAL_DOC = (["Invoice.DocumentTotals.TaxPayable", "Invoice.DocumentTotals.NetTotal",
            "Invoice.DocumentTotals.GrossTotal"] + CLS_B + CLS_I)
VAL_RECAP = (["Invoice.DocumentTotals.GrossTotal", "Invoice.DocumentTotals.NetTotal",
              "Invoice.DocumentTotals.TaxPayable"] + CLS_B + CLS_I)
VAL_TM = ["Invoice.Line.BaseLinha", "Invoice.Line.IvaLinha"] + CLS_B + CLS_I
VAL_PROD = ["Invoice.Line.Quantity", "Invoice.Line.CreditAmount", "Invoice.Line.DebitAmount",
            "Invoice.Line.BaseLinha", "Invoice.Line.IvaLinha", "Invoice.Line.BaseISE", "Invoice.Line.BaseRED",
            "Invoice.Line.BaseINT", "Invoice.Line.BaseNOR"]
DIFS = ["DifsBase", "DifsIva"]

# folha, título, consulta, filtros, linhas, valores, célula, estilo
FOLHAS = [
    ("Resumo", "Resumo por tipo documento", "Documentos", ["Ano.Mes", "Invoice.Period"],
     ["Invoice.InvoiceType"], VAL_DOC + DIFS, "B9", "PivotStyleLight27"),
    ("Vendas por documento", "Vendas por documento", "Documentos", ["Ano.Mes"],
     ["Invoice.InvoiceNo", "Invoice.InvoiceType", "Invoice.InvoiceDate", "Dia.Semana", "Invoice.CustomerID"],
     VAL_DOC + DIFS, "B7", "PivotStyleMedium6"),
    ("Motivos Isenção", "Vendas por Motivos Isenção", "TaxasMotivos", ["Ano.Mes", "Invoice.Line.Tax.TaxPercentage"],
     ["Invoice.Line.TaxExemptionReason"], VAL_TM, "B9", "PivotStyleMedium6"),
    ("Vendas por dia", "Vendas por dia", "Documentos", ["Ano.Mes"],
     ["Invoice.InvoiceDate", "Dia.Semana"], VAL_DOC + DIFS, "B7", "PivotStyleMedium6"),
    ("Recapitulativos", "Recapitulativos", "Documentos", ["Ano.Mes"],
     ["Customer.CompanyName", "Customer.CustomerTaxID", "Invoice.CustomerID"], VAL_RECAP, "B7",
     "PivotStyleMedium13"),
    ("Vendas por Produto", "Vendas por Produto", "Produtos", ["Ano.Mes"],
     ["Invoice.Line.ProductCode", "Invoice.Line.ProductDescription"], VAL_PROD, "B7", "PivotStyleMedium6"),
]


def codigo_m(pasta_dados, ano, ficheiro, colunas):
    tipos = []
    for c in colunas:
        if c in PQ_TEXTO:
            t = "type text"
        elif c in PQ_DATA:
            t = "type date"
        elif c == "Invoice.Period" or c == "Invoice.Line.Count":
            t = "Int64.Type"
        else:
            t = "type number"
        tipos.append('{"%s", %s}' % (c, t))
    return (
        'let\n'
        f'    Pasta = "{pasta_dados}",\n'
        f'    Ano = "{ano}",\n'
        '    Origem = Folder.Files(Pasta),\n'
        f'    Filtro = Table.SelectRows(Origem, each [Name] = "{ficheiro}" and '
        'Text.StartsWith(Text.AfterDelimiter(Text.TrimEnd([Folder Path], "\\"), "\\", {0, RelativePosition.FromEnd}), Ano & "-")),\n'
        '    Tabelas = Table.AddColumn(Filtro, "Dados", each Table.PromoteHeaders(Csv.Document([Content], '
        '[Delimiter=";", Encoding=65001, QuoteStyle=QuoteStyle.Csv]), [PromoteAllScalars=true])),\n'
        '    Juntas = Table.Combine(Tabelas[Dados]),\n'
        f'    Tipos = Table.TransformColumnTypes(Juntas, {{{", ".join(tipos)}}}, "en-US")\n'
        'in\n'
        '    Tipos')


def _vbs_str(texto):
    """Texto -> expressão VBScript (aspas duplicadas, quebras de linha com vbCrLf)."""
    partes = texto.replace('"', '""').split("\n")
    return " & vbCrLf & ".join(f'"{p}"' for p in partes)


def _vbs_lista(lst):
    return "Array(" + ", ".join(f'"{x}"' for x in lst) + ")"


def gerar_vbs(pasta_empresa, ano, empresa):
    os.makedirs(pasta_empresa, exist_ok=True)
    pasta_dados = os.path.join(pasta_empresa, "_dados")
    saida = os.path.join(pasta_empresa, f"{limpar_nome(empresa)} - {ano} - Análise.xlsx")
    vbs = os.path.join(pasta_empresa, f"Criar análise {ano}.vbs")

    L = []
    a = L.append
    a("' Cria ou atualiza o Excel de análise anual (Power Query + tabelas dinâmicas).")
    a("' Gerado pelo SAFT_EXCEL. Pode ser executado com duplo clique.")
    a("Option Explicit")
    a("Dim xl, wb, fso, saida, ws, pc, pt, caches")
    a('saida = "' + saida.replace('"', '""') + '"')
    a('Set fso = CreateObject("Scripting.FileSystemObject")')
    a('Set xl = CreateObject("Excel.Application")')
    a("xl.Visible = True")
    a("xl.DisplayAlerts = False")
    a("")
    a("If fso.FileExists(saida) Then")
    a("  ' Já existe: só atualizar os dados (mantém alterações feitas à mão)")
    a("  Set wb = xl.Workbooks.Open(saida)")
    a("  Dim cn")
    a("  For Each cn In wb.Connections")
    a("    On Error Resume Next")
    a("    cn.OLEDBConnection.BackgroundQuery = False")
    a("    On Error GoTo 0")
    a("  Next")
    a("  wb.RefreshAll")
    a("  xl.CalculateUntilAsyncQueriesDone")
    a("  wb.Save")
    a('  MsgBox "Análise atualizada:" & vbCrLf & saida, vbInformation, "SAFT_EXCEL"')
    a("  WScript.Quit")
    a("End If")
    a("")
    a("Set wb = xl.Workbooks.Add")
    for nome, (fich, cols) in PQ_FICHEIROS.items():
        a(f'wb.Queries.Add "{nome}", ' + _vbs_str(codigo_m(pasta_dados, ano, fich, cols)))
    a('Set caches = CreateObject("Scripting.Dictionary")')
    a("")
    a("Function Cache(nome)")
    a("  If Not caches.Exists(nome) Then")
    a("    Dim c")
    a('    Set c = wb.Connections.Add2("Consulta - " & nome, "", '
      '"OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=" & nome & ";Extended Properties=""""", '
      '"SELECT * FROM [" & nome & "]", 2)')
    a("    c.OLEDBConnection.BackgroundQuery = False")
    a("    caches.Add nome, wb.PivotCaches.Create(2, c, 6)")
    a("  End If")
    a("  Set Cache = caches(nome)")
    a("End Function")
    a("")
    a("Sub Tabela(ws, titulo, consulta, filtros, linhas, valores, celula, estilo, nome, um_mes)")
    a("  Dim pt, f, i, df")
    a('  ws.Range("B2").Value = titulo')
    a('  ws.Range("B2").Font.Bold = True')
    a('  ws.Range("B2").Font.Size = 14')
    a("  Set pt = Cache(consulta).CreatePivotTable(ws.Range(celula), nome)")
    a("  pt.ManualUpdate = True")
    a("  For i = 0 To UBound(filtros)")
    a("    pt.PivotFields(filtros(i)).Orientation = 3")
    a("  Next")
    a("  For i = 0 To UBound(linhas)")
    a("    Set f = pt.PivotFields(linhas(i))")
    a("    f.Orientation = 1")
    a("    f.Position = i + 1")
    a("    On Error Resume Next")
    a("    f.Subtotals(1) = False")
    a("    On Error GoTo 0")
    a("  Next")
    a("  For i = 0 To UBound(valores)")
    a('    Set df = pt.AddDataField(pt.PivotFields(valores(i)), "Soma de " & valores(i), -4157)')
    a('    df.NumberFormat = "#,##0.00"')
    a("  Next")
    a("  On Error Resume Next")
    a("  pt.RowAxisLayout 1")
    a("  pt.RepeatAllLabels 2")
    a("  pt.TableStyle2 = estilo")
    a("  pt.ShowDrillIndicators = False")
    a("  On Error GoTo 0")
    a("  pt.ManualUpdate = False")
    a("  If um_mes Then")
    a("    ' muitas linhas: abre filtrado no último mês (mudar no filtro Ano.Mes)")
    a("    On Error Resume Next")
    a("    Set f = pt.PivotFields(filtros(0))")
    a("    f.CurrentPage = f.PivotItems(f.PivotItems.Count).Name")
    a("    On Error GoTo 0")
    a("  End If")
    a("End Sub")
    a("")
    a("Dim n")
    a("n = 0")
    for folha, titulo, cons, filtros, linhas, valores, cel, estilo in FOLHAS:
        a("n = n + 1")
        a("If n = 1 Then")
        a("  Set ws = wb.Worksheets(1)")
        a("Else")
        a("  Set ws = wb.Worksheets.Add(, wb.Worksheets(wb.Worksheets.Count))")
        a("End If")
        a(f'ws.Name = "{folha}"')
        a(f'Tabela ws, "{titulo}", "{cons}", {_vbs_lista(filtros)}, {_vbs_lista(linhas)}, '
          f'{_vbs_lista(valores)}, "{cel}", "{estilo}", "TD_{cons}_{len(L)}", '
          f'{"True" if folha == "Vendas por documento" else "False"}')
        a("ws.Columns.AutoFit")
    a("")
    a("wb.Worksheets(1).Activate")
    a("wb.SaveAs saida, 51")
    a('MsgBox "Análise criada:" & vbCrLf & saida & vbCrLf & vbCrLf & '
      '"Quando houver meses novos, abra o ficheiro e use Dados > Atualizar tudo.", vbInformation, "SAFT_EXCEL"')

    with open(vbs, "w", encoding="cp1252", errors="replace", newline="\r\n") as f:
        f.write("\n".join(L) + "\n")
    return vbs, saida
