' =====================================================================
'  LER PLANILHA PRONAF-A2 (CONSULTEC) - so LE, nunca altera a planilha
'  Uso: cscript //nologo planilha.vbs <saida.json> [arquivo.xlsm]
'   - sem arquivo: le a Planilha PRONAF-A2 que esta aberta no Excel
'   - com arquivo: abre uma copia escondida, so leitura, sem macros (testes)
'  Grava um JSON (UTF-8) com cliente, itens, cronograma e dados do parecer.
' =====================================================================
Option Explicit
Dim saida, arqTeste, xl, wb, wbX, sh, proprio, horiz
If WScript.Arguments.Count < 1 Then WScript.Quit 2
saida = WScript.Arguments(0)
arqTeste = ""
If WScript.Arguments.Count > 1 Then arqTeste = WScript.Arguments(1)
proprio = False

If arqTeste <> "" Then
  Set xl = CreateObject("Excel.Application")
  proprio = True
  xl.Visible = False: xl.DisplayAlerts = False
  xl.AutomationSecurity = 3
  On Error Resume Next
  Set wb = xl.Workbooks.Open(arqTeste, 0, True)
  If Err.Number <> 0 Then Termina "{""err"":""Nao consegui abrir o arquivo da planilha.""}"
  On Error GoTo 0
Else
  On Error Resume Next
  Set xl = GetObject(, "Excel.Application")
  On Error GoTo 0
  If IsEmpty(xl) Then Termina "{""err"":""O Excel nao esta aberto. Abra a Planilha PRONAF-A2 do cliente e tente de novo.""}"
  For Each wbX In xl.Workbooks
    If Not IsEmpty(Aba(wbX, "Cliente")) And Not IsEmpty(Aba(wbX, "Cronograma")) Then Set wb = wbX
  Next
  If IsEmpty(wb) Then Termina "{""err"":""Nao achei a Planilha PRONAF-A2 aberta no Excel (abas Cliente e Cronograma).""}"
End If

Dim wsC, wsP, wsCr, wsF, wsS, wsR, wsCap, wsB, wsBR
Set wsC = Aba(wb, "Cliente"): Set wsP = Aba(wb, "Proposta"): Set wsCr = Aba(wb, "Cronograma")
Set wsF = Aba(wb, "CalculoFinanceiro"): Set wsS = Aba(wb, "Sup.Forrageiro"): Set wsR = Aba(wb, "Rel_Receitas")
Set wsCap = Aba(wb, "Cap.Pgto"): Set wsB = Aba(wb, "Bovinos_Leite"): Set wsBR = Aba(wb, "Bov_Leite_Rel")
If IsEmpty(wsP) Then Termina "{""err"":""A planilha aberta nao tem a aba Proposta.""}"

horiz = 10
On Error Resume Next
horiz = CInt(wb.Names("visaoHORIZ").RefersToRange.Value)
If Err.Number <> 0 Or horiz < 1 Or horiz > 30 Then horiz = 10
Err.Clear
On Error GoTo 0

Dim j: j = "{"
j = j & Par("arquivo", Q(wb.Name)) & ","
' ---------- cliente ----------
j = j & Par("nome", Q(T(wsC, "E13"))) & "," & Par("cpf", Q(T(wsC, "E15"))) & "," & Par("rg", Q(T(wsC, "E17"))) & ","
j = j & Par("sexo", Q(T(wsC, "E25"))) & "," & Par("estCivil", Q(T(wsC, "E26"))) & "," & Par("prof", Q(T(wsC, "E28"))) & ","
j = j & Par("ativ", Q(T(wsC, "E29"))) & "," & Par("renda", Q(T(wsC, "E30"))) & ","
j = j & Par("end", Q(T(wsC, "E45"))) & "," & Par("numEnd", Q(T(wsC, "E46"))) & "," & Par("bairro", Q(T(wsC, "E48"))) & ","
j = j & Par("cep", Q(T(wsC, "E49"))) & "," & Par("municipio", Q(T(wsC, "E50"))) & ","
j = j & Par("imovel", Q(T(wsC, "E71"))) & "," & Par("area", Q(T(wsC, "E72"))) & ","
j = j & Par("conj", Q(T(wsC, "E82"))) & "," & Par("conjSexo", Q(T(wsC, "E90"))) & "," & Par("conjProf", Q(T(wsC, "E93"))) & ","
' ---------- proposta ----------
j = j & Par("dataProp", Q(Dt(wsP.Range("E5").Value))) & "," & Par("programa", Q(T(wsP, "E6"))) & ","
j = j & Par("agencia", Q(T(wsP, "E7"))) & "," & Par("regiao", Q(T(wsP, "E8"))) & ","
' itens do Programa de Investimentos (linhas 27 a 62) e a assessoria (linha 69)
Dim r, its, nIt: its = "": nIt = 0
For r = 27 To 62
  If Trim(T(wsP, "D" & r)) <> "" Then
    If nIt > 0 Then its = its & ","
    its = its & "{" & Par("nome", Q(Trim(T(wsP, "D" & r)))) & "," & Par("q", N(wsP.Range("F" & r).Value)) & "," & _
          Par("un", Q(T(wsP, "G" & r))) & "," & Par("total", N(wsP.Range("N" & r).Value)) & "}"
    nIt = nIt + 1
  End If
Next
If Trim(T(wsP, "D69")) <> "" Then
  If nIt > 0 Then its = its & ","
  its = its & "{" & Par("nome", Q(Trim(T(wsP, "D69")))) & "," & Par("ass", "true") & "," & Par("total", N(wsP.Range("N69").Value)) & "}"
End If
j = j & """itens"":[" & its & "],"
' ---------- cronograma: cada item tem 3 linhas (Mes/Ano, %, Valor) e 8 parcelas (J a Q) ----------
Dim cr, nCr, c, ps, nPs, mes, vl: cr = "": nCr = 0
If Not IsEmpty(wsCr) Then
  For r = 13 To 400
    If UCase(Trim(T(wsCr, "H" & r))) = "PARCELA" And Trim(T(wsCr, "D" & r)) <> "" Then
      ps = "": nPs = 0
      For c = 10 To 17
        mes = Trim(wsCr.Cells(r, c).Text): vl = 0
        On Error Resume Next
        vl = CDbl(wsCr.Cells(r + 2, c).Value)
        On Error GoTo 0
        If mes <> "" And vl > 0 Then
          If nPs > 0 Then ps = ps & ","
          ps = ps & "{" & Par("mes", Q(mes)) & "," & Par("valor", N(vl)) & "}"
          nPs = nPs + 1
        End If
      Next
      If nCr > 0 Then cr = cr & ","
      cr = cr & "{" & Par("nome", Q(Trim(T(wsCr, "D" & r)))) & "," & Par("total", N(wsCr.Range("G" & r).Value)) & ",""parcelas"":[" & ps & "]}"
      nCr = nCr + 1
    End If
  Next
End If
j = j & """crono"":[" & cr & "],"
' ---------- financiamento ----------
If Not IsEmpty(wsF) Then
  j = j & Par("prazo", N(wsF.Range("D13").Value)) & "," & Par("carencia", N(wsF.Range("D14").Value)) & "," & Par("juros", N(wsF.Range("D15").Value)) & ","
End If
' ---------- capacidade de pagamento: % de utilizacao (D = Ano 1) e operacoes em ser ----------
Dim lin, emSer: emSer = "false"
If Not IsEmpty(wsCap) Then
  lin = Acha(wsCap, "B", "PERCENTUAL DE UTILIZA", 1, 120)
  If lin > 0 Then j = j & """util"":" & Serie(wsCap, lin, 4, 1, horiz, 100) & ","
  For r = 1 To 120
    If InStr(UCase(T(wsCap, "B" & r)), "EM SER") > 0 Then
      If SomaLinha(wsCap, r, 3, horiz + 1) > 0 Then emSer = "true"
    End If
  Next
End If
j = j & Par("emSer", emSer) & ","
' ---------- receitas (E = Atual, F = Ano 1) ----------
If Not IsEmpty(wsR) Then
  lin = AchaIni(wsR, "D", "TOTAL", 1, 200)
  If lin > 0 Then j = j & """rec"":" & Serie(wsR, lin, 6, 1, horiz, 1) & ","
  lin = AchaIni(wsR, "D", "VACAS", 1, 200)
  j = j & Par("vendaMatrizes", Bo(lin > 0 And SomaLinha(wsR, lin, 5, horiz + 1) > 0)) & ","
  lin = AchaIni(wsR, "D", "GARROTES", 1, 200)
  j = j & Par("vendaGarrotes", Bo(lin > 0 And SomaLinha(wsR, lin, 5, horiz + 1) > 0)) & ","
End If
' ---------- leite e queijo: rotulos no relatorio (Bov_Leite_Rel, col. B); valores na aba Bovinos_Leite
'            (o relatorio copia Bovinos_Leite EU92:HC130 para C99; Ano 1 = coluna EZ, de 5 em 5) ----------
If Not IsEmpty(wsB) And Not IsEmpty(wsBR) Then
  lin = Acha(wsBR, "B", "COMERCIALIZA" & ChrW(199) & ChrW(195) & "O DE LEITE", 90, 140)
  If lin > 0 Then j = j & """leite"":" & Serie(wsB, lin - 99 + 92, 156, 5, horiz, 1) & ","
  lin = Acha(wsBR, "B", "COMERCIALIZA" & ChrW(199) & ChrW(195) & "O DE QUEIJO", 90, 140)
  If lin > 0 Then j = j & """queijo"":" & Serie(wsB, lin - 99 + 92, 156, 5, horiz, 1) & ","
End If
' ---------- suporte forrageiro (E = Atual, F = Ano 1) ----------
Dim fr, nFr, ini, fim, nm: fr = "": nFr = 0
If Not IsEmpty(wsS) Then
  ini = AchaIni(wsS, "D", "COBERTURA VEGETAL", 1, 80)
  fim = AchaIni(wsS, "D", "REBANHO", 1, 120)
  If ini > 0 And fim > ini Then
    For r = ini + 1 To fim - 1
      nm = Trim(T(wsS, "D" & r))
      If nm <> "" Then
        If nFr > 0 Then fr = fr & ","
        fr = fr & "{" & Par("nome", Q(nm)) & "," & Par("a", N(wsS.Range("E" & r).Value)) & ",""v"":" & Serie(wsS, r, 6, 1, horiz, 1) & "}"
        nFr = nFr + 1
      End If
    Next
  End If
  If fim > 0 Then j = j & """rebanho"":" & Serie(wsS, fim, 6, 1, horiz, 1) & ","
End If
j = j & """forrageiro"":[" & fr & "],"
j = j & Par("horiz", horiz) & "}"
Termina j

' ===================== funcoes =====================
Sub Termina(txt)
  Dim st
  Set st = CreateObject("ADODB.Stream")
  st.Type = 2: st.Charset = "utf-8": st.Open
  st.WriteText txt
  st.SaveToFile saida, 2
  st.Close
  If proprio Then
    On Error Resume Next
    If Not IsEmpty(wb) Then wb.Close False
    xl.Quit
    On Error GoTo 0
  End If
  WScript.Quit 0
End Sub

Function Aba(w, nome)
  Dim s
  For Each s In w.Worksheets
    If LCase(Trim(s.Name)) = LCase(nome) Then Set Aba = s: Exit Function
  Next
End Function

' texto como aparece na celula (vazio se der erro)
Function T(ws, cel)
  T = ""
  On Error Resume Next
  T = CStr(ws.Range(cel).Text)
  If Err.Number <> 0 Then T = ""
  On Error GoTo 0
  If Left(T, 1) = "#" Then T = ""
End Function

' numero em formato JSON (ponto decimal), 0 se vazio ou erro
Function N(v)
  N = "0"
  On Error Resume Next
  If IsNumeric(v) And Not IsEmpty(v) Then N = Replace(CStr(CDbl(v)), ",", ".")
  On Error GoTo 0
End Function

Function Dt(v)
  Dt = ""
  On Error Resume Next
  If IsDate(v) Then Dt = Right("0" & Day(v), 2) & "/" & Right("0" & Month(v), 2) & "/" & Year(v)
  On Error GoTo 0
End Function

Function Q(s)
  Dim i, ch, o, k: o = ""
  For i = 1 To Len(s)
    ch = Mid(s, i, 1): k = AscW(ch)
    If ch = """" Then
      o = o & "\"""
    ElseIf ch = "\" Then
      o = o & "\\"
    ElseIf k >= 0 And k < 32 Then
      o = o & " "
    Else
      o = o & ch
    End If
  Next
  Q = """" & o & """"
End Function

' verdadeiro/falso em JSON (CStr daria "Verdadeiro" no Windows em portugues)
Function Bo(x)
  If x Then Bo = "true" Else Bo = "false"
End Function

Function Par(k, v)
  Par = """" & k & """:" & v
End Function

' linha cuja celula da coluna contem o texto
Function Acha(ws, col, txt, r0, r1)
  Dim r: Acha = 0
  For r = r0 To r1
    If InStr(UCase(T(ws, col & r)), UCase(txt)) > 0 Then Acha = r: Exit Function
  Next
End Function

' linha cuja celula da coluna comeca com o texto
Function AchaIni(ws, col, txt, r0, r1)
  Dim r: AchaIni = 0
  For r = r0 To r1
    If Left(UCase(Trim(T(ws, col & r))), Len(txt)) = UCase(txt) Then AchaIni = r: Exit Function
  Next
End Function

' serie de valores de uma linha: n valores a partir da coluna c0, pulando passo colunas, vezes mult
Function Serie(ws, r, c0, passo, qt, mult)
  Dim k, s, v: s = "["
  For k = 0 To qt - 1
    v = 0
    On Error Resume Next
    v = CDbl(ws.Cells(r, c0 + k * passo).Value)
    On Error GoTo 0
    If k > 0 Then s = s & ","
    s = s & N(Round(v * mult, 4))
  Next
  Serie = s & "]"
End Function

Function SomaLinha(ws, r, c0, qt)
  Dim k, v, tot: tot = 0
  For k = 0 To qt - 1
    v = 0
    On Error Resume Next
    v = CDbl(ws.Cells(r, c0 + k).Value)
    On Error GoTo 0
    tot = tot + Abs(v)
  Next
  SomaLinha = tot
End Function
