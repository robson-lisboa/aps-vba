Attribute VB_Name = "modAPS_CadastroLivre"
Option Explicit

' Cadastro flexivel: produtos, maquinas e parametros por processo/produto/maquina.
' Armazenamento no proprio arquivo (Names ocultos), sem SAP e sem alterar operacoes existentes.
Private Const K_PROD As String = "CADL_PROD"
Private Const K_MAQ As String = "CADL_MAQ"
Private Const K_PAR As String = "CADL_PAR"

Private Function Enc(ByVal s As String) As String
    s = Replace(s, "%", "%25")
    s = Replace(s, "|", "%7C")
    s = Replace(s, ";", "%3B")
    s = Replace(s, vbCr, "%0D")
    s = Replace(s, vbLf, "%0A")
    Enc = s
End Function

Private Function Dec(ByVal s As String) As String
    s = Replace(s, "%0A", vbLf)
    s = Replace(s, "%0D", vbCr)
    s = Replace(s, "%3B", ";")
    s = Replace(s, "%7C", "|")
    s = Replace(s, "%25", "%")
    Dec = s
End Function

Private Function Igual(ByVal a As String, ByVal b As String) As Boolean
    Igual = (StrComp(Trim$(a), Trim$(b), vbTextCompare) = 0)
End Function

Public Function APS_CadLivreProdutos(ByRef cod() As String, ByRef nome() As String) As Long
    Dim s As String, a() As String, f() As String, i As Long, n As Long
    s = APS_CfgLer(K_PROD, "")
    ReDim cod(1 To 1): ReDim nome(1 To 1)
    If Len(s) = 0 Then Exit Function
    a = Split(s, ";"): ReDim cod(1 To UBound(a) + 1): ReDim nome(1 To UBound(a) + 1)
    For i = 0 To UBound(a)
        f = Split(a(i), "|")
        If UBound(f) = 1 Then
            If Len(f(0)) > 0 And Len(f(1)) > 0 Then
                n = n + 1: cod(n) = Dec(f(0)): nome(n) = Dec(f(1))
            End If
        End If
    Next i
    APS_CadLivreProdutos = n
End Function

Public Function APS_CadLivreSalvarProduto(ByVal codigo As String, ByVal nome As String, ByRef msg As String) As Boolean
    Dim c() As String, nm() As String, n As Long, i As Long, s As String
    codigo = Trim$(codigo): nome = Trim$(nome)
    If Len(codigo) = 0 Or Len(codigo) > 40 Or Len(nome) = 0 Or Len(nome) > 100 Then msg = "Informe codigo (ate 40 caracteres) e nome (ate 100).": Exit Function
    If InStr(codigo, "|") Or InStr(codigo, ";") Or InStr(nome, "|") Or InStr(nome, ";") Then msg = "Remova os caracteres | e ; dos campos.": Exit Function
    If APS_IndiceProduto(codigo) > 0 Then msg = "Esse codigo ja existe no cadastro do APS.": Exit Function
    n = APS_CadLivreProdutos(c, nm)
    For i = 1 To n
        If Igual(c(i), codigo) Then msg = "Codigo ja cadastrado.": Exit Function
        If Igual(nm(i), nome) Then msg = "Nome ja cadastrado.": Exit Function
    Next i
    s = APS_CfgLer(K_PROD, "")
    If Len(s) > 0 Then s = s & ";"
    s = s & Enc(codigo) & "|" & Enc(nome)
    APS_CfgGravar K_PROD, s
    APS_CadLivreSalvarProduto = True
End Function

' Impede excluir cadastros que ja estejam referenciados em operacoes existentes.
Private Function APS_CadLivreEmUso(ByVal chave As String, ByVal coluna As Long) As Boolean
    Dim ws As Worksheet, ultima As Long, r As Long, valor As String
    On Error GoTo Falha
    Set ws = ThisWorkbook.Worksheets(APS_ABA_OPS)
    ultima = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    If ultima < 2 Then Exit Function
    For r = 2 To ultima
        valor = Trim$(CStr(ws.Cells(r, coluna).Value2))
        If Igual(valor, chave) Then
            APS_CadLivreEmUso = True
            Exit Function
        End If
    Next r
    Exit Function
Falha:
    APS_CadLivreEmUso = True
End Function

Public Function APS_CadLivreRemoverProduto(ByVal codigo As String, ByRef msg As String) As Boolean
    Dim c() As String, nm() As String, n As Long, i As Long, s As String, pars As String, a() As String, f() As String
    n = APS_CadLivreProdutos(c, nm)
    For i = 1 To n
        If Igual(c(i), codigo) Then Exit For
    Next i
    If i > n Then msg = "Produto nao encontrado.": Exit Function
    If APS_CadLivreEmUso(codigo, 1) Then msg = "Nao foi possivel validar as referencias ou o produto esta em uso nas operacoes. Exclusao bloqueada.": Exit Function
    pars = APS_CfgLer(K_PAR, "")
    If Len(pars) > 0 Then
        a = Split(pars, ";")
        For i = 0 To UBound(a)
            f = Split(a(i), "|")
            If UBound(f) >= 3 Then If Igual(Dec(f(2)), codigo) Then msg = "Produto possui parametros vinculados. Remova esses parametros antes.": Exit Function
        Next i
    End If
    For i = 1 To n
        If Not Igual(c(i), codigo) Then
            If Len(s) > 0 Then s = s & ";"
            s = s & Enc(c(i)) & "|" & Enc(nm(i))
        End If
    Next i
    APS_CfgGravar K_PROD, s
    APS_CadLivreRemoverProduto = True
End Function

Public Function APS_CadLivreMaquinas(ByRef maq() As String) As Long
    Dim s As String, a() As String, i As Long, n As Long
    s = APS_CfgLer(K_MAQ, ""): ReDim maq(1 To 1)
    If Len(s) = 0 Then Exit Function
    a = Split(s, ";"): ReDim maq(1 To UBound(a) + 1)
    For i = 0 To UBound(a)
        If Len(a(i)) > 0 Then n = n + 1: maq(n) = Dec(a(i))
    Next i
    APS_CadLivreMaquinas = n
End Function

Public Function APS_CadLivreSalvarMaquina(ByVal nome As String, ByRef msg As String) As Boolean
    Dim m() As String, n As Long, i As Long, s As String
    nome = Trim$(nome)
    If Len(nome) = 0 Or Len(nome) > 80 Then msg = "Informe o nome da maquina (ate 80 caracteres).": Exit Function
    If InStr(nome, "|") Or InStr(nome, ";") Then msg = "Remova os caracteres | e ; do nome.": Exit Function
    n = APS_CadLivreMaquinas(m)
    For i = 1 To n
        If Igual(m(i), nome) Then msg = "Maquina ja cadastrada.": Exit Function
    Next i
    s = APS_CfgLer(K_MAQ, "")
    If Len(s) > 0 Then s = s & ";"
    s = s & Enc(nome)
    APS_CfgGravar K_MAQ, s
    APS_CadLivreSalvarMaquina = True
End Function

Public Function APS_CadLivreRemoverMaquina(ByVal nome As String, ByRef msg As String) As Boolean
    Dim m() As String, n As Long, i As Long, s As String, pars As String, a() As String, f() As String
    n = APS_CadLivreMaquinas(m)
    For i = 1 To n
        If Igual(m(i), nome) Then Exit For
    Next i
    If i > n Then msg = "Maquina nao encontrada.": Exit Function
    If APS_CadLivreEmUso(nome, 4) Then msg = "Nao foi possivel validar as referencias ou a maquina esta em uso nas operacoes. Exclusao bloqueada.": Exit Function
    pars = APS_CfgLer(K_PAR, "")
    If Len(pars) > 0 Then
        a = Split(pars, ";")
        For i = 0 To UBound(a)
            f = Split(a(i), "|")
            If UBound(f) >= 3 Then If Igual(Dec(f(3)), nome) Then msg = "Maquina possui parametros vinculados. Remova esses parametros antes.": Exit Function
        Next i
    End If
    For i = 1 To n
        If Not Igual(m(i), nome) Then
            If Len(s) > 0 Then s = s & ";"
            s = s & Enc(m(i))
        End If
    Next i
    APS_CfgGravar K_MAQ, s
    APS_CadLivreRemoverMaquina = True
End Function

' Registros: id|processo|codigoProduto|maquina|parametro|valor|unidade|ativo(1/0)
Public Function APS_CadLivreListar(ByRef id() As Long, ByRef proc() As String, ByRef cod() As String, _
    ByRef maq() As String, ByRef par() As String, ByRef val() As String, ByRef un() As String, ByRef ativo() As Boolean) As Long
    Dim s As String, a() As String, f() As String, i As Long, n As Long
    s = APS_CfgLer(K_PAR, "")
    ReDim id(1 To 1): ReDim proc(1 To 1): ReDim cod(1 To 1): ReDim maq(1 To 1)
    ReDim par(1 To 1): ReDim val(1 To 1): ReDim un(1 To 1): ReDim ativo(1 To 1)
    If Len(s) = 0 Then Exit Function
    a = Split(s, ";")
    ReDim id(1 To UBound(a) + 1): ReDim proc(1 To UBound(a) + 1): ReDim cod(1 To UBound(a) + 1)
    ReDim maq(1 To UBound(a) + 1): ReDim par(1 To UBound(a) + 1): ReDim val(1 To UBound(a) + 1)
    ReDim un(1 To UBound(a) + 1): ReDim ativo(1 To UBound(a) + 1)
    For i = 0 To UBound(a)
        f = Split(a(i), "|")
        If UBound(f) = 7 And Val(f(0)) > 0 Then
            n = n + 1: id(n) = CLng(Val(f(0))): proc(n) = Dec(f(1)): cod(n) = Dec(f(2))
            maq(n) = Dec(f(3)): par(n) = Dec(f(4)): val(n) = Dec(f(5)): un(n) = Dec(f(6)): ativo(n) = (f(7) = "1")
        End If
    Next i
    APS_CadLivreListar = n
End Function

Public Function APS_CadLivreSalvarParametro(ByVal idReg As Long, ByVal processo As String, ByVal codigo As String, _
    ByVal maquina As String, ByVal parametro As String, ByVal valor As String, ByVal unidade As String, _
    ByVal ativo As Boolean, ByRef msg As String) As Long
    Dim id() As Long, pr() As String, cd() As String, mq() As String, pa() As String, vl() As String, un() As String, ac() As Boolean
    Dim n As Long, i As Long, mx As Long, s As String, idSalvo As Long
    Dim ms() As String, nmq As Long, j As Long, achouMaq As Boolean
    processo = Trim$(processo): codigo = Trim$(codigo): maquina = Trim$(maquina)
    parametro = Trim$(parametro): valor = Trim$(valor): unidade = Trim$(unidade)
    If Len(processo) = 0 Or Len(codigo) = 0 Or Len(maquina) = 0 Or Len(parametro) = 0 Or Len(valor) = 0 Or Len(unidade) = 0 Then
        msg = "Preencha processo, produto, maquina, parametro, valor e unidade.": Exit Function
    End If
    If APS_IndiceProduto(codigo) = 0 Then msg = "Produto nao encontrado no cadastro.": Exit Function
    nmq = APS_Maquinas(ms)
    For j = 1 To nmq
        If Igual(ms(j), maquina) Then achouMaq = True: Exit For
    Next j
    If Not achouMaq Then msg = "Maquina/etapa nao encontrada. Cadastre-a primeiro no topo da tela.": Exit Function
    If Len(processo) > 60 Or Len(parametro) > 60 Or Len(valor) > 80 Or Len(unidade) > 20 Then msg = "Um dos campos excede o limite permitido.": Exit Function
    n = APS_CadLivreListar(id, pr, cd, mq, pa, vl, un, ac)
    For i = 1 To n
        If id(i) > mx Then mx = id(i)
        If id(i) <> idReg And Igual(pr(i), processo) And Igual(cd(i), codigo) And Igual(mq(i), maquina) And Igual(pa(i), parametro) Then
            msg = "Ja existe esse parametro para esta combinacao. Edite o registro existente.": Exit Function
        End If
    Next i
    If idReg > 0 Then
        For i = 1 To n
            If id(i) = idReg Then Exit For
        Next i
        If i > n Then msg = "Registro nao encontrado. Atualize a lista.": Exit Function
        id(i) = idReg
    Else
        n = n + 1: ReDim Preserve id(1 To n): ReDim Preserve pr(1 To n): ReDim Preserve cd(1 To n)
        ReDim Preserve mq(1 To n): ReDim Preserve pa(1 To n): ReDim Preserve vl(1 To n): ReDim Preserve un(1 To n): ReDim Preserve ac(1 To n)
        i = n: id(i) = mx + 1
    End If
    pr(i) = processo: cd(i) = codigo: mq(i) = maquina: pa(i) = parametro: vl(i) = valor: un(i) = unidade: ac(i) = ativo
    idSalvo = id(i)
    For i = 1 To n
        If Len(s) > 0 Then s = s & ";"
        s = s & CStr(id(i)) & "|" & Enc(pr(i)) & "|" & Enc(cd(i)) & "|" & Enc(mq(i)) & "|" & Enc(pa(i)) & "|" & Enc(vl(i)) & "|" & Enc(un(i)) & "|" & IIf(ac(i), "1", "0")
    Next i
    APS_CfgGravar K_PAR, s
    APS_CadLivreSalvarParametro = idSalvo
End Function

Public Function APS_CadLivreRemoverParametro(ByVal idReg As Long) As Boolean
    Dim id() As Long, pr() As String, cd() As String, mq() As String, pa() As String, vl() As String, un() As String, ac() As Boolean
    Dim n As Long, i As Long, s As String
    n = APS_CadLivreListar(id, pr, cd, mq, pa, vl, un, ac)
    For i = 1 To n
        If id(i) = idReg Then Exit For
    Next i
    If i > n Then Exit Function
    For i = 1 To n
        If id(i) <> idReg Then
            If Len(s) > 0 Then s = s & ";"
            s = s & CStr(id(i)) & "|" & Enc(pr(i)) & "|" & Enc(cd(i)) & "|" & Enc(mq(i)) & "|" & Enc(pa(i)) & "|" & Enc(vl(i)) & "|" & Enc(un(i)) & "|" & IIf(ac(i), "1", "0")
        End If
    Next i
    APS_CfgGravar K_PAR, s
    APS_CadLivreRemoverParametro = True
End Function

Public Sub APS_CadastroLivreAbrir()
    frmAPS_CadastroLivre.Show
End Sub
