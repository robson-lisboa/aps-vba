VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmAPS_CadastroLivre
   Caption         =   "Cadastro livre de produtos, maquinas e parametros"
   ClientHeight    =   7200
   ClientWidth     =   10800
   StartUpPosition =   1
End
Attribute VB_Name = "frmAPS_CadastroLivre"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents txtCod As MSForms.TextBox
Private WithEvents txtNomeProd As MSForms.TextBox
Private WithEvents cmdProd As MSForms.CommandButton
Private WithEvents txtMaqNova As MSForms.TextBox
Private WithEvents cmdMaq As MSForms.CommandButton
Private WithEvents cboProdutos As MSForms.ComboBox
Private WithEvents cboMaquinas As MSForms.ComboBox
Private WithEvents cmdRemProd As MSForms.CommandButton
Private WithEvents cmdRemMaq As MSForms.CommandButton
Private WithEvents txtProc As MSForms.TextBox
Private WithEvents txtCodPar As MSForms.TextBox
Private WithEvents txtMaqPar As MSForms.TextBox
Private WithEvents txtPar As MSForms.TextBox
Private WithEvents txtValor As MSForms.TextBox
Private WithEvents txtUn As MSForms.TextBox
Private WithEvents cboAtivo As MSForms.ComboBox
Private WithEvents cmdSalvar As MSForms.CommandButton
Private WithEvents cmdNovo As MSForms.CommandButton
Private WithEvents cmdExcluir As MSForms.CommandButton
Private WithEvents cmdAtualizar As MSForms.CommandButton
Private WithEvents cmdFechar As MSForms.CommandButton
Private WithEvents lst As MSForms.ListBox
Private lblMsg As MSForms.Label
Private mID As Long

Private Function AddLabel(ByVal caption As String, ByVal x As Single, ByVal y As Single, ByVal w As Single) As MSForms.Label
    Dim c As MSForms.Label
    Set c = Me.Controls.Add("Forms.Label.1")
    c.Caption = caption: c.Left = x: c.Top = y: c.Width = w: c.Height = 16
    c.Font.Size = 8
    Set AddLabel = c
End Function

Private Function AddTextBox(ByVal nm As String, ByVal x As Single, ByVal y As Single, ByVal w As Single) As MSForms.TextBox
    Dim c As MSForms.TextBox
    Set c = Me.Controls.Add("Forms.TextBox.1", nm)
    c.Left = x: c.Top = y: c.Width = w: c.Height = 20: c.Font.Size = 9
    Set AddTextBox = c
End Function

Private Function AddButton(ByVal nm As String, ByVal cap As String, ByVal x As Single, ByVal y As Single, ByVal w As Single) As MSForms.CommandButton
    Dim c As MSForms.CommandButton
    Set c = Me.Controls.Add("Forms.CommandButton.1", nm)
    c.Caption = cap: c.Left = x: c.Top = y: c.Width = w: c.Height = 25: c.Font.Size = 8
    Set AddButton = c
End Function

Private Sub UserForm_Initialize()
    Me.Caption = "APS - Cadastro flexivel"
    Me.Width = 820: Me.Height = 520: Me.StartUpPosition = 1

    AddLabel "CADASTRO DE PRODUTOS", 12, 10, 180
    AddLabel "Codigo", 12, 32, 60: Set txtCod = AddTextBox("txtCod", 12, 48, 100)
    AddLabel "Nome do produto", 122, 32, 160: Set txtNomeProd = AddTextBox("txtNomeProd", 122, 48, 190)
    Set cmdProd = AddButton("cmdProd", "Adicionar", 320, 46, 85)
    Set cboProdutos = Me.Controls.Add("Forms.ComboBox.1", "cboProdutos")
    cboProdutos.Left = 12: cboProdutos.Top = 73: cboProdutos.Width = 300: cboProdutos.Height = 20: cboProdutos.Style = 2
    Set cmdRemProd = AddButton("cmdRemProd", "Remover produto selecionado", 320, 71, 175)

    AddLabel "CADASTRO DE MAQUINAS / ETAPAS", 450, 10, 220
    AddLabel "Nome", 450, 32, 60: Set txtMaqNova = AddTextBox("txtMaqNova", 450, 48, 180)
    Set cmdMaq = AddButton("cmdMaq", "Adicionar", 640, 46, 85)
    Set cboMaquinas = Me.Controls.Add("Forms.ComboBox.1", "cboMaquinas")
    cboMaquinas.Left = 450: cboMaquinas.Top = 73: cboMaquinas.Width = 180: cboMaquinas.Height = 20: cboMaquinas.Style = 2
    Set cmdRemMaq = AddButton("cmdRemMaq", "Remover", 640, 71, 85)

    AddLabel "PARAMETRO POR PROCESSO + PRODUTO + MAQUINA", 12, 105, 400
    AddLabel "Processo", 12, 129, 70: Set txtProc = AddTextBox("txtProc", 12, 145, 145)
    AddLabel "Codigo do produto", 165, 129, 110: Set txtCodPar = AddTextBox("txtCodPar", 165, 145, 110)
    AddLabel "Maquina / etapa", 283, 129, 100: Set txtMaqPar = AddTextBox("txtMaqPar", 283, 145, 140)
    AddLabel "Nome do parametro", 431, 129, 120: Set txtPar = AddTextBox("txtPar", 431, 145, 150)
    AddLabel "Valor", 589, 129, 50: Set txtValor = AddTextBox("txtValor", 589, 145, 80)
    AddLabel "Unidade", 677, 129, 55: Set txtUn = AddTextBox("txtUn", 677, 145, 75)
    AddLabel "Situacao", 12, 174, 60
    Set cboAtivo = Me.Controls.Add("Forms.ComboBox.1", "cboAtivo")
    cboAtivo.Left = 12: cboAtivo.Top = 191: cboAtivo.Width = 100: cboAtivo.Height = 20: cboAtivo.Style = 2
    cboAtivo.AddItem "Ativo": cboAtivo.AddItem "Inativo": cboAtivo.ListIndex = 0
    Set cmdSalvar = AddButton("cmdSalvar", "Salvar parametro", 125, 188, 115)
    Set cmdNovo = AddButton("cmdNovo", "Limpar / Novo", 247, 188, 100)
    Set cmdExcluir = AddButton("cmdExcluir", "Excluir parametro", 354, 188, 120)
    Set cmdAtualizar = AddButton("cmdAtualizar", "Atualizar listas", 481, 188, 100)

    AddLabel "PARAMETROS CADASTRADOS (selecione um item para editar ou excluir)", 12, 225, 500
    Set lst = Me.Controls.Add("Forms.ListBox.1", "lst")
    lst.Left = 12: lst.Top = 245: lst.Width = 745: lst.Height = 165
    lst.ColumnCount = 7: lst.ColumnWidths = "0 pt;90 pt;90 pt;115 pt;140 pt;90 pt;70 pt"
    Set lblMsg = AddLabel("", 12, 415, 745): lblMsg.Height = 30: lblMsg.WordWrap = True
    Set cmdFechar = AddButton("cmdFechar", "Fechar", 667, 452, 90)
    AtualizarLista
    AtualizarCadastros
End Sub

Private Sub Aviso(ByVal s As String, Optional ByVal erro As Boolean = False)
    lblMsg.Caption = s
    If erro Then lblMsg.ForeColor = RGB(192, 0, 0) Else lblMsg.ForeColor = RGB(0, 110, 40)
End Sub

Private Sub cmdProd_Click()
    Dim msg As String
    If APS_CadLivreSalvarProduto(txtCod.Text, txtNomeProd.Text, msg) Then
        txtCodPar.Text = Trim$(txtCod.Text)
        txtCod.Text = "": txtNomeProd.Text = ""
        AtualizarCadastros
        Aviso "Produto cadastrado e disponivel na lista do APS."
    Else
        Aviso msg, True
    End If
End Sub

Private Sub cmdMaq_Click()
    Dim msg As String
    If APS_CadLivreSalvarMaquina(txtMaqNova.Text, msg) Then
        txtMaqPar.Text = Trim$(txtMaqNova.Text): txtMaqNova.Text = ""
        AtualizarCadastros
        Aviso "Maquina cadastrada e disponivel na lista do APS."
    Else
        Aviso msg, True
    End If
End Sub

Private Sub cmdRemProd_Click()
    Dim codigo As String, msg As String
    codigo = Trim$(cboProdutos.Value)
    If Len(codigo) = 0 Then Aviso "Selecione um produto cadastrado.", True: Exit Sub
    If MsgBox("Remover o produto " & codigo & "?", vbYesNo + vbQuestion + vbDefaultButton2, "APS") <> vbYes Then Exit Sub
    If APS_CadLivreRemoverProduto(codigo, msg) Then
        txtCodPar.Text = ""
        AtualizarCadastros
        Aviso "Produto removido do cadastro flexivel."
    Else
        Aviso msg, True
    End If
End Sub

Private Sub cmdRemMaq_Click()
    Dim maquina As String, msg As String
    maquina = Trim$(cboMaquinas.Value)
    If Len(maquina) = 0 Then Aviso "Selecione uma maquina/etapa cadastrada.", True: Exit Sub
    If MsgBox("Remover a maquina/etapa " & maquina & "?", vbYesNo + vbQuestion + vbDefaultButton2, "APS") <> vbYes Then Exit Sub
    If APS_CadLivreRemoverMaquina(maquina, msg) Then
        txtMaqPar.Text = ""
        AtualizarCadastros
        Aviso "Maquina/etapa removida do cadastro flexivel."
    Else
        Aviso msg, True
    End If
End Sub

Private Sub AtualizarCadastros()
    Dim c() As String, n() As String, m() As String, i As Long, qtd As Long
    cboProdutos.Clear
    qtd = APS_CadLivreProdutos(c, n)
    For i = 1 To qtd
        cboProdutos.AddItem c(i)
        cboProdutos.List(cboProdutos.ListCount - 1, 0) = c(i)
    Next i
    cboMaquinas.Clear
    qtd = APS_CadLivreMaquinas(m)
    For i = 1 To qtd
        cboMaquinas.AddItem m(i)
    Next i
End Sub

Private Sub cmdSalvar_Click()
    Dim msg As String, idNovo As Long
    idNovo = APS_CadLivreSalvarParametro(mID, txtProc.Text, txtCodPar.Text, txtMaqPar.Text, txtPar.Text, txtValor.Text, txtUn.Text, (cboAtivo.ListIndex = 0), msg)
    If idNovo = 0 Then Aviso msg, True: Exit Sub
    mID = idNovo
    AtualizarLista
    Aviso "Parametro salvo. Ele fica vinculado somente a este processo, produto e maquina."
End Sub

Private Sub cmdNovo_Click()
    mID = 0
    txtProc.Text = "": txtCodPar.Text = "": txtMaqPar.Text = ""
    txtPar.Text = "": txtValor.Text = "": txtUn.Text = ""
    cboAtivo.ListIndex = 0: lst.ListIndex = -1
    Aviso "Novo registro. Preencha os campos e salve."
End Sub

Private Sub cmdExcluir_Click()
    If mID = 0 Then Aviso "Selecione um registro na lista.", True: Exit Sub
    If MsgBox("Excluir definitivamente este parametro?", vbYesNo + vbQuestion + vbDefaultButton2, "APS") <> vbYes Then Exit Sub
    If APS_CadLivreRemoverParametro(mID) Then
        cmdNovo_Click: AtualizarLista: Aviso "Parametro removido."
    Else
        Aviso "Nao foi possivel remover. Atualize a lista.", True
    End If
End Sub

Private Sub cmdAtualizar_Click()
    AtualizarCadastros
    AtualizarLista
    Aviso "Lista atualizada."
End Sub

Private Sub AtualizarLista()
    Dim id() As Long, pr() As String, cd() As String, mq() As String, pa() As String, vl() As String, un() As String, ac() As Boolean
    Dim n As Long, i As Long
    n = APS_CadLivreListar(id, pr, cd, mq, pa, vl, un, ac)
    lst.Clear
    For i = 1 To n
        lst.AddItem CStr(id(i))
        lst.List(lst.ListCount - 1, 1) = pr(i)
        lst.List(lst.ListCount - 1, 2) = cd(i)
        lst.List(lst.ListCount - 1, 3) = mq(i)
        lst.List(lst.ListCount - 1, 4) = pa(i)
        lst.List(lst.ListCount - 1, 5) = vl(i) & " " & un(i)
        lst.List(lst.ListCount - 1, 6) = IIf(ac(i), "Ativo", "Inativo")
    Next i
End Sub

Private Sub lst_Click()
    Dim i As Long, id() As Long, pr() As String, cd() As String, mq() As String, pa() As String, vl() As String, un() As String, ac() As Boolean, n As Long, j As Long
    i = lst.ListIndex
    If i < 0 Then Exit Sub
    mID = CLng(lst.List(i, 0))
    n = APS_CadLivreListar(id, pr, cd, mq, pa, vl, un, ac)
    For j = 1 To n
        If id(j) = mID Then
            txtProc.Text = pr(j): txtCodPar.Text = cd(j): txtMaqPar.Text = mq(j)
            txtPar.Text = pa(j): txtValor.Text = vl(j): txtUn.Text = un(j)
            If ac(j) Then cboAtivo.ListIndex = 0 Else cboAtivo.ListIndex = 1
            Aviso "Registro carregado para edicao."
            Exit For
        End If
    Next j
End Sub

Private Sub cmdFechar_Click()
    Me.Hide
End Sub
