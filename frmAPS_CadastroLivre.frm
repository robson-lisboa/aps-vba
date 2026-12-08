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
    Set Label = c
End Function

Private Function AddTextBox(ByVal nm As String, ByVal x As Single, ByVal y As Single, ByVal w As Single) As MSForms.TextBox
    Dim c As MSForms.TextBox
    Set c = Me.Controls.Add("Forms.TextBox.1", nm)
    c.Left = x: c.Top = y: c.Width = w: c.Height = 20: c.Font.Size = 9
    Set TextBox = c
End Function

Private Function AddButton(ByVal nm As String, ByVal cap As String, ByVal x As Single, ByVal y As Single, ByVal w As Single) As MSForms.CommandButton
    Dim c As MSForms.CommandButton
    Set c = Me.Controls.Add("Forms.CommandButton.1", nm)
    c.Caption = cap: c.Left = x: c.Top = y: c.Width = w: c.Height = 25: c.Font.Size = 8
    Set Button = c
End Function

Private Sub UserForm_Initialize()
    Me.Caption = "APS - Cadastro flexivel"
    Me.Width = 820: Me.Height = 500: Me.StartUpPosition = 1
    AddLabel "CADASTRAR PRODUTO", 12, 10, 180
    Label "Codigo", 12, 32, 60: Set txtCod = AddTextBox("txtCod", 12, 48, 100)
    Label "Nome do produto", 122, 32, 160: Set txtNomeProd = TextBox("txtNomeProd", 122, 48, 190)
    Set cmdProd = AddButton("cmdProd", "Adicionar produto", 320, 46, 110)
    Label "NOVA MAQUINA / ETAPA", 450, 10, 180
    Label "Nome", 450, 32, 60: Set txtMaqNova = TextBox("txtMaqNova", 450, 48, 180)
    Set cmdMaq = Button("cmdMaq", "Adicionar maquina", 640, 46, 115)

    Label "PARAMETRO POR PROCESSO + PRODUTO + MAQUINA", 12, 88, 400
    Label "Processo", 12, 112, 70: Set txtProc = TextBox("txtProc", 12, 128, 145)
    Label "Codigo do produto", 165, 112, 110: Set txtCodPar = TextBox("txtCodPar", 165, 128, 110)
    Label "Maquina / etapa", 283, 112, 100: Set txtMaqPar = TextBox("txtMaqPar", 283, 128, 140)
    Label "Nome do parametro", 431, 112, 120: Set txtPar = TextBox("txtPar", 431, 128, 150)
    Label "Valor", 589, 112, 50: Set txtValor = TextBox("txtValor", 589, 128, 80)
    Label "Unidade", 677, 112, 55: Set txtUn = TextBox("txtUn", 677, 128, 75)
    Label "Situacao", 12, 157, 60
    Set cboAtivo = Me.Controls.Add("Forms.ComboBox.1", "cboAtivo")
    cboAtivo.Left = 12: cboAtivo.Top = 174: cboAtivo.Width = 100: cboAtivo.Height = 20: cboAtivo.Style = 2
    cboAtivo.AddItem "Ativo": cboAtivo.AddItem "Inativo": cboAtivo.ListIndex = 0
    Set cmdSalvar = Button("cmdSalvar", "Salvar parametro", 125, 171, 115)
    Set cmdNovo = Button("cmdNovo", "Limpar / Novo", 247, 171, 100)
    Set cmdExcluir = Button("cmdExcluir", "Excluir selecionado", 354, 171, 120)
    Set cmdAtualizar = Button("cmdAtualizar", "Atualizar lista", 481, 171, 100)
    Label "REGISTROS CADASTRADOS (selecione um item para editar ou excluir)", 12, 210, 500
    Set lst = Me.Controls.Add("Forms.ListBox.1", "lst")
    lst.Left = 12: lst.Top = 230: lst.Width = 745: lst.Height = 165
    lst.ColumnCount = 7: lst.ColumnWidths = "0 pt;90 pt;90 pt;115 pt;140 pt;90 pt;70 pt"
    Set lblMsg = AddLabel("", 12, 405, 745): lblMsg.Height = 30: lblMsg.WordWrap = True
    Set cmdFechar = Button("cmdFechar", "Fechar", 667, 438, 90)
    AtualizarLista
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
        Aviso "Produto cadastrado e disponivel na lista do APS."
    Else
        Aviso msg, True
    End If
End Sub

Private Sub cmdMaq_Click()
    Dim msg As String
    If APS_CadLivreSalvarMaquina(txtMaqNova.Text, msg) Then
        txtMaqPar.Text = Trim$(txtMaqNova.Text): txtMaqNova.Text = ""
        Aviso "Maquina cadastrada e disponivel na lista do APS."
    Else
        Aviso msg, True
    End If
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
