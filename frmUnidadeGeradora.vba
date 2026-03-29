Option Explicit
Public Lst As ListItem

Private Sub btIncluir_Click()
    Dim mensagem    As String
    
    If txtUnidadeGeradora = "" Then
        Call Notificar("É necessário informar um Nome para Incluir", "I")
        Exit Sub
    End If
    
    If btIncluir.Caption = "Alterar" Then
        L = CLng(lvUnidadeGeradora.SelectedItem.SubItems(9))
        mensagem = "Alterado com sucesso"
        
    Else
        L = P2.Cells(P2.Rows.Count, 1).End(xlUp).Offset(1, 0).Row
        mensagem = "Incluído com Sucesso"
    End If
    
    'UG
    P2.Range("A" & L) = Trim(txtUC)
    'Unidade Geradora
    P2.Range("B" & L) = Trim(txtUnidadeGeradora)
    'QT MÊS
    If txtQtMesMedia = "" Then P2.Range("D" & L) = Empty Else P2.Range("D" & L) = CLng(txtQtMesMedia)
    'Login
    P2.Range("E" & L) = Trim(txtLogin)
    'Senha
    P2.Range("F" & L) = Trim(txtSenha)
     'Acesso
    P2.Range("G" & L) = txtAcesso
    'Detalhe
    P2.Range("H" & L) = txtDetalhe
    'Capacidade
    P2.Range("I" & L) = txtCapacidade
    
    'PROD. MD
    MediaProducao
    
    btLimpar_Click
    Call Notificar(mensagem, "A")
    UserForm_Initialize
    
End Sub

Private Sub btLimpar_Click()
    'UG
    txtUC = Null
    'Unidade Geradora
    txtUnidadeGeradora = Null
    'PROD. MD
    RT_MediaGerada.Caption = ""
    'QT MÊS
    txtQtMesMedia = Null
    'Login
    txtLogin = Null
    'Senha
    txtSenha = Null
    'Acesso
    txtAcesso = Null
    'Detalhe
    txtDetalhe = Null
    'Capacidade
    txtCapacidade = Null
    
    btIncluir.Caption = "Incluir"
    btRemover.Enabled = False
    lvUnidadeGeradora.SelectedItem.Selected = False
End Sub

Private Sub btRemover_Click()
    'obter linha que será removida
    L = lvUnidadeGeradora.SelectedItem.SubItems(9)
    Dim R As String
    R = MsgBox("Confirma Remover o Dado", vbYesNo + vbCritical, "Aviso")
    If R = 6 Then
        P2.Range("A" & L & ":I" & L).Delete Shift:=xlUp
        Call Notificar("Item Removido com Sucesso", "A")
        UserForm_Initialize
        btLimpar_Click
    Else
        btLimpar_Click
    End If
End Sub

Private Sub btSair_Click()
    P1.btGeradora.BackColor = &H8000000F
    P1.btGeradora.ForeColor = RGB(0, 0, 0)
    Unload Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        P1.btGeradora.BackColor = &H8000000F
        P1.btGeradora.ForeColor = RGB(0, 0, 0)
    End If
End Sub


Private Sub lvUnidadeGeradora_Click()
    'UC
    txtUC = lvUnidadeGeradora.SelectedItem
    'Unidade Geradora
    txtUnidadeGeradora = lvUnidadeGeradora.SelectedItem.SubItems(1)
    'Prod MD
    RT_MediaGerada.Caption = Format(lvUnidadeGeradora.SelectedItem.SubItems(2), "#,##0")
    'Qt Mês
    txtQtMesMedia = lvUnidadeGeradora.SelectedItem.SubItems(3)
    'Login
    txtLogin = lvUnidadeGeradora.SelectedItem.SubItems(4)
    'Senha
    txtSenha = lvUnidadeGeradora.SelectedItem.SubItems(5)
    'Acesso
    txtAcesso = lvUnidadeGeradora.SelectedItem.SubItems(6)
    'Detalhe
    txtDetalhe = lvUnidadeGeradora.SelectedItem.SubItems(7)
    'Capacidade
    txtCapacidade = lvUnidadeGeradora.SelectedItem.SubItems(8)
    'Configurar os botões
    btIncluir.Caption = "Alterar"
    btRemover.Enabled = True

End Sub

Private Sub UserForm_Initialize()
    'Cabeçalho do Listview
    With lvUnidadeGeradora
        .Gridlines = True
        .View = lvwReport
        .FullRowSelect = True
        .ColumnHeaders.Clear
        ' UG  Unidade Geradora    PROD. MD    QT MÊS  Login   Senha   ACESSO  Detalhe
        .ColumnHeaders.Add Text:="UG", Width:="50", Alignment:=0
        'Unidade Geradora
        .ColumnHeaders.Add Text:="Unidade Geradora", Width:="230", Alignment:=0
        'Prod MD
        .ColumnHeaders.Add Text:="Prod MD", Width:="0", Alignment:=0
        'Qt Mês
        .ColumnHeaders.Add Text:="Qt Mês", Width:="0", Alignment:=0
        'Login
        .ColumnHeaders.Add Text:="Login", Width:="180", Alignment:=0
        'Senha
        .ColumnHeaders.Add Text:="Senha", Width:="80", Alignment:=0
        'Acesso
        .ColumnHeaders.Add Text:="Acesso", Width:="0", Alignment:=0
        'Detalhe
        .ColumnHeaders.Add Text:="Detalhe", Width:="80", Alignment:=0
        'Capacidade
        .ColumnHeaders.Add Text:="Capacidade", Width:="60", Alignment:=1
        'Endereço no BN
        .ColumnHeaders.Add Text:="End BD", Width:="0", Alignment:=0
    End With
    
    AbastecerLista
    
    P1.btGeradora.BackColor = RGB(0, 0, 240)
    P1.btGeradora.ForeColor = vbWhite
    
    Me.StartUpPosition = 0 ' Define como manual
    Me.Top = 130 ' Distância do topo
    Me.Left = 180 ' Distância da esquerda
    
    
End Sub

Private Sub AbastecerLista()
    L = P2.Cells(P2.Rows.Count, "A").End(xlUp).Row
    If L > 1 Then
         lvUnidadeGeradora.ListItems.Clear
        For A = 2 To L
            With lvUnidadeGeradora
                'UC
                Set Lst = lvUnidadeGeradora.ListItems.Add(Text:=P2.Cells(A, "A"))
                'Unidade Geradora
                Lst.ListSubItems.Add Text:=P2.Cells(A, "B")
                'Prod MD
                Lst.ListSubItems.Add Text:=P2.Cells(A, "C")
                'Qt Mês
                Lst.ListSubItems.Add Text:=P2.Cells(A, "D")
                'Login
                Lst.ListSubItems.Add Text:=P2.Cells(A, "E")
                'Senha
                Lst.ListSubItems.Add Text:=P2.Cells(A, "F")
                'Acesso
                Lst.ListSubItems.Add Text:=P2.Cells(A, "G")
                'Detalhe
                Lst.ListSubItems.Add Text:=P2.Cells(A, "H")
                'Capacidade
                Lst.ListSubItems.Add Text:=P2.Cells(A, "I")
                'Posição no BD
                Lst.ListSubItems.Add Text:=A
            End With
        Next A
        Set Lst = Nothing
    End If
End Sub
