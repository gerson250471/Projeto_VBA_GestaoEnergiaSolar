Option Explicit
Public Lst As ListItem

Private Sub btIncluir_Click()
    Dim Nlinha  As Long
    'Validando entrada de dados
    If cbUnidadeGeradora = "" Then
        Call Notificar("É necessário informar uma Unidade Geradora", "I")
        cbUnidadeGeradora.SetFocus
        Exit Sub
    ElseIf txtUC = "" Then
        Call Notificar("É necessário ter o código da Unidade Consumidora", "I")
        txtUC.SetFocus
        Exit Sub
    End If
    
    If btIncluir.Caption = "Alterar" Then
        Nlinha = lvUnidadeConsumidora.SelectedItem.SubItems(13)
        
        Call AdcionarDados(Nlinha)
        
        Call Notificar("Alterado com Sucesso", "A")
        cbUnidadeGeradora_Change
        btLimpar_Click
    Else
        Nlinha = P6.Cells(P6.Rows.Count, 1).End(xlUp).Offset(1, 0).Row
        Call AdcionarDados(Nlinha)
        
        Call Notificar("Incluído com Sucesso", "A")
        cbUnidadeGeradora_Change
        btLimpar_Click
    End If
    
End Sub

Private Sub btLimpar_Click()
    Enc = True
    btIncluir.Caption = "Incluir"
    btRemover.Enabled = False
    
    'UC
    txtUC = Null
    'NOME CLIENTE
    txtCliente = Null
    'Rt (%)
    txtRateio = Null
    'VENC
    txtDiaDoVencimento = Null
    'COD UG
    
    'UNIDADE GERADORA
    
    'QT Mês MD
    txtNQuantMes = Null
    'MÉDIA CONSUMO
    RT_MediaConsumo.Caption = ""
    'REPASSE
    txtRepasse = Null
    'FATOR REPASSE
    txtFatorRepasse = Null
    'Unidade
    txtUnidade = Null
    
    
    RT_STATUS = Null
    RT_STATUS.BackColor = RGB(255, 255, 255)
    
    
    If lvUnidadeConsumidora.ListItems.Count > 0 Then
        lvUnidadeConsumidora.SelectedItem.Selected = False
    End If
    
    txtKwh = Null
    
    Enc = False
End Sub

Private Sub btRemover_Click()
    'obter linha que será removida
    L = lvUnidadeConsumidora.SelectedItem.SubItems(13)
    Dim R As String
    R = MsgBox("Confirma Remover o Dado", vbYesNo + vbCritical, "Aviso")
    If R = 6 Then
        P6.Range("A" & L & ":M" & L).Delete Shift:=xlUp
        Call Notificar("Item Removido com Sucesso", "A")
        cbUnidadeGeradora_Change
        btLimpar_Click
    Else
        btLimpar_Click
    End If
End Sub

Private Sub btSair_Click()
    P1.btUnidadeConsumidora.BackColor = &H8000000F
    P1.btUnidadeConsumidora.ForeColor = vbBlack
    Unload Me
End Sub

Private Sub cbUnidadeGeradora_Change()
    Dim MD_Consumo  As Double
    
    MD_Consumo = 0
    
    If cbUnidadeGeradora.Text = "" Then
        lvUnidadeConsumidora.ListItems.Clear
        btLimpar_Click
        Exit Sub
    End If
    btLimpar_Click
    'Abastecer Listbox
    Cont = WorksheetFunction.CountIf(P6.Range("E:E"), cbUnidadeGeradora.Column(0))
    lvUnidadeConsumidora.ListItems.Clear
    If Cont > 0 Then
        N = 0
        L = P6.Cells(P6.Rows.Count, 1).End(xlUp).Row
        For A = 1 To L
            If P6.Range("E" & A) = CDbl(cbUnidadeGeradora.Column(0)) Then
               '***********************************
               With lvUnidadeConsumidora
                    'UC
                    Set Lst = lvUnidadeConsumidora.ListItems.Add(Text:=P6.Cells(A, "A"))
                    'NOME CLIENTE
                    Lst.ListSubItems.Add Text:=P6.Cells(A, "B")
                    'Rt (%)
                    Lst.ListSubItems.Add Text:=P6.Cells(A, "C")
                    'VENC
                    Lst.ListSubItems.Add Text:=P6.Cells(A, "D")
                    'COD UG
                    Lst.ListSubItems.Add Text:=P6.Cells(A, "E")
                    'QT MD
                    Lst.ListSubItems.Add Text:=P6.Cells(A, "F")
                    'MED REPASSE
                    Lst.ListSubItems.Add Text:=Format(P6.Cells(A, "G"), "#,##0")
                    MD_Consumo = MD_Consumo + P6.Cells(A, "G")
                    'REPASSE
                    Lst.ListSubItems.Add Text:=Format(P6.Cells(A, "H"), "#,##0")
                    'FATOR REPASSE
                    Lst.ListSubItems.Add Text:=P6.Cells(A, "I")
                    'Unidade
                    Lst.ListSubItems.Add Text:=P6.Cells(A, "J")
                    'Status
                    Lst.ListSubItems.Add Text:=P6.Cells(A, "K")
                    'USINA
                    Lst.ListSubItems.Add Text:=P6.Cells(A, "L")
                    'kwh
                    Lst.ListSubItems.Add Text:=P6.Cells(A, "M")
                    'Posição no BD
                    Lst.ListSubItems.Add Text:=A
                End With
               '***********************************
                N = N + 1
                If N = Cont Then
                    Exit For
                End If
            End If
        Next A
        
        Dim Qt As Integer
        Dim Vl  As Double
        Qt = lvUnidadeConsumidora.ListItems.Count
        Vl = 0
        For A = 1 To Qt
            If lvUnidadeConsumidora.ListItems(A).SubItems(2) = "" Then
                Vl = Vl + 0
              Else
                Vl = Vl + lvUnidadeConsumidora.ListItems(A).SubItems(2)
            End If
        Next A
        R_Rateio = Format(Vl, "0.00")
        If Vl > 100 Then
            R_Rateio.BackColor = vbRed
            R_Rateio.ForeColor = vbWhite
        ElseIf Vl < 100 Then
            R_Rateio.BackColor = vbRed
            R_Rateio.ForeColor = vbWhite
        Else
            R_Rateio.BackColor = vbWhite
            R_Rateio.ForeColor = vbBlack
        End If
      Else
        R_Rateio = Null
        R_Rateio.BackColor = vbWhite
        R_Rateio.ForeColor = vbBlack
    End If
   
    R_Md_Consumo = Format(MD_Consumo, "#,##0")
    R_MD_Gerada = Format(cbUnidadeGeradora.Column(3), "#,##0")
End Sub

Private Sub lvunidadeconsumidora_Click()
    If lvUnidadeConsumidora.ListItems.Count = 0 Then
        btLimpar_Click
    Else
        'Configurar os Botões
        btIncluir.Caption = "Alterar"
        btRemover.Enabled = True
        'UC
        txtUC = lvUnidadeConsumidora.SelectedItem
        'NOME CLIENTE
        txtCliente = lvUnidadeConsumidora.SelectedItem.SubItems(1)
        'Rt (%)
        txtRateio = lvUnidadeConsumidora.SelectedItem.SubItems(2)
        'VENC
        txtDiaDoVencimento = lvUnidadeConsumidora.SelectedItem.SubItems(3)
        'QT MD
        txtNQuantMes = lvUnidadeConsumidora.SelectedItem.SubItems(5)
        'MÉDIA CONSUMO
        RT_MediaConsumo.Caption = Format(lvUnidadeConsumidora.SelectedItem.SubItems(6), "#,##0")
        'REPASSE
        txtRepasse = lvUnidadeConsumidora.SelectedItem.SubItems(7)
        'FATOR REPASSE
        txtFatorRepasse = Format(lvUnidadeConsumidora.SelectedItem.SubItems(8), "0.00%")
        'Unidade
        txtUnidade = lvUnidadeConsumidora.SelectedItem.SubItems(9)
        'STATUS
        RT_STATUS = lvUnidadeConsumidora.SelectedItem.SubItems(10)
        If RT_STATUS = "Ativo" Then
            RT_STATUS.BackColor = vbGreen
            RT_STATUS.ForeColor = RGB(0, 0, 0)
          ElseIf RT_STATUS = "Inativo" Then
            RT_STATUS.BackColor = RGB(200, 0, 0)
            RT_STATUS.ForeColor = RGB(255, 255, 255)
          ElseIf RT_STATUS = "Suspenso" Then
            RT_STATUS.BackColor = vbYellow
            RT_STATUS.ForeColor = RGB(0, 0, 0)
        End If
        'kwh
        txtKwh = lvUnidadeConsumidora.SelectedItem.SubItems(12)
        
    End If
End Sub

Private Sub txtDiaDoVencimento_change()
    If txtDiaDoVencimento = "" Then
        Exit Sub
    End If
    If CDbl(txtDiaDoVencimento) > 31 Then
        MsgBox "Dia inválido"
        txtDiaDoVencimento = Null
        txtDiaDoVencimento.SetFocus
    End If
End Sub

Private Sub txtDiaDoVencimento_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    txtDiaDoVencimento.MaxLength = 2
    Select Case KeyAscii
        Case 8
        
        Case 48 To 57
           
        Case Else
            KeyAscii = 0
    End Select
End Sub

Private Sub txtRateio_AfterUpdate()
    If txtRateio > 100 Then
        txtRateio = 100
    End If
End Sub

Private Sub txtRateio_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    txtRateio.MaxLength = 3
    Select Case KeyAscii
        Case 8
        
        Case 48 To 57
           
        Case Else
            KeyAscii = 0
    End Select
End Sub

Private Sub txtUC_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    txtUC.MaxLength = 10
    Select Case KeyAscii
        Case 8
        
        Case 48 To 57
            
        Case Else
            KeyAscii = 0
    End Select
End Sub

Private Sub UserForm_Initialize()
    'Abastecer Combobox
    Enc = True
    L = P2.Cells(P2.Rows.Count, 1).End(xlUp).Row
    If L > 1 Then
        cbUnidadeGeradora.Clear
        For A = 2 To L
            With cbUnidadeGeradora
                .AddItem
                .List(.ListCount - 1, 0) = P2.Range("A" & A)
                .List(.ListCount - 1, 1) = P2.Range("B" & A)
                .List(.ListCount - 1, 2) = A
                .List(.ListCount - 1, 3) = P2.Range("C" & A)
                .List(.ListCount - 1, 4) = P2.Range("H" & A)
                .ColumnCount = 2
                .ColumnWidths = "0;100"
            End With
        Next A
    End If
    
    'Colocar Cabeçalho do listview
    'UC  NOME CLIENTE    Rt (%)  VENC    COD UG  QT MD   MED REPASSE REPASSE UNIDADE STATUS  USINA
    With lvUnidadeConsumidora
        .Gridlines = True
        .View = lvwReport
        .FullRowSelect = True
        .ColumnHeaders.Clear
        'UC
        .ColumnHeaders.Add Text:="UC", Width:="60", Alignment:=0
        'NOME CLIENTE
        .ColumnHeaders.Add Text:="NOME CLIENTE", Width:="380", Alignment:=0
        'Rt (%)
        .ColumnHeaders.Add Text:="RATEIO (%)", Width:="70", Alignment:=2
        'VENC
        .ColumnHeaders.Add Text:="DIA VENCE", Width:="60", Alignment:=2
        'COD UG
        .ColumnHeaders.Add Text:="COD UG", Width:="0", Alignment:=0
        'QT MD
        .ColumnHeaders.Add Text:="QT MD", Width:="0", Alignment:=0
        'MED REPASSE
        .ColumnHeaders.Add Text:="MED REPASSE", Width:="0", Alignment:=0
        'REPASSE
        .ColumnHeaders.Add Text:="REPASSE", Width:="80", Alignment:=1
        'FATOR REPASSE
        .ColumnHeaders.Add Text:="FATOR REPASSE", Width:="80", Alignment:=1
        'UNIDADE
        .ColumnHeaders.Add Text:="UNIDADE", Width:="0", Alignment:=0
        'STATUS
        .ColumnHeaders.Add Text:="STATUS", Width:="0", Alignment:=0
        'USINA
        .ColumnHeaders.Add Text:="UNIDADE", Width:="0", Alignment:=0
        'KWH
        .ColumnHeaders.Add Text:="kwh", Width:="0", Alignment:=0
        'Endereço no BN
        .ColumnHeaders.Add Text:="End BD", Width:="0", Alignment:=0
    End With
    
    'Configurar Status
    RT_STATUS.Clear
    RT_STATUS.AddItem ("Ativo")
    RT_STATUS.AddItem ("Inativo")
    RT_STATUS.AddItem ("Suspenso")
    
    btRemover.Enabled = False
    Enc = False
    
    P1.btUnidadeConsumidora.BackColor = RGB(0, 0, 240)
    P1.btUnidadeConsumidora.ForeColor = vbWhite
    
    Me.StartUpPosition = 0 ' Define como manual
    Me.Top = 130 ' Distância do topo
    Me.Left = 180 ' Distância da esquerda
    
End Sub

Private Sub AdcionarDados(Nlinha)
    Dim L                   As Long
    Dim Qt                  As Integer
    Dim ValorPercentual     As Double
    
    L = CLng(Nlinha)
    ''UC
    P6.Range("A" & L) = CDbl(txtUC)
    'NOME CLIENTE
    P6.Range("B" & L) = Trim(txtCliente)
    'Rt (%)
    P6.Range("C" & L) = CDbl(txtRateio)
    'VENC
    P6.Range("D" & L) = CDbl(txtDiaDoVencimento)
    'COD UG
    P6.Range("E" & L) = CDbl(cbUnidadeGeradora)
    'QT MD
    If txtNQuantMes = "" Or txtNQuantMes = "0" Then
        P6.Range("F" & L) = 0
      Else
        P6.Range("F" & L) = CDbl(txtNQuantMes)
        P6.Range("G" & L) = CDbl(RT_MediaConsumo)
    End If
    'REPASSE
    P6.Range("H" & L) = Trim(txtRepasse)
    'REPASSE UNIDADE STATUS  USINA
    If txtFatorRepasse <> "" Then
        Qt = Len(txtFatorRepasse)
        ValorPercentual = CDbl(Left(txtFatorRepasse, Qt - 1)) / 100
        'FATOR REPASSE
        P6.Range("I" & L) = ValorPercentual
        P6.Range("I" & L).NumberFormat = "0.00%"
    End If
    'Unidade
    P6.Range("J" & L) = Trim(txtUnidade)
    'STATUS
    P6.Range("K" & L) = Trim(RT_STATUS)
    'USINA
    P6.Range("L" & L) = Trim(cbUnidadeGeradora.Column(4))
    'KWH
    P6.Range("M" & L) = CDbl(txtKwh)
    MediaConsumo
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        P1.btUnidadeConsumidora.BackColor = &H8000000F
        P1.btUnidadeConsumidora.ForeColor = RGB(0, 0, 0)
    End If
End Sub

