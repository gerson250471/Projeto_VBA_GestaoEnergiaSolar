Option Explicit
Public M1               As Integer, M2  As Integer, AN1 As Integer, An2 As Integer, V_kw As Long, V_kwtotal    As Long
Public Lst              As ListItem
Public EndBd            As Long
Public EndLv            As Long
Private Coluna          As Integer

Private Sub btSair_Click()
    P1.btProducao.BackColor = &H8000000F
    P1.btProducao.ForeColor = RGB(0, 0, 0)
    Unload Me
End Sub

Private Sub lvProducaoEnergia_Click()
    Dim Per, Per1   As String
    Dim Vl          As Double
    Dim Cred        As Double
    
    L = P4.Cells(P4.Rows.Count, 1).End(xlUp).Row
    Per = lvProducaoEnergia.SelectedItem
    Vl = 0
    txtAnoMes = Per
    QAlterar.Visible = False
    
    lvUnidadeGeradora.ListItems.Clear
    For A = 2 To L
        Per1 = P4.Cells(A, "A") & "/" & Format(P4.Cells(A, "B"), "00")
        If Per = Per1 Then
            With lvUnidadeGeradora
                'Unidade Geradora
                Set Lst = lvUnidadeGeradora.ListItems.Add(Text:=P4.Cells(A, "D"))
                'Energia Gerada
                Lst.ListSubItems.Add Text:=Format(P4.Cells(A, "E"), "#,##0")
                'Crédito No Período
                Lst.ListSubItems.Add Text:=Format(P4.Cells(A, "F"), "#,##0")
                'End no BD
                Lst.ListSubItems.Add Text:=A
                'Codigo UnidadeGeradora
                Lst.ListSubItems.Add Text:=P4.Cells(A, "C")
            End With
            Vl = Vl + P4.Cells(A, "E")
            Cred = Cred + P4.Cells(A, "F")
        End If
    Next A
    
    rtTotal = Format(Vl, "#,##0")
    RT_CreditoTotal = Format(Cred, "#,##0")
End Sub

Private Sub lvUnidadeGeradora_DblClick()
    On Error Resume Next
    'Variavel para Item Selecionado
    
    Dim Isel  As ListItem
    
        If Not lvUnidadeGeradora.SelectedItem Is Nothing Then
            Set Isel = lvUnidadeGeradora.SelectedItem
            
            QAlterar.Visible = True
            
            With QAlterar
                .Top = Isel.Top + lvUnidadeGeradora.Top
                .Left = lvUnidadeGeradora.ColumnHeaders(2).Left + lvUnidadeGeradora.Left
                .Width = lvUnidadeGeradora.ColumnHeaders(2).Width
                .Height = Isel.Height + 6
                .ZOrder 0
            End With
            
            With txtAlterar
                .Text = Isel.SubItems(2 - 1)
                .SelStart = 0
                .Left = 0
                .Top = 0
                .Width = lvUnidadeGeradora.ColumnHeaders(2).Width
                .Height = lvUnidadeGeradora.SelectedItem.Height + 6
                .SelLength = Len(.Text)
                QAlterar.Visible = True
                QAlterar.ZOrder 0
                .SetFocus
            End With
            
            EndLv = lvUnidadeGeradora.SelectedItem.Index
            EndBd = CLng(lvUnidadeGeradora.SelectedItem.SubItems(3))
            
        End If
    
End Sub

Private Sub txtAlterar_AfterUpdate()
    Dim Qt      As Integer
    Dim Valor   As Double
    Dim Valor2  As Double
    Dim Cred    As Double
    If txtAlterar = lvUnidadeGeradora.SelectedItem.SubItems(1) Then
        Exit Sub
      Else
        If EndBd > 0 Then
            If txtAlterar = "" Then
                P4.Cells(EndBd, 5) = 0
              Else
                P4.Cells(EndBd, 5) = CDbl(txtAlterar)
                Cred = InputBox("INFORMAR CRÉDITO")
                P4.Cells(EndBd, 6) = CDbl(Cred)
                P4.Cells(EndBd, 6).NumberFormat = "#,##0.00"
            End If
            lvUnidadeGeradora.ListItems(EndLv).SubItems(1) = Format(txtAlterar, "#,##0")
            lvUnidadeGeradora.ZOrder 0
          Else
            L = P4.Cells(P4.Rows.Count, 1).End(xlUp).Offset(1, 0).Row
            Qt = lvUnidadeGeradora.ListItems.Count
            For A = 1 To Qt
                'ano
                P4.Cells(L, 1) = Left(txtAnoMes, 4)
                'Mes
                P4.Cells(L, 2) = Right(txtAnoMes, 2)
                'Código
                P4.Cells(L, 3) = CDbl(lvUnidadeGeradora.ListItems(A).ListSubItems(4))
                'Unidade Geradora
                P4.Cells(L, 4) = lvUnidadeGeradora.ListItems(A)
                'Consumo
                If A = EndLv Then
                    P4.Cells(L, 5) = CLng(txtAlterar)
                    lvUnidadeGeradora.SelectedItem.SubItems(1) = Format(txtAlterar, "#,##0")
                    Cred = InputBox("INFORMAR CRÉDITO")
                    P4.Cells(L, 6) = CDbl(Cred)
                    P4.Cells(L, 6).NumberFormat = "#,##0.00"
                    lvUnidadeGeradora.SelectedItem.SubItems(2) = Format(Cred, "#,##0")
                End If
                lvUnidadeGeradora.SelectedItem.SubItems(3) = L
                L = L + 1
            Next A
        End If
    End If
    lvUnidadeGeradora.ZOrder 0
    
    MontarHistorico
    
    CalculoGeracao
    
    rtTotal = Format(Valor, "#,##0")
    ActiveWorkbook.Save
End Sub

Private Sub txtAnoMes_AfterUpdate()
    Dim Qt      As Long
    Dim Vdt1    As Integer, Vdt2    As Integer
    Dim L       As Long, Laux       As Long
    
    If txtAnoMes = "" Then
        UserForm_Initialize
        txtAnoMes.SetFocus
        Exit Sub
    End If
    
    If Len(txtAnoMes) = 6 Then
        Vdt1 = Left(txtAnoMes, 4)
        Vdt2 = Right(txtAnoMes, 1)
    Else
        Vdt1 = Left(txtAnoMes, 4)
        Vdt2 = Right(txtAnoMes, 2)
    End If
    
    If Vdt2 < 1 Or Vdt2 > 12 Then
        MsgBox "Mês inválido"
        txtAnoMes = Null
      ElseIf Vdt1 < 1890 Or Vdt1 > 2060 Then
        MsgBox "Ano inválido"
        txtAnoMes = Null
    End If
    
    Qt = WorksheetFunction.CountIfs(P4.Range("A:A"), Vdt1, P4.Range("B:B"), Vdt2)
    If Qt = 0 Then
        'Buscar no Histórico
        CarregarListaUnidadeGeradora
      Else
        Call CarregarListaUnidadeGeradoraHistorico(Vdt1, Vdt2)
    End If
End Sub

Private Sub txtAnoMes_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    txtAnoMes.MaxLength = 7
    Select Case KeyAscii
        Case 8
        
        Case 48 To 57
            If txtAnoMes.SelStart = 4 Then txtAnoMes.SelText = "/"
        Case Else
            KeyAscii = 0
    End Select
End Sub

Private Sub UserForm_Initialize()
    Dim DT1, DT2, Dt3, Dt4  As Integer
    Dim Per, Per1           As String
    Dim Laux                As Long
    Dim Valor_kvh           As Double
   
    QAlterar.Visible = False
    
    '`Colocar Cabecalho do List View
    With lvUnidadeGeradora
        .Gridlines = True
        .View = lvwReport
        .FullRowSelect = True
        .ColumnHeaders.Clear
        ' Unidade Geradora
        .ColumnHeaders.Add Text:="Unidade Geradora", Width:="250", Alignment:=0
        'Gerado no MÊs
        .ColumnHeaders.Add Text:="Geração", Width:="70", Alignment:=1
        'Crédito
        .ColumnHeaders.Add Text:="Crédito", Width:="70", Alignment:=1
        'Endereço no BN
        .ColumnHeaders.Add Text:="End BD", Width:="0", Alignment:=0
        'Codigo da Unidade Geradora
        .ColumnHeaders.Add Text:="Código UC Geradora", Width:="0", Alignment:=0
    End With

   lvUnidadeGeradora.ListItems.Clear
   MontarHistorico
    
    P1.btProducao.BackColor = RGB(0, 0, 240)
    P1.btProducao.ForeColor = vbWhite
    
    Me.StartUpPosition = 0 ' Define como manual
    Me.Top = 130 ' Distância do topo
    Me.Left = 180 ' Distância da esquerda
    
End Sub

Private Sub CarregarListaUnidadeGeradora()
    On Error GoTo Erro
    
    L = P2.Cells(P2.Rows.Count, 1).End(xlUp).Row
    lvUnidadeGeradora.ListItems.Clear
    For A = 2 To L
        With lvUnidadeGeradora
            ' Unidade Geradora
            Set Lst = lvUnidadeGeradora.ListItems.Add(Text:=P2.Cells(A, 2))
            'Energia Gerada
            Lst.ListSubItems.Add Text:=""
            'Crédito
            Lst.ListSubItems.Add Text:=""
            'Local no bd
            Lst.ListSubItems.Add Text:=""
            'código da unidade
            Lst.ListSubItems.Add Text:=P2.Cells(A, 1)
        End With
    Next A
    Set Lst = Nothing
    
    Exit Sub
Erro:
    Call Notificar("Ocorreu uma falha ao carregar a Lista de unidade Geradora", "R")
End Sub

Private Sub CarregarListaUnidadeGeradoraHistorico(Vdt1, Vdt2)
    On Error GoTo Erro
    Dim DT1, DT2 As Integer
    DT1 = Vdt1
    DT2 = Vdt2
    
    L = P4.Cells(P4.Rows.Count, 1).End(xlUp).Row
    lvUnidadeGeradora.ListItems.Clear
    For A = 2 To L
        If P4.Cells(A, "A") = DT1 And P4.Cells(A, "B") = DT2 Then
            With lvUnidadeGeradora
                ' Unidade Geradora
                Set Lst = lvUnidadeGeradora.ListItems.Add(Text:=P4.Cells(A, "D"))
                'Energia Gerada
                Lst.ListSubItems.Add Text:=P4.Cells(A, "E")
                'Crédito
                Lst.ListSubItems.Add Text:=P4.Cells(A, "F")
                'Local no bd
                Lst.ListSubItems.Add Text:=A
                'código da unidade
                Lst.ListSubItems.Add Text:=P4.Cells(A, "C")
            End With
        End If
    Next A
    Set Lst = Nothing
    
    Exit Sub
Erro:
    Call Notificar("Ocorreu uma falha ao carregar a Lista de unidade Geradora", "R")
End Sub


Private Sub MontarHistorico()
    Dim Laux        As Long
    Dim Per, Per1   As String
    Dim Valor_kwh   As Double
    Dim Cred_KWH    As Double
    Dim Qtd         As Integer
    Dim DT1, DT2    As Integer
    
    'INICIAR AS VARIÁVEIS
    Valor_kwh = 0
    Cred_KWH = 0
    'Limpar Local de Armazenamento da Informação
    P5.Range(P5.Cells(3, "C"), P5.Cells(100, "E")).ClearContents
    
    'Montar Histórico do Consumo
    L = P4.Cells(P4.Rows.Count, 1).End(xlUp).Row
    Laux = 3
    For A = 2 To L
        Per = P4.Cells(A, "A") & "/" & Format(P4.Cells(A, "B"), "00")
        DT1 = P4.Cells(A, "A")
        DT2 = P4.Cells(A, "B")
        
        Qtd = WorksheetFunction.CountIf(P5.Range("C:C"), Per)
        If Qtd = 0 Then
            'PERÍODO
            P5.Cells(Laux, "C") = Per
            'GERAÇÃO
            P5.Cells(Laux, "D") = WorksheetFunction.SumIfs(P4.Range("E:E"), P4.Range("A:A"), DT1, P4.Range("B:B"), DT2)
            'CRÉDITO
            P5.Cells(Laux, "E") = WorksheetFunction.SumIfs(P4.Range("F:F"), P4.Range("A:A"), DT1, P4.Range("B:B"), DT2)
            P5.Range(P5.Cells(Laux, "D"), P5.Cells(Laux, "E")).NumberFormat = "#,##0.00"
            Laux = Laux + 1
          Else
        End If
    Next A
    
    
    'Colocar em ordem decrescente
    Dim Tabela As Range
    
    Set Tabela = P5.Range(P5.Cells(2, "C"), P5.Cells(Laux, "E"))
    
    P5.Sort.SortFields.Clear

    P5.Sort.SortFields.Add Tabela.Columns(1), xlSortOnValues, xlDescending
    P5.Sort.SetRange Tabela
    P5.Sort.Header = xlYes
    P5.Sort.Apply
    
    '`Colocar Cabecalho do List View
    With lvProducaoEnergia
        .Gridlines = True
        .View = lvwReport
        .FullRowSelect = True
        .ColumnHeaders.Clear
        ' Unidade Geradora
        .ColumnHeaders.Add Text:="Período", Width:="60", Alignment:=0
        'Energia Gerada
        .ColumnHeaders.Add Text:="Energia Gerada", Width:="90", Alignment:=1
        'Crédito
        .ColumnHeaders.Add Text:="Crédito", Width:="80", Alignment:=1
    End With
    
    lvProducaoEnergia.ListItems.Clear
    
    For A = 0 To Laux - 2
        With lvProducaoEnergia
            'PERÍODO
            Set Lst = lvProducaoEnergia.ListItems.Add(Text:=P5.Cells(A + 3, "C"))
            'ENERGIA GERADA
            Lst.ListSubItems.Add Text:=Format(P5.Cells(A + 3, "D"), "#,##0")
            'CRÉDITO
            Lst.ListSubItems.Add Text:=Format(P5.Cells(A + 3, "E"), "#,##0")
        End With
    Next A
    
End Sub

Private Sub CalculoGeracao()
    Dim Qt                  As Integer
    Dim Valor, Valor1       As Double
    Dim Cred, Cred1         As Double
    
    Qt = lvUnidadeGeradora.ListItems.Count
    Valor = 0
    Cred = 0
    For A = 1 To Qt
        If lvUnidadeGeradora.ListItems(A).SubItems(1) = "" Then Valor1 = 0 Else Valor1 = CDbl(lvUnidadeGeradora.ListItems(A).SubItems(1))
        If lvUnidadeGeradora.ListItems(A).SubItems(2) = "" Then Cred1 = 0 Else Cred1 = CDbl(lvUnidadeGeradora.ListItems(A).SubItems(2))
        Valor = Valor + Valor1
        Cred = Cred + Cred1
    Next A
    
    rtTotal = Format(Valor, "#,##0")
    RT_CreditoTotal = Format(Cred, "#,##0")
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        P1.btProducao.BackColor = &H8000000F
        P1.btProducao.ForeColor = RGB(0, 0, 0)
    End If
End Sub