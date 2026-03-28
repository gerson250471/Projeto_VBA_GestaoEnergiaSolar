Option Explicit
'Variáveis do Sistema
Public L            As Double, LT       As Double, A    As Double, B        As Double
Public N            As Double, Cont     As Double, Cod  As Double, UCBenef  As String
Public Vl1          As Double, Vl2      As Double, Vl3  As Double, Vl4      As Double
Public Vl5          As Double, Vl6      As Double, Vl7  As Double, Lrel     As Long
Public Enc          As Boolean, Ano     As Long, Mes    As Integer, Rel()
Public ID01         As Double, ID02     As Double, ID03 As Double, ID04     As Double
Public ID05         As Double, ID06     As Double, ID07 As Double, DescMes  As String
Public Qtescolhido  As Long, ContSelec  As Long, CdEs   As String, CdRf     As String
Public VL8          As Double, ID08     As Double, ID09 As Double, ID10     As Double
Public N1           As String, N2       As String, N3   As String, N4       As String

Sub AbrirFormulário()
Dim N As String
  N = InputBox("1- Consumo" _
                & Chr(10) & "2- Produção" _
                & Chr(10) & "3- Relatório" _
                & Chr(10) & "4- Unidade Geradora" _
                & Chr(10) & "5- Unidade Consumidora", "Escolher o Formulário a ser aberto:")
  Select Case N
    Case 1
        frmConsumo.Show
    Case 2
        frmProducao.Show
    Case 3
        frmRelatorio.Show
    Case 4
        frmUnidadeGeradora.Show
    Case 5
        frmUnidadeConsumidora.Show
    Case Else
        If N <> "" Then
            MsgBox "Não consta a opção escolhida", vbCritical, "Abertura"
        End If
  End Select
End Sub

Sub TelaSistema()
    With Application
        .ScreenUpdating = False
        .EnableEvents = False
        .ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"",False)"
        .DisplayFormulaBar = False
        .DisplayStatusBar = False
        With ActiveWindow
            .DisplayHorizontalScrollBar = False
            .DisplayVerticalScrollBar = False
            .DisplayWorkbookTabs = False
            .DisplayHeadings = False
            .DisplayGridlines = False
        End With
        .ScreenUpdating = True
        .EnableEvents = True
    End With
End Sub
Sub TelaNormal()
    With Application
        .ScreenUpdating = False
        .EnableEvents = False
        .ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"",True)"
        .DisplayFormulaBar = True
        .DisplayStatusBar = True
        .Caption = ""
        With ActiveWindow
            .DisplayHorizontalScrollBar = True
            .DisplayVerticalScrollBar = True
            .DisplayWorkbookTabs = True
            .DisplayHeadings = True
            .DisplayGridlines = True
        End With
        .ScreenUpdating = True
        .EnableEvents = True
    End With
End Sub

Sub MediaConsumo()
    Dim L           As Long, Laux       As Long, A As Long, B As Long
    Dim Qt          As Long, Np         As Long
    Dim Tot         As Double, Nmes     As Long
    Dim Cliente     As String, Cliente1 As String
    
    L = P6.Cells(P6.Rows.Count, 1).End(xlUp).Row
    Laux = P0.Cells(P0.Rows.Count, 1).End(xlUp).Row
    Tot = 0
    Np = 0
    For A = 2 To L
        Cliente = P6.Cells(A, "A")
        Nmes = P6.Cells(A, "G")
        For B = Laux To 2 Step -1
            Cliente1 = P0.Cells(B, "D")
            If Cliente1 = Cliente Then
                If P0.Cells(B, "I") > 0 Then
                    Tot = Tot + P0.Cells(B, "I")
                    Np = Np + 1
                    If Np = Nmes Then
                        Exit For
                    End If
                End If
            End If
        Next B
        If Np > 0 Then
            P6.Cells(A, "G") = Round(Tot / Np, 0)
            Tot = 0
            Np = 0
          Else
            Tot = 0
            Np = 0
        End If
    Next A
End Sub

Sub MediaProducao()
    Dim L           As Long, Laux       As Long, A As Long, B As Long
    Dim Qt          As Long, Np         As Long
    Dim Tot         As Double, Nmes     As Long
    Dim Cliente     As String, Cliente1 As String
    
    L = P2.Cells(P2.Rows.Count, "A").End(xlUp).Row
    Laux = P4.Cells(P4.Rows.Count, "A").End(xlUp).Row
    Tot = 0
    Np = 0
    For A = 2 To L
        Cliente = P2.Cells(A, "A")
        Nmes = P2.Cells(A, "D")
        For B = Laux To 2 Step -1
            Cliente1 = P4.Cells(B, 3)
            If Cliente1 = Cliente Then
                Tot = Tot + P4.Cells(B, 5)
                Np = Np + 1
                If Np = Nmes Then
                    Exit For
                End If
            End If
        Next B
        If Np > 0 Then
            P2.Cells(A, 3) = Round(Tot / Np, 0)
            P2.Cells(A, 3).NumberFormat = "#,##0"
            Tot = 0
            Np = 0
        End If
    Next A
End Sub

Private Sub OrdenarUnidadeGeradora()
    Dim Tabela As Range
    Dim L   As Long
    Dim C   As Long
    
    'Unidade Geradora
    L = P2.Cells(P2.Rows.Count, 1).End(xlUp).Row
    
    Set Tabela = P2.Range(P2.Cells(1, 1), P2.Cells(L, 3))
    
    P2.Sort.SortFields.Clear

    P2.Sort.SortFields.Add Tabela.Columns(2), xlSortOnValues, xlAscending
    P2.Sort.SetRange Tabela
    P2.Sort.Header = xlYes
    P2.Sort.Apply
    
    'Unidade Beneficiária
    L = P6.Cells(P6.Rows.Count, 1).End(xlUp).Row
    
    Set Tabela = P6.Range(P6.Cells(1, 1), P6.Cells(L, 8))
    
    P6.Sort.SortFields.Clear

    P6.Sort.SortFields.Add Tabela.Columns(7), xlSortOnValues, xlAscending
    P6.Sort.SetRange Tabela
    P6.Sort.Header = xlYes
    P6.Sort.Apply
    
End Sub

Sub MontarComboPeríodo()
    Dim Dt1         As Integer
    Dim Dt2         As Integer
    Dim Dtmontada   As String
    Dim Qt          As Integer
    Dim L           As Long
    Dim Laux        As Long
    Dim A           As Long
    Dim Tabela      As Range
    
    L = P0.Cells(P0.Rows.Count, "A").End(xlUp).Row
    For A = 2 To L
        Dt1 = P0.Cells(A, "A")
        Dt2 = P0.Cells(A, "B")
        Dtmontada = Dt1 & "/" & Format(Dt2, "00")
        Qt = WorksheetFunction.CountIf(P5.Range("A:A"), Dtmontada)
        If Qt = 0 Then
            Laux = P5.Cells(P5.Rows.Count, "A").End(xlUp).Offset(1, 0).Row
            P5.Cells(Laux, "A") = Dtmontada
        End If
    Next A
    'Verificar se existe mês atual
    Dt1 = Year(Date)
    Dt2 = Month(Date)
    Dtmontada = Dt1 & "/" & Format(Dt2, "00")
    Qt = WorksheetFunction.CountIf(P5.Range("A:A"), Dtmontada)
    If Qt = 0 Then
        Laux = P5.Cells(P5.Rows.Count, "A").End(xlUp).Offset(1, 0).Row
        P5.Cells(Laux, "A") = Dtmontada
    End If
    Laux = P5.Cells(P5.Rows.Count, "A").End(xlUp).Row
    'Colocar em Ordem Descrescente
    Set Tabela = P5.Range(P5.Cells(1, "A"), P5.Cells(Laux, "A"))
    
    P5.Sort.SortFields.Clear

    P5.Sort.SortFields.Add Tabela.Columns(1), xlSortOnValues, xlDescending
    P5.Sort.SetRange Tabela
    P5.Sort.Header = xlYes
    P5.Sort.Apply
    
End Sub

Sub Notificar(mensagem, Cor)

    '***************************************
    '*  R: Reprovação
    '*  A: Aprovação
    '*  I: Informativo
    '***************************************
    
    frmAviso.Notificacao = mensagem
    Beep
    frmAviso.Show
    frmAviso.Notificacao.Font.Bold = True
    If Cor = "R" Then
        frmAviso.RT01.Visible = True
        frmAviso.Notificacao.ForeColor = RGB(255, 255, 255)
        frmAviso.BackColor = RGB(255, 0, 0)
      ElseIf Cor = "A" Then
        frmAviso.RT03.Visible = True
        frmAviso.Notificacao.ForeColor = RGB(0, 0, 255)
        frmAviso.BackColor = RGB(0, 255, 0)
      ElseIf Cor = "I" Then
        frmAviso.RT02.Visible = True
        frmAviso.Notificacao.ForeColor = RGB(0, 0, 0)
        frmAviso.BackColor = RGB(255, 201, 14)
    End If
    Application.Wait (Now + TimeValue("00:00:04"))
    Unload frmAviso
End Sub

Sub GerarRateioConsumo()
    Dim Consumo         As Double
    Dim SomaConsumo     As Double
    Dim SomaRateio      As Double
    Dim Laux            As Long
    Dim Usina           As Long
    Dim Tit             As String
    Dim Prim, Ulti      As Long
    
    'Criar Lista
    L = 2
    Laux = 2
    N = 0
    While P6.Cells(L, "A") <> ""
        'SOMA CONSUMO
        SomaConsumo = WorksheetFunction.SumIfs(P6.Range("H:H"), P6.Range("E:E"), P6.Cells(L, "E"))
        'UG
        P5.Cells(Laux, "G") = P6.Cells(L, "E")
        'ENCONTRAR USINA
        Usina = P6.Cells(L, "E")
        N = 2
        While P2.Cells(N, "A") <> Usina
            N = N + 1
        Wend
        'USINA
        P5.Cells(Laux, "L") = P2.Cells(N, "H")
        'UC
        P5.Cells(Laux, "H") = P6.Cells(L, "A")
        'CONSUMO
        P5.Cells(Laux, "I") = P6.Cells(L, "H")
        'ANTERIOR
        P5.Cells(Laux, "J") = P6.Cells(L, "C")
        P5.Cells(Laux, "J").NumberFormat = "0"
        'NOVO
        P5.Cells(Laux, "K") = Round(P6.Cells(L, "H") * 100 / SomaConsumo, 0)
        P5.Cells(Laux, "K").NumberFormat = "0"
        L = L + 1
        Laux = Laux + 1
    Wend
    
    N = Laux - 1
    
    'ORDENAR
    Dim Tabela      As Range
    Set Tabela = P5.Range(P5.Cells(1, "G"), P5.Cells(N, "L"))
    
    P5.Sort.SortFields.Clear

    P5.Sort.SortFields.Add Tabela.Columns(6), xlSortOnValues, xlAscending
    P5.Sort.SortFields.Add Tabela.Columns(3), xlSortOnValues, xlDescending
    P5.Sort.SetRange Tabela
    P5.Sort.Header = xlYes
    P5.Sort.Apply
    
    'Limpar Local do Relatório
    P9.Range("A1:AA5000").Clear
    P9.Range("A1:AA5000").RowHeight = 15
    
    'MONTAR O RELATÓRIO
    L = 2
    Laux = 2
    Tit = ""
    SomaRateio = 0
    
    'GERAR RELATÓRIO
    For A = 2 To N
        If A = 2 Then
            'Gerar os Relatórios
            P9.Cells(Laux, "B") = "Relatório de Rateio Gerado em " & Date
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Merge
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Font.Bold = True
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Font.Size = 20
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Borders.LineStyle = 1
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).RowHeight = 22
            Laux = Laux + 2
            Tit = P5.Cells(A, "L")
            P9.Cells(Laux, "B") = Tit
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Merge
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Font.Bold = True
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Font.Color = vbWhite
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Interior.Color = vbBlue
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Borders.LineStyle = 1
            Laux = Laux + 1
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).RowHeight = 4
            Laux = Laux + 1
            'Colocar Nomes Coluna da Tabel
            P9.Cells(Laux, "B") = "UC"
            P9.Cells(Laux, "C") = "CONSUMO"
            P9.Cells(Laux, "D") = "ANTERIOR"
            P9.Cells(Laux, "E") = "NOVO"
            P9.Cells(Laux, "F") = "ENDEREÇO"
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Font.Bold = True
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Font.Color = vbWhite
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Interior.Color = vbBlue
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Borders.LineStyle = 1
            Laux = Laux + 1
            
            Prim = Laux
            'UC
            P9.Cells(Laux, "B") = P5.Cells(A, "H")
            'CONSUMO
            P9.Cells(Laux, "C") = P5.Cells(A, "I")
            
            'ANTERIOR
            P9.Cells(Laux, "D") = P5.Cells(A, "J")
            P9.Cells(Laux, "D").NumberFormat = "#,##0"
            'NOVO
            P9.Cells(Laux, "E") = P5.Cells(A, "K")
            P9.Cells(Laux, "E").NumberFormat = "#,##0"
            SomaRateio = P5.Cells(A, "K") + SomaRateio
            'ENCONTRAR O ENDEREÇO
            'ENCONTRAR USINA
            Usina = P5.Cells(A, "H")
            L = 2
            While P6.Cells(L, "A") <> Usina
                L = L + 1
            Wend
            P9.Cells(Laux, "F") = P6.Cells(L, "B")
            'COLOCAR BORDA
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Borders.LineStyle = 1
            If Laux Mod 2 = 0 Then
                P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Interior.Color = vbWhite
              Else
                P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Interior.Color = RGB(220, 220, 220)
            End If
            Laux = Laux + 1
          ElseIf P5.Cells(A, "l") = Tit Then
            'UC
            P9.Cells(Laux, "B") = P5.Cells(A, "H")
            'CONSUMO
            P9.Cells(Laux, "C") = P5.Cells(A, "I")
            
            'ANTERIOR
            P9.Cells(Laux, "D") = P5.Cells(A, "J")
            P9.Cells(Laux, "D").NumberFormat = "#,##0"
            'NOVO
            P9.Cells(Laux, "E") = P5.Cells(A, "K")
            P9.Cells(Laux, "E").NumberFormat = "#,##0"
            SomaRateio = P5.Cells(A, "K") + SomaRateio
            'ENCONTRAR O ENDEREÇO
            'ENCONTRAR USINA
            Usina = P5.Cells(A, "H")
            L = 2
            While P6.Cells(L, "A") <> Usina
                L = L + 1
            Wend
            P9.Cells(Laux, "F") = P6.Cells(L, "B")
            'COLOCAR BORDA
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Borders.LineStyle = 1
            If Laux Mod 2 = 0 Then
                P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Interior.Color = vbWhite
              Else
                P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Interior.Color = RGB(220, 220, 220)
            End If
            Laux = Laux + 1
          Else
            Ulti = Laux - 1
            If SomaRateio > 100 Then
                P9.Cells(Ulti, "E") = P9.Cells(Prim, "E") - (SomaRateio - 100)
              ElseIf SomaRateio < 100 Then
                P9.Cells(Prim, "E") = P9.Cells(Prim, "E") + (100 - SomaRateio)
            End If
            SomaRateio = 0
            Laux = Laux + 1
            Tit = P5.Cells(A, "L")
            P9.Cells(Laux, "B") = Tit
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Merge
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Font.Bold = True
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Font.Color = vbWhite
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Interior.Color = vbBlue
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Borders.LineStyle = 1
            Laux = Laux + 1
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).RowHeight = 4
            Laux = Laux + 1
            'Colocar Nomes Coluna da Tabel
            P9.Cells(Laux, "B") = "UC"
            P9.Cells(Laux, "C") = "CONSUMO"
            P9.Cells(Laux, "D") = "ANTERIOR"
            P9.Cells(Laux, "E") = "NOVO"
            P9.Cells(Laux, "F") = "ENDEREÇO"
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Font.Bold = True
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Font.Color = vbWhite
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Interior.Color = vbBlue
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Borders.LineStyle = 1
            Laux = Laux + 1
            
            Prim = Laux
            'UC
            P9.Cells(Laux, "B") = P5.Cells(A, "H")
            'CONSUMO
            P9.Cells(Laux, "C") = P5.Cells(A, "I")
            
            'ANTERIOR
            P9.Cells(Laux, "D") = P5.Cells(A, "J")
            P9.Cells(Laux, "D").NumberFormat = "#,##0"
            'NOVO
            P9.Cells(Laux, "E") = P5.Cells(A, "K")
            P9.Cells(Laux, "E").NumberFormat = "#,##0"
            SomaRateio = P5.Cells(A, "K") + SomaRateio
            'ENCONTRAR O ENDEREÇO
            'ENCONTRAR USINA
            Usina = P5.Cells(A, "H")
            L = 2
            While P6.Cells(L, "A") <> Usina
                L = L + 1
            Wend
            P9.Cells(Laux, "F") = P6.Cells(L, "B")
            'COLOCAR BORDA
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Borders.LineStyle = 1
            If Laux Mod 2 = 0 Then
                P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Interior.Color = vbWhite
              Else
                P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Interior.Color = RGB(220, 220, 220)
            End If
            Laux = Laux + 1
        End If
    Next A
End Sub
