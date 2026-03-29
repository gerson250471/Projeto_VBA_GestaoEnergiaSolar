Option Explicit
Public CodUCbd      As String
Public CodUCfrm     As String

Private Sub btGerar_Click()
    'R E L A T Ó R I O   F I N A N C E I R O
    Dim DT1, DT2, A, Qt As Long
    Dim L, Laux, Lrel   As Long
    Dim Lst()           As Variant
    Dim Dt3             As String
    Dim SomaP, SomaT    As Double
    Dim VlP             As Double
    Dim VlT             As Double
    Dim Larq            As Double
    Dim QtRel           As Long
    Dim TitRel          As String
    
    'Limpar Local do Relatório
    P5.Range("N2:AA5000").Clear
    P9.Range("A1:AA5000").Clear
    P9.Range("A1:AA5000").RowHeight = 15
    
    'Montar Lista a ser Gerada
    L = P6.Cells(P6.Rows.Count, "A").End(xlUp).Row
    Qt = WorksheetFunction.CountIf(P6.Range("H:H"), "FINANCEIRO")
    ReDim Lst(Qt, 12)
    Qt = 0
    For A = 2 To L
        If P6.Cells(A, "H") = "FINANCEIRO" Then
            'UNIDADE
            Lst(Qt, 0) = P6.Cells(A, "J")
            'UC
            Lst(Qt, 1) = P6.Cells(A, "A")
            'ENDEREÇO PARA DETALHE
            Lst(Qt, 2) = P6.Cells(A, "B")
            'GERADORA
            Lst(Qt, 3) = P6.Cells(A, "E")
            Qt = Qt + 1
        End If
    Next A
    
    L = P0.Cells(P0.Rows.Count, "A").End(xlUp).Row
    DT1 = CLng(Left(cbPeriodoRelatorio, 4))
    DT2 = CLng(Right(cbPeriodoRelatorio, 2))
    QtRel = Qt
    For A = 0 To QtRel
        For B = L To 2 Step -1
            If P0.Cells(B, "A") = DT1 And P0.Cells(B, "B") = DT2 And P0.Cells(B, "D") = Lst(A, 1) Then
                'CRÉDITO GERADO
                Lst(A, 4) = P0.Cells(B, "M")
                'VALOR KWH
                Lst(A, 5) = P0.Cells(B, "K")
                'TOTAL
                Lst(A, 6) = P0.Cells(B, "L")
                'VENCIMENTO
                Lst(A, 7) = P0.Cells(B, "C")
                'VALOR REPASSE
                Lst(A, 8) = WorksheetFunction.RoundUp(P0.Cells(B, "L"), 0)
                Exit For
            End If
        Next B
    Next A
    'COLOCAR NUMERO DA UNIDADE
    L = 2
    For A = 0 To QtRel
        If P2.Cells(L, "B") = "UG O7" Then Stop
        While P2.Cells(L, "A") <> Lst(A, 3)
            L = L + 1
        Wend
        Lst(A, 9) = P2.Cells(L, "H")
        L = 2
    Next A
    
    'COLOCAR DADOS GERADOS NA PLANILHA E ORDENAR
    L = 2
    For A = 0 To QtRel
        For Laux = 0 To 9
            P5.Cells(L, Laux + 14) = Lst(A, Laux)
        Next Laux
        L = L + 1
    Next A
    
    'ORDENAR OS DADOS
    Dim Tabela As Range
    
    L = P5.Cells(P5.Rows.Count, "O").End(xlUp).Row
    Set Tabela = P5.Range(P5.Cells(1, "N"), P5.Cells(L, "W"))
    
    P5.Sort.SortFields.Clear

    P5.Sort.SortFields.Add Tabela.Columns(10), xlSortOnValues, xlAscending
    P5.Sort.SortFields.Add Tabela.Columns(2), xlSortOnValues, xlAscending
    P5.Sort.SetRange Tabela
    P5.Sort.Header = xlYes
    P5.Sort.Apply
    'MONTAR O RELATÓRIO
    Laux = 2
    Larq = 2
    TitRel = ""
    VlT = 0
    For Laux = 2 To L
        If P5.Cells(Laux, "T") > 0 Then
            If Laux = 2 Then
                'Gerar os Relatórios
                P9.Cells(Larq, "B") = "Relatório Financeiro : " & cbPeriodoRelatorio
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Merge
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Bold = True
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Size = 20
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Borders.LineStyle = 1
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).RowHeight = 22
                Larq = Larq + 2
                VlP = 0
                TitRel = P5.Cells(Laux, "W")
                P9.Cells(Larq, "B") = TitRel
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Merge
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Bold = True
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Color = vbWhite
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Interior.Color = vbBlue
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Borders.LineStyle = 1
                Larq = Larq + 1
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).RowHeight = 4
                Larq = Larq + 1
                'Colocar Nomes Coluna da Tabel
                P9.Cells(Larq, "B") = "Unidade"
                P9.Cells(Larq, "C") = "UC"
                P9.Cells(Larq, "D") = "Crédito Gerado"
                P9.Cells(Larq, "E") = "Valor kwh"
                P9.Cells(Larq, "F") = "Total"
                P9.Cells(Larq, "G") = "Vencimento"
                P9.Cells(Larq, "H") = "Valor Repasse"
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Bold = True
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Color = vbWhite
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Interior.Color = vbBlue
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Borders.LineStyle = 1
                Larq = Larq + 1
                'UNIDADE
                P9.Cells(Larq, "B") = P5.Cells(Laux, "N")
                'UC
                P9.Cells(Larq, "C") = P5.Cells(Laux, "O")
                
                'Crédito Gerado
                P9.Cells(Larq, "D") = P5.Cells(Laux, "R")
                P9.Cells(Larq, "D").NumberFormat = "#,##0.00"
                'Valor kwh
                P9.Cells(Larq, "E") = P5.Cells(Laux, "S")
                P9.Cells(Larq, "E").NumberFormat = "#,##0.00"
                'Total
                P9.Cells(Larq, "F") = P5.Cells(Laux, "T")
                P9.Cells(Larq, "F").NumberFormat = "#,##0.00"
                'Vencimento
                P9.Cells(Larq, "G") = P5.Cells(Laux, "U")
                P9.Cells(Larq, "G").NumberFormat = "DD/MM/YYYY"
                'Valor Repasse
                P9.Cells(Larq, "H") = P5.Cells(Laux, "V")
                P9.Cells(Larq, "H").NumberFormat = "#,##0.00"
                VlP = VlP + P9.Cells(Larq, "H")
                VlT = VlT + P9.Cells(Larq, "H")
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Borders.LineStyle = 1
                If Larq Mod 2 = 0 Then
                    P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Interior.Color = vbWhite
                  Else
                    P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Interior.Color = RGB(220, 220, 220)
                End If
                Larq = Larq + 1
                
              ElseIf TitRel = P5.Cells(Laux, "W") Then
                'UNIDADE
                P9.Cells(Larq, "B") = P5.Cells(Laux, "N")
                'UC
                P9.Cells(Larq, "C") = P5.Cells(Laux, "O")
                
                'Crédito Gerado
                P9.Cells(Larq, "D") = P5.Cells(Laux, "R")
                P9.Cells(Larq, "D").NumberFormat = "#,##0.00"
                'Valor kwh
                P9.Cells(Larq, "E") = P5.Cells(Laux, "S")
                P9.Cells(Larq, "E").NumberFormat = "#,##0.00"
                'Total
                P9.Cells(Larq, "F") = P5.Cells(Laux, "T")
                P9.Cells(Larq, "F").NumberFormat = "#,##0.00"
                'Vencimento
                P9.Cells(Larq, "G") = P5.Cells(Laux, "U")
                P9.Cells(Larq, "G").NumberFormat = "DD/MM/YYYY"
                'Valor Repasse
                P9.Cells(Larq, "H") = P5.Cells(Laux, "V")
                P9.Cells(Larq, "H").NumberFormat = "#,##0.00"
                VlP = VlP + P9.Cells(Larq, "H")
                VlT = VlT + P9.Cells(Larq, "H")
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Borders.LineStyle = 1
                If Larq Mod 2 = 0 Then
                    P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Interior.Color = vbWhite
                  Else
                    P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Interior.Color = RGB(220, 220, 220)
                End If
                Larq = Larq + 1
              Else
                
                P9.Cells(Larq, "B") = "TOTAL"
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "G")).Merge
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Bold = True
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Color = vbWhite
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Interior.Color = vbBlue
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Borders.LineStyle = 1
                P9.Cells(Larq, "H") = VlP
                P9.Cells(Larq, "H").NumberFormat = "#,##0.00"
                Larq = Larq + 2
                
                VlP = 0
                TitRel = P5.Cells(Laux, "W")
                P9.Cells(Larq, "B") = TitRel
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Merge
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Bold = True
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Color = vbWhite
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Interior.Color = vbBlue
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Borders.LineStyle = 1
                Larq = Larq + 1
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).RowHeight = 4
                Larq = Larq + 1
                'Colocar Nomes Coluna da Tabel
                P9.Cells(Larq, "B") = "Unidade"
                P9.Cells(Larq, "C") = "UC"
                P9.Cells(Larq, "D") = "Crédito Gerado"
                P9.Cells(Larq, "E") = "Valor kwh"
                P9.Cells(Larq, "F") = "Total"
                P9.Cells(Larq, "G") = "Vencimento"
                P9.Cells(Larq, "H") = "Valor Repasse"
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Bold = True
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Color = vbWhite
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Interior.Color = vbBlue
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Borders.LineStyle = 1
                Larq = Larq + 1
                'UNIDADE
                P9.Cells(Larq, "B") = P5.Cells(Laux, "N")
                'UC
                P9.Cells(Larq, "C") = P5.Cells(Laux, "O")
                
                'Crédito Gerado
                P9.Cells(Larq, "D") = P5.Cells(Laux, "R")
                P9.Cells(Larq, "D").NumberFormat = "#,##0.00"
                'Valor kwh
                P9.Cells(Larq, "E") = P5.Cells(Laux, "S")
                P9.Cells(Larq, "E").NumberFormat = "#,##0.00"
                'Total
                P9.Cells(Larq, "F") = P5.Cells(Laux, "T")
                P9.Cells(Larq, "F").NumberFormat = "#,##0.00"
                'Vencimento
                P9.Cells(Larq, "G") = P5.Cells(Laux, "U")
                P9.Cells(Larq, "G").NumberFormat = "DD/MM/YYYY"
                'Valor Repasse
                P9.Cells(Larq, "H") = P5.Cells(Laux, "V")
                P9.Cells(Larq, "H").NumberFormat = "#,##0.00"
                VlP = VlP + P9.Cells(Larq, "H")
                VlT = VlT + P9.Cells(Larq, "H")
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Borders.LineStyle = 1
                If Larq Mod 2 = 0 Then
                    P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Interior.Color = vbWhite
                  Else
                    P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Interior.Color = RGB(220, 220, 220)
                End If
                Larq = Larq + 1
            End If
          Else
            P5.Cells(Laux, "X") = "CONFERIR ESTE PONTO"
            P5.Range(P5.Cells(Laux, "N"), P5.Cells(Laux, "X")).Interior.Color = vbYellow
        End If
    Next Laux
    
    P9.Cells(Larq, "B") = "TOTAL"
    P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "G")).Merge
    P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Bold = True
    P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Color = vbWhite
    P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Interior.Color = vbBlue
    P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Borders.LineStyle = 1
    P9.Cells(Larq, "H") = VlP
    P9.Cells(Larq, "H").NumberFormat = "#,##0.00"
    Larq = Larq + 2
 
    
    P9.Cells(Larq, "B") = "TOTAL GERAL DE REPASSE"
    P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "G")).Merge
    P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Bold = True
    P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Color = vbWhite
    P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Interior.Color = vbBlue
    P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Borders.LineStyle = 1
    P9.Cells(Larq, "H") = VlT
    P9.Cells(Larq, "H").NumberFormat = "#,##0.00"
    Larq = Larq + 2
    
    ActiveWorkbook.Save
    P9.Copy
    Sheets("T01").Name = Replace(cbPeriodoRelatorio, "/", "-")
    ActiveWorkbook.SaveAs Filename:=ThisWorkbook.Path & "\Relatorio\FINANCEIRO\Financeiro " & Replace(cbPeriodoRelatorio, "/", "-") & Format(Now, " dd hhmm ") & ".xlsx", FileFormat:=xlOpenXMLWorkbook, CreateBackup:=False
    ActiveWorkbook.Close
    Beep
    Call Notificar("RELATÓRIO GERADO COM SUCESSO", "A")
End Sub

Private Sub btRelatórioEmpresa_Click()
   
    Call Notificar("EM ELABORAÇÃO", "I")
    
End Sub

Private Sub btRelatorioParticular_Click()
    On Error GoTo Erro
    Dim DT1, DT2, Dt3, Dt4  As Integer
    Dim L, Laux, Lrel       As Long
    Dim A, B                As Long
    Dim UC, UC1             As String
    Dim Vl(4)               As Double

    'Apagar dados Anteriores
    P9.Range("A1:AA30000").Clear
    P9.Range("A1:AA30000").RowHeight = 15

    Laux = 2
    
    'Gerar os Relatórios
    P9.Cells(Laux, "B") = "Relatório Particular : " & cbPeriodoRelatorio
    P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "G")).Merge
    P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "G")).Font.Bold = True
    P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "G")).Font.Size = 20
    P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "G")).Borders.LineStyle = 1
    P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "G")).RowHeight = 27
    Laux = Laux + 1
    P9.Cells(Laux, "A").RowHeight = 4
    Laux = Laux + 1
    
    'Encontrar o Mes de Geração
    L = P4.Cells(P4.Rows.Count, "A").End(xlUp).Row
    DT1 = CInt(Left(cbPeriodoRelatorio, 4))
    DT2 = CInt(Right(cbPeriodoRelatorio, 2))
    UC = 63120940
    For A = 2 To L
        Dt3 = P4.Cells(A, "A")
        Dt4 = P4.Cells(A, "B")
        UC1 = P4.Cells(A, "C")
        If DT1 = Dt3 And DT2 = Dt4 And UC = UC1 Then
            P9.Cells(Laux, "B") = "Descrição : " & P4.Cells(A, "D")
            P9.Cells(Laux, "E") = "Geração do Mês : "
            P9.Cells(Laux, "G") = P4.Cells(A, "E")
            P9.Cells(Laux, "G").NumberFormat = "#,##0.00"
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "D")).Merge
            P9.Range(P9.Cells(Laux, "E"), P9.Cells(Laux, "F")).Merge
            Exit For
        End If
    Next A
    
    P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "G")).Font.Bold = True
    P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "G")).Font.Size = 16
    P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "G")).Borders.LineStyle = 1
    P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "G")).RowHeight = 21
    Laux = Laux + 1
    P9.Cells(Laux, "A").RowHeight = 4
    Laux = Laux + 1
    
    'Colocar as informações das Residências
    'Colocar Nomes Coluna da Tabel
    P9.Cells(Laux, "B") = "Residência"
    P9.Cells(Laux, "C") = "Vencimento"
    P9.Cells(Laux, "D") = "Rateio"
    P9.Cells(Laux, "E") = "Consumo"
    P9.Cells(Laux, "F") = "Crédito"
    P9.Cells(Laux, "G") = "Saldo Atualizado"
    P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "G")).Font.Bold = True
    P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "G")).Font.Color = vbWhite
    P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "G")).Interior.Color = vbBlue
    P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "G")).Borders.LineStyle = 1
    Laux = Laux + 1
    
    'Encontrar os Dados da Residência
    L = P0.Cells(P0.Rows.Count, "A").End(xlUp).Row
    For A = 0 To 3
     Vl(A) = 0
    Next A
    
    For A = 2 To L
        Dt3 = P0.Cells(A, "A")
        Dt4 = P0.Cells(A, "B")
        UC1 = P0.Cells(A, "H")
        If DT1 = Dt3 And DT2 = Dt4 And UC = UC1 Then
            'Residência
            P9.Cells(Laux, "B") = P0.Cells(A, "F")
            'Vencimento
            P9.Cells(Laux, "C") = P0.Cells(A, "C")
            P9.Cells(Laux, "C").NumberFormat = "DD/MM/YYYY"
            'Rateio Especificado
            P9.Cells(Laux, "D") = P0.Cells(A, "G")
            P9.Cells(Laux, "D").NumberFormat = "#,##0"
            Vl(0) = Vl(0) + P9.Cells(Laux, "D")
            'Consumo
            P9.Cells(Laux, "E") = P0.Cells(A, "J")
            P9.Cells(Laux, "E").NumberFormat = "#,##0"
            Vl(1) = Vl(1) + P9.Cells(Laux, "E")
            'Crédito
            P9.Cells(Laux, "F") = P0.Cells(A, "K")
            P9.Cells(Laux, "F").NumberFormat = "#,##0"
            Vl(2) = Vl(2) + P9.Cells(Laux, "F")
            
            'Saldo Atualizado
            P9.Cells(Laux, "G") = P0.Cells(A, "S")
            P9.Cells(Laux, "G").NumberFormat = "#,##0"
            Vl(3) = Vl(3) + P9.Cells(Laux, "G")
            
            P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "G")).Borders.LineStyle = 1
            If Laux Mod 2 = 0 Then
                P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "G")).Interior.Color = vbWhite
              Else
                P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "G")).Interior.Color = RGB(220, 220, 220)
            End If
            Laux = Laux + 1
            
        End If
    Next A
    
    P9.Cells(Laux, "B") = "TOTAL "
    P9.Cells(Laux, "D") = Vl(0)
    P9.Cells(Laux, "E") = Vl(1)
    P9.Cells(Laux, "F") = Vl(2)
    P9.Cells(Laux, "G") = Vl(3)
    P9.Range(P9.Cells(Laux, "D"), P9.Cells(Laux, "G")).NumberFormat = "#,##0.00"
    P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "C")).Merge
    P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "F")).Font.Bold = True
    P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "G")).Font.Color = vbWhite
    P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "G")).Interior.Color = vbBlue
    P9.Range(P9.Cells(Laux, "B"), P9.Cells(Laux, "G")).Borders.LineStyle = 1
    P9.Columns.AutoFit
    P9.Range("E1:F1").ColumnWidth = 12
    Laux = Laux + 2
    
    P9.Copy
    Sheets("T01").Name = Replace(cbPeriodoRelatorio, "/", "-")
    ActiveWorkbook.SaveAs Filename:=ThisWorkbook.Path & "\Relatorio\RELATÓRIO PARTICULAR " & Replace(cbPeriodoRelatorio, "/", "-") & Format(Now, " dd hhmm ") & ".xlsx", FileFormat:=xlOpenXMLWorkbook, CreateBackup:=False
    ActiveWorkbook.Close
    
    ActiveWorkbook.Save
    Call Notificar("Relatório Gerado com Sucesso", "A")
    
    'LIMPAR DADOS
    P5.Range("N2:AA5000").Clear
    P9.Range("A1:AA5000").Clear
    P9.Range("A1:AA5000").RowHeight = 15
     
    Exit Sub
Erro:
    Call Notificar("Houve um Erro durante a Geração do Relatório Particular", "R")
End Sub

Private Sub btRelatorioRepasse_Click()
        'R E L A T Ó R I O   F I N A N C E I R O
    Dim DT1, DT2, A, Qt As Long
    Dim L, Laux, Lrel   As Long
    Dim Lst()           As Variant
    Dim Dt3             As String
    Dim SomaP, SomaT    As Double
    Dim VlP             As Double
    Dim VlT             As Double
    Dim Larq            As Double
    Dim QtRel           As Long
    Dim TitRel          As String
    
    'Limpar Local do Relatório
    P5.Range("N2:AA5000").Clear
    P9.Range("A1:AA5000").Clear
    P9.Range("A1:AA5000").RowHeight = 15
    
    'Montar Lista a ser Gerada
    L = P6.Cells(P6.Rows.Count, "A").End(xlUp).Row
    'Obter Quantidade
    Qt = 0
    For A = 2 To L
        If P6.Cells(A, "I") <> "FINANCEIRO" And P6.Cells(A, "I") <> "" Then
            Qt = Qt + 1
        End If
    Next A
    
    ReDim Lst(Qt, 12)
    Qt = 0
    
    For A = 2 To L
        If P6.Cells(A, "I") <> "FINANCEIRO" And P6.Cells(A, "I") <> "" Then
            'UNIDADE
            Lst(Qt, 0) = P6.Cells(A, "K")
            'UC
            Lst(Qt, 1) = P6.Cells(A, "A")
            'ENDEREÇO PARA DETALHE
            Lst(Qt, 2) = P6.Cells(A, "B")
            'GERADORA
            Lst(Qt, 3) = P6.Cells(A, "F")
            'PERCENTUAL DE REPASSE
            Lst(Qt, 8) = P6.Cells(A, "J")
            Qt = Qt + 1
        End If
    Next A
    
    L = P0.Cells(P0.Rows.Count, "A").End(xlUp).Row
    DT1 = CLng(Left(cbPeriodoRelatorio, 4))
    DT2 = CLng(Right(cbPeriodoRelatorio, 2))
    QtRel = Qt
    For A = 0 To QtRel
        For B = L To 2 Step -1
            If P0.Cells(B, "A") = DT1 And P0.Cells(B, "B") = DT2 And P0.Cells(B, "D") = Lst(A, 1) Then
                'CRÉDITO GERADO
                Lst(A, 4) = P0.Cells(B, "M")
                'VALOR KWH
                Lst(A, 5) = P0.Cells(B, "K")
                'TOTAL
                Lst(A, 6) = P0.Cells(B, "L")
                'VENCIMENTO
                Lst(A, 7) = P0.Cells(B, "C")
                'REPASSE
                Lst(A, 10) = Round(P0.Cells(B, "L") * Lst(A, 8), 2)
                Exit For
            End If
        Next B
    Next A
    'COLOCAR NUMERO DA UNIDADE
    L = 2
    For A = 0 To QtRel - 1
        While P2.Cells(L, "B") <> Lst(A, 3)
            L = L + 1
        Wend
        Lst(A, 9) = P2.Cells(L, "H")
        L = 2
    Next A
    
    'COLOCAR DADOS GERADOS NA PLANILHA E ORDENAR
    L = 2
    For A = 0 To QtRel - 1
        For Laux = 0 To 10
            P5.Cells(L, Laux + 14) = Lst(A, Laux)
        Next Laux
        L = L + 1
    Next A
    
    'ORDENAR OS DADOS
    Dim Tabela As Range
    
    L = P5.Cells(P5.Rows.Count, "O").End(xlUp).Row
    Set Tabela = P5.Range(P5.Cells(1, "N"), P5.Cells(L, "X"))
    
    P5.Sort.SortFields.Clear

    P5.Sort.SortFields.Add Tabela.Columns(1), xlSortOnValues, xlAscending
    P5.Sort.SetRange Tabela
    P5.Sort.Header = xlYes
    P5.Sort.Apply
    'MONTAR O RELATÓRIO
    Laux = 2
    Larq = 2
    TitRel = ""
    VlT = 0
    For Laux = 2 To L
        If Laux = 2 Then
            'Gerar os Relatórios
            P9.Cells(Larq, "B") = "Relatório de Repasse Financeiro : " & cbPeriodoRelatorio
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Merge
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Bold = True
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Size = 20
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Borders.LineStyle = 1
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).RowHeight = 22
            Larq = Larq + 2
            VlP = 0
            TitRel = P5.Cells(Laux, "N")
            P9.Cells(Larq, "B") = TitRel
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Merge
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Bold = True
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Color = vbWhite
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Interior.Color = vbBlue
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Borders.LineStyle = 1
            Larq = Larq + 1
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).RowHeight = 4
            Larq = Larq + 1
            'Colocar Nomes Coluna da Tabel
            P9.Cells(Larq, "B") = "UC"
            P9.Cells(Larq, "C") = "Crédito Gerado"
            P9.Cells(Larq, "D") = "Valor kwh"
            P9.Cells(Larq, "E") = "Total"
            P9.Cells(Larq, "F") = "Vencimento"
            P9.Cells(Larq, "G") = "Percentual Repasse"
            P9.Cells(Larq, "H") = "Valor Repasse"
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Bold = True
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Color = vbWhite
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Interior.Color = vbBlue
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Borders.LineStyle = 1
            Larq = Larq + 1

            'UC
            P9.Cells(Larq, "B") = P5.Cells(Laux, "O")
            
            'Crédito Gerado
            P9.Cells(Larq, "C") = P5.Cells(Laux, "R")
            P9.Cells(Larq, "C").NumberFormat = "#,##0.00"
            'Valor kwh
            P9.Cells(Larq, "D") = P5.Cells(Laux, "S")
            P9.Cells(Larq, "D").NumberFormat = "#,##0.00"
            'Total
            P9.Cells(Larq, "E") = P5.Cells(Laux, "T")
            P9.Cells(Larq, "E").NumberFormat = "#,##0.00"
            'Vencimento
            P9.Cells(Larq, "F") = P5.Cells(Laux, "U")
            P9.Cells(Larq, "F").NumberFormat = "MM/DD/YYYY"
            'PERCENTUAL DE REPASSE
            P9.Cells(Larq, "G") = P5.Cells(Laux, "V")
            P9.Cells(Larq, "G").NumberFormat = "0.00%"
            'VALOR DE REPASSE
            P9.Cells(Larq, "H") = P5.Cells(Laux, "X")
            P9.Cells(Larq, "H").NumberFormat = "#,##0.00"
            VlP = VlP + P9.Cells(Larq, "H")
            VlT = VlT + P9.Cells(Larq, "H")
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Borders.LineStyle = 1
            If Larq Mod 2 = 0 Then
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Interior.Color = vbWhite
              Else
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Interior.Color = RGB(220, 220, 220)
            End If
            Larq = Larq + 1
            
          ElseIf TitRel = P5.Cells(Laux, "N") Then
            'UC
            P9.Cells(Larq, "B") = P5.Cells(Laux, "O")
            
            'Crédito Gerado
            P9.Cells(Larq, "C") = P5.Cells(Laux, "R")
            P9.Cells(Larq, "C").NumberFormat = "#,##0.00"
            'Valor kwh
            P9.Cells(Larq, "D") = P5.Cells(Laux, "S")
            P9.Cells(Larq, "D").NumberFormat = "#,##0.00"
            'Total
            P9.Cells(Larq, "E") = P5.Cells(Laux, "T")
            P9.Cells(Larq, "E").NumberFormat = "#,##0.00"
            'Vencimento
            P9.Cells(Larq, "F") = P5.Cells(Laux, "U")
            P9.Cells(Larq, "F").NumberFormat = "MM/DD/YYYY"
            'PERCENTUAL DE REPASSE
            P9.Cells(Larq, "G") = P5.Cells(Laux, "V")
            P9.Cells(Larq, "G").NumberFormat = "0.00%"
            'VALOR DE REPASSE
            P9.Cells(Larq, "H") = P5.Cells(Laux, "X")
            P9.Cells(Larq, "H").NumberFormat = "#,##0.00"
            VlP = VlP + P9.Cells(Larq, "H")
            VlT = VlT + P9.Cells(Larq, "H")
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Borders.LineStyle = 1
            If Larq Mod 2 = 0 Then
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Interior.Color = vbWhite
              Else
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Interior.Color = RGB(220, 220, 220)
            End If
            Larq = Larq + 1
          Else
            
            P9.Cells(Larq, "B") = "TOTAL"
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "G")).Merge
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Bold = True
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Color = vbWhite
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Interior.Color = vbBlue
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Borders.LineStyle = 1
            P9.Cells(Larq, "H") = VlP
            P9.Cells(Larq, "H").NumberFormat = "#,##0.00"
            Larq = Larq + 2
            
            VlP = 0
            TitRel = P5.Cells(Laux, "N")
            P9.Cells(Larq, "B") = TitRel
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Merge
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Bold = True
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Color = vbWhite
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Interior.Color = vbBlue
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Borders.LineStyle = 1
            Larq = Larq + 1
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).RowHeight = 4
            Larq = Larq + 1
            'Colocar Nomes Coluna da Tabel
            P9.Cells(Larq, "B") = "UC"
            P9.Cells(Larq, "C") = "Crédito Gerado"
            P9.Cells(Larq, "D") = "Valor kwh"
            P9.Cells(Larq, "E") = "Total"
            P9.Cells(Larq, "F") = "Vencimento"
            P9.Cells(Larq, "G") = "Percentual Repasse"
            P9.Cells(Larq, "H") = "Valor Repasse"
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Bold = True
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Color = vbWhite
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Interior.Color = vbBlue
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Borders.LineStyle = 1
            Larq = Larq + 1

            'UC
            P9.Cells(Larq, "B") = P5.Cells(Laux, "O")
            
            'Crédito Gerado
            P9.Cells(Larq, "C") = P5.Cells(Laux, "R")
            P9.Cells(Larq, "C").NumberFormat = "#,##0.00"
            'Valor kwh
            P9.Cells(Larq, "D") = P5.Cells(Laux, "S")
            P9.Cells(Larq, "D").NumberFormat = "#,##0.00"
            'Total
            P9.Cells(Larq, "E") = P5.Cells(Laux, "T")
            P9.Cells(Larq, "E").NumberFormat = "#,##0.00"
            'Vencimento
            P9.Cells(Larq, "F") = P5.Cells(Laux, "U")
            P9.Cells(Larq, "F").NumberFormat = "MM/DD/YYYY"
            'PERCENTUAL DE REPASSE
            P9.Cells(Larq, "G") = P5.Cells(Laux, "V")
            P9.Cells(Larq, "G").NumberFormat = "0.00%"
            'VALOR DE REPASSE
            P9.Cells(Larq, "H") = P5.Cells(Laux, "X")
            P9.Cells(Larq, "H").NumberFormat = "#,##0.00"
            VlP = VlP + P9.Cells(Larq, "H")
            VlT = VlT + P9.Cells(Larq, "H")
            P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Borders.LineStyle = 1
            If Larq Mod 2 = 0 Then
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Interior.Color = vbWhite
              Else
                P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Interior.Color = RGB(220, 220, 220)
            End If
            Larq = Larq + 1
        End If
    Next Laux
    
    P9.Cells(Larq, "B") = "TOTAL"
    P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "G")).Merge
    P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Bold = True
    P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Color = vbWhite
    P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Interior.Color = vbBlue
    P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Borders.LineStyle = 1
    P9.Cells(Larq, "H") = VlP
    P9.Cells(Larq, "H").NumberFormat = "#,##0.00"
    Larq = Larq + 2
 
    
    P9.Cells(Larq, "B") = "TOTAL GERAL DE REPASSE"
    P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "G")).Merge
    P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Bold = True
    P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Font.Color = vbWhite
    P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Interior.Color = vbBlue
    P9.Range(P9.Cells(Larq, "B"), P9.Cells(Larq, "H")).Borders.LineStyle = 1
    P9.Cells(Larq, "H") = VlT
    P9.Cells(Larq, "H").NumberFormat = "#,##0.00"
    Larq = Larq + 2
    
    ActiveWorkbook.Save
    P9.Copy
    Sheets("T01").Name = Replace(cbPeriodoRelatorio, "/", "-")
    ActiveWorkbook.SaveAs Filename:=ThisWorkbook.Path & "\Relatorio\REPASSE\Repasse Financeiro " & Replace(cbPeriodoRelatorio, "/", "-") & Format(Now, " dd hhmm ") & ".xlsx", FileFormat:=xlOpenXMLWorkbook, CreateBackup:=False
    ActiveWorkbook.Close
    Call Notificar("Relatório Gerado com Sucesso", "A")
    Beep
    
    
    
    'LIMPAR DADOS
    P5.Range("N2:AA5000").Clear
    P9.Range("A1:AA5000").Clear
    P9.Range("A1:AA5000").RowHeight = 15
    
End Sub

Private Sub btSair_Click()
    P1.btRelatorio.BackColor = &H8000000F
    P1.btRelatorio.ForeColor = RGB(0, 0, 0)
    Unload Me
End Sub

Private Sub UserForm_Initialize()
    Dim Qt      As Integer
    Dim Nm1     As String
    Dim Laux    As Long
    
    
    L = P5.Cells(P5.Rows.Count, 1).End(xlUp).Row
    cbPeriodoRelatorio.Clear
    For A = 2 To L
        cbPeriodoRelatorio.AddItem (P5.Cells(A, 1))
    Next A
    
    cbPeriodoRelatorio = P5.Cells(2, 1)
    
    P1.btRelatorio.BackColor = RGB(0, 0, 240)
    P1.btRelatorio.ForeColor = vbWhite
    
    Me.StartUpPosition = 0 ' Define como manual
    Me.Top = 130 ' Distância do topo
    Me.Left = 180 ' Distância da esquerda
      
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        P1.btRelatorio.BackColor = &H8000000F
        P1.btRelatorio.ForeColor = RGB(0, 0, 0)
    End If
End Sub

