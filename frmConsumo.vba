Option Explicit
Public Cd01 As String
Public Cd02 As String

Private Sub btIncluir_Click()
    On Error Resume Next
    Dim AN As String, M As String, UG As String, UC As String
    
    If cbPeriodoRelatorio.Text = "" Then
        Exit Sub
    End If
    
    If Len(cbPeriodoRelatorio) = 6 Then
        Ano = CDbl(Left(cbPeriodoRelatorio, 4))
        Mes = CDbl(Right(cbPeriodoRelatorio, 1))
    Else
        Ano = CDbl(Left(cbPeriodoRelatorio, 4))
        Mes = CDbl(Right(cbPeriodoRelatorio, 2))
    End If
    
    If btIncluir.Caption = "Alterar" Then
        For A = 1 To 10
            If A = 1 Then
                If rtUC01.Visible = True Then
                    AN = Ano
                    M = Mes
                    UG = cbUnidadeGeradora.Column(0)
                    UC = rtUC01
                    Call ProcuraLinhaParaAlterar(AN, M, UG, UC)
                    Incluir
                  Else
                    Exit For
                End If
              ElseIf A = 2 Then
                If rtUC02.Visible = True Then
                    AN = Ano
                    M = Mes
                    UG = cbUnidadeGeradora.Column(0)
                    UC = rtUC02
                    Call ProcuraLinhaParaAlterar(AN, M, UG, UC)
                    Incluir
                  Else
                    Exit For
                End If
              ElseIf A = 3 Then
                If rtUC03.Visible = True Then
                    AN = Ano
                    M = Mes
                    UG = cbUnidadeGeradora.Column(0)
                    UC = rtUC03
                    Call ProcuraLinhaParaAlterar(AN, M, UG, UC)
                    Incluir
                  Else
                    Exit For
                End If
              ElseIf A = 4 Then
                If rtUC04.Visible = True Then
                    AN = Ano
                    M = Mes
                    UG = cbUnidadeGeradora.Column(0)
                    UC = rtUC04
                    Call ProcuraLinhaParaAlterar(AN, M, UG, UC)
                    Incluir
                  Else
                    Exit For
                End If
              ElseIf A = 5 Then
                If rtUC05.Visible = True Then
                    AN = Ano
                    M = Mes
                    UG = cbUnidadeGeradora.Column(0)
                    UC = rtUC05
                    Call ProcuraLinhaParaAlterar(AN, M, UG, UC)
                    Incluir
                  Else
                    Exit For
                End If
              ElseIf A = 6 Then
                If rtUC06.Visible = True Then
                    AN = Ano
                    M = Mes
                    UG = cbUnidadeGeradora.Column(0)
                    UC = rtUC06
                    Call ProcuraLinhaParaAlterar(AN, M, UG, UC)
                    Incluir
                  Else
                    Exit For
                End If
              ElseIf A = 7 Then
                If rtUC07.Visible = True Then
                    AN = Ano
                    M = Mes
                    UG = cbUnidadeGeradora.Column(0)
                    UC = rtUC07
                    Call ProcuraLinhaParaAlterar(AN, M, UG, UC)
                    Incluir
                  Else
                    Exit For
                End If
              ElseIf A = 8 Then
                If rtUC08.Visible = True Then
                    AN = Ano
                    M = Mes
                    UG = cbUnidadeGeradora.Column(0)
                    UC = rtUC08
                    Call ProcuraLinhaParaAlterar(AN, M, UG, UC)
                    Incluir
                  Else
                    Exit For
                End If
              ElseIf A = 9 Then
                If rtUC09.Visible = True Then
                    AN = Ano
                    M = Mes
                    UG = cbUnidadeGeradora.Column(0)
                    UC = rtUC09
                    Call ProcuraLinhaParaAlterar(AN, M, UG, UC)
                    Incluir
                  Else
                    Exit For
                End If
              ElseIf A = 10 Then
                If rtUC10.Visible = True Then
                    AN = Ano
                    M = Mes
                    UG = cbUnidadeGeradora.Column(0)
                    UC = rtUC10
                    Call ProcuraLinhaParaAlterar(AN, M, UG, UC)
                    Incluir
                  Else
                    Exit For
                End If
            End If
        Next A
        Call Notificar("Alterado com Sucesso", "A")
      Else
        'Verificar Itens para Abastecer
        N = cbUnidadeGeradora.Column(2)
        L = P0.Cells(P0.Rows.Count, 1).End(xlUp).Offset(1, 0).Row
        
        For A = 1 To 10
            If A = 1 Then
                Incluir
                L = L + 1
              ElseIf A = 2 Then
                Incluir
                L = L + 1
              ElseIf A = 3 Then
                Incluir
                L = L + 1
              ElseIf A = 4 Then
                Incluir
                L = L + 1
              ElseIf A = 5 Then
                Incluir
                L = L + 1
              ElseIf A = 6 Then
                Incluir
                L = L + 1
              ElseIf A = 7 Then
                Incluir
                L = L + 1
              ElseIf A = 8 Then
                Incluir
                L = L + 1
              ElseIf A = 9 Then
                Incluir
                L = L + 1
              ElseIf A = 10 Then
                Incluir
                L = L + 1
            End If
            
            If A = N Then
                Call Notificar("Incluído com Sucesso", "A")
                btIncluir.Caption = "Alterar"
                Exit For
            End If
        Next A
    End If
    CalculoGeracao
End Sub


Private Sub btLimpar_Click()
    btIncluir.Caption = "Incluir"
    
    'Limpar Linha 10
    rtUC10 = ""
    txtConsumo10 = ""
    txtCreditoGeracaoSolar10 = ""
    rtValorBruto10 = ""
    txtVencimento10 = ""
    rtPercDemandaAtendida10 = ""
    rtDemandaGeracaoAtendida10 = ""
    txtSaldoAcumuladoGeral10 = ""
    txtCreditoAposFechamento10 = ""
    CM10 = ""
    
    'Limpar Linha 9
    rtUC09 = ""
    txtConsumo09 = ""
    txtCreditoGeracaoSolar09 = ""
    rtValorBruto09 = ""
    txtVencimento09 = ""
    rtPercDemandaAtendida09 = ""
    rtDemandaGeracaoAtendida09 = ""
    txtSaldoAcumuladoGeral09 = ""
    txtCreditoAposFechamento09 = ""
    CM09 = ""
    
    'Limpar Linha 8
    rtUC08 = ""
    txtConsumo08 = ""
    txtCreditoGeracaoSolar08 = ""
    rtValorBruto08 = ""
    txtVencimento08 = ""
    rtPercDemandaAtendida08 = ""
    rtDemandaGeracaoAtendida08 = ""
    txtSaldoAcumuladoGeral08 = ""
    txtCreditoAposFechamento08 = ""
    CM08 = ""
    
    'Limpar Linha 7
    rtUC07 = ""
    txtConsumo07 = ""
    txtCreditoGeracaoSolar07 = ""
    rtValorBruto07 = ""
    txtVencimento07 = ""
    rtPercDemandaAtendida07 = ""
    rtDemandaGeracaoAtendida07 = ""
    txtSaldoAcumuladoGeral07 = ""
    txtCreditoAposFechamento07 = ""
    CM07 = ""
    
    'Limpar Linha 6
    rtUC06 = ""
    txtConsumo06 = ""
    txtCreditoGeracaoSolar06 = ""
    rtValorBruto06 = ""
    txtVencimento06 = ""
    rtPercDemandaAtendida06 = ""
    rtDemandaGeracaoAtendida06 = ""
    txtSaldoAcumuladoGeral06 = ""
    txtCreditoAposFechamento06 = ""
    CM06 = ""
    
    'Limpar Linha 5
    rtUC05 = ""
    txtConsumo05 = ""
    rtValorBruto05 = ""
    txtCreditoGeracaoSolar05 = ""
    txtVencimento05 = ""
    rtPercDemandaAtendida05 = ""
    rtDemandaGeracaoAtendida05 = ""
    txtSaldoAcumuladoGeral05 = ""
    txtCreditoAposFechamento05 = ""
    CM05 = ""
    
    'Limpar Linha 4
    rtUC04 = ""
    txtConsumo04 = ""
    rtValorBruto04 = ""
    txtCreditoGeracaoSolar04 = ""
    txtVencimento04 = ""
    rtPercDemandaAtendida04 = ""
    rtDemandaGeracaoAtendida04 = ""
    txtSaldoAcumuladoGeral04 = ""
    txtCreditoAposFechamento04 = ""
    CM04 = ""
    
    'Limpar Linha 3
    rtUC03 = ""
    txtConsumo03 = ""
    rtValorBruto03 = ""
    txtCreditoGeracaoSolar03 = ""
    txtVencimento03 = ""
    rtPercDemandaAtendida03 = ""
    rtDemandaGeracaoAtendida03 = ""
    txtSaldoAcumuladoGeral03 = ""
    txtCreditoAposFechamento03 = ""
    CM03 = ""
    
    'Limpar Linha 2
    rtUC02 = ""
    txtConsumo02 = ""
    txtCreditoGeracaoSolar02 = ""
    rtValorBruto02 = ""
    txtVencimento02 = ""
    rtPercDemandaAtendida02 = ""
    rtDemandaGeracaoAtendida02 = ""
    txtSaldoAcumuladoGeral02 = ""
    txtCreditoAposFechamento02 = ""
    CM02 = ""
    
    'Limpar Linha 1
    rtUC01 = ""
    txtConsumo01 = ""
    txtCreditoGeracaoSolar01 = ""
    rtValorBruto01 = ""
    txtVencimento01 = ""
    rtPercDemandaAtendida01 = ""
    rtDemandaGeracaoAtendida01 = ""
    txtSaldoAcumuladoGeral01 = ""
    txtCreditoAposFechamento01 = ""
    CM01 = ""
    
    'Limpar Crédito Estimado
    rtCreditoEstimado01 = ""
    rtCreditoEstimado02 = ""
    rtCreditoEstimado03 = ""
    rtCreditoEstimado04 = ""
    rtCreditoEstimado05 = ""
    rtCreditoEstimado06 = ""
    rtCreditoEstimado07 = ""
    rtCreditoEstimado08 = ""
    rtCreditoEstimado09 = ""
    rtCreditoEstimado10 = ""
    
    'Retirar Cor Crédito Estimado
    rtCreditoEstimado01.BackColor = RGB(255, 255, 255)
    rtCreditoEstimado02.BackColor = RGB(255, 255, 255)
    rtCreditoEstimado03.BackColor = RGB(255, 255, 255)
    rtCreditoEstimado04.BackColor = RGB(255, 255, 255)
    rtCreditoEstimado05.BackColor = RGB(255, 255, 255)
    rtCreditoEstimado06.BackColor = RGB(255, 255, 255)
    rtCreditoEstimado07.BackColor = RGB(255, 255, 255)
    rtCreditoEstimado08.BackColor = RGB(255, 255, 255)
    rtCreditoEstimado09.BackColor = RGB(255, 255, 255)
    rtCreditoEstimado10.BackColor = RGB(255, 255, 255)
    
    'limpar kwhora
    Vkwh01 = ""
    Vkwh02 = ""
    Vkwh03 = ""
    Vkwh04 = ""
    Vkwh05 = ""
    Vkwh06 = ""
    Vkwh07 = ""
    Vkwh08 = ""
    Vkwh09 = ""
    Vkwh10 = ""
    
    'Limpar Rateio
    RATEIO01 = ""
    RATEIO02 = ""
    RATEIO03 = ""
    RATEIO04 = ""
    RATEIO05 = ""
    RATEIO06 = ""
    RATEIO07 = ""
    RATEIO08 = ""
    RATEIO09 = ""
    RATEIO10 = ""
    
    'VALOR ENEL
    txtValorEnel_01 = ""
    txtValorEnel_02 = ""
    txtValorEnel_03 = ""
    txtValorEnel_04 = ""
    txtValorEnel_05 = ""
    txtValorEnel_06 = ""
    txtValorEnel_07 = ""
    txtValorEnel_08 = ""
    txtValorEnel_09 = ""
    txtValorEnel_10 = ""
End Sub

Private Sub btSair_Click()
    P1.btConsumo.BackColor = &H8000000F
    P1.btConsumo.ForeColor = RGB(0, 0, 0)
    Unload Me
End Sub

Private Sub cbUnidadeGeradora_Change()
    Dim Qtaux       As Integer
    Dim Cod1        As String
    Dim Cod2        As String
    Dim Qtcm        As Long
    Dim Lcm         As Long
    Dim Codcm       As String
    Dim Codcm1      As String
    Dim CredLan     As Double
    Dim VlGer       As Double
    Dim Lalt        As Long
    
    On Error Resume Next
    
    OcultarTudo
    
    If cbUnidadeGeradora.Text = "" Then
        btLimpar_Click
        Exit Sub
    End If
    
    If cbPeriodoRelatorio.Text = "" Then
        Exit Sub
    End If
    
    If Len(cbPeriodoRelatorio) = 6 Then
        Ano = CDbl(Left(cbPeriodoRelatorio, 4))
        Mes = CDbl(Right(cbPeriodoRelatorio, 1))
    Else
        Ano = CDbl(Left(cbPeriodoRelatorio, 4))
        Mes = CDbl(Right(cbPeriodoRelatorio, 2))
    End If
    
    'Verificar se há dados lançados
    N = WorksheetFunction.CountIfs(P0.Range("A:A"), Ano, P0.Range("B:B"), Mes, P0.Range("G:G"), cbUnidadeGeradora.Column(0))
    CalculoGeracao
    
    If N = 0 Then
        'Verificar se existe no mês
        Qtaux = WorksheetFunction.CountIfs(P4.Columns(1), Ano, P4.Columns(2), Mes, P4.Columns(3), cbUnidadeGeradora.Column(0))
                
        CalculoGeracao
        L = P6.Cells(P6.Rows.Count, "A").End(xlUp).Row
        B = cbUnidadeGeradora.Column(2)
        N = 1
        btLimpar_Click
        For A = 2 To L
            If P6.Cells(A, "E") = CDbl(cbUnidadeGeradora.Column(0)) Then
                If N = 1 Then
                    rtUC01 = P6.Cells(A, 1)
                    NomeCli01.Caption = P6.Cells(A, 2)
                    Qtaux = Len(rtValorGerado)
                    Vl1 = Left(rtValorGerado, Qtaux - 2) * P6.Cells(A, "C") / 100
                    rtCreditoEstimado01 = Format(Vl1, "#,##0")
                    rtCreditoEstimado01.BackColor = RGB(216, 253, 130)
                    Vkwh01 = txtKwh
                    CM01 = P6.Cells(A, "H")
                    RATEIO01 = P6.Cells(A, "C")
                    If B = N Then
                        Exit For
                    End If
                    N = N + 1
                  ElseIf N = 2 Then
                    rtUC02 = P6.Cells(A, 1)
                    NomeCli02.Caption = P6.Cells(A, 2)
                    Qtaux = Len(rtValorGerado)
                    Vl1 = Left(rtValorGerado, Qtaux - 2) * P6.Cells(A, "C") / 100
                    rtCreditoEstimado02 = Format(Vl1, "#,##0")
                    rtCreditoEstimado02.BackColor = RGB(216, 253, 130)
                    Vkwh02 = txtKwh
                    Mostrar_2
                    CM02 = P6.Cells(A, "H")
                    RATEIO02 = P6.Cells(A, "C")
                    If B = N Then
                        Exit For
                    End If
                    N = N + 1
                  ElseIf N = 3 Then
                    rtUC03 = P6.Cells(A, 1)
                    NomeCli03.Caption = P6.Cells(A, 2)
                    Qtaux = Len(rtValorGerado)
                    Vl1 = Left(rtValorGerado, Qtaux - 2) * P6.Cells(A, "C") / 100
                    rtCreditoEstimado03 = Format(Vl1, "#,##0")
                    rtCreditoEstimado03.BackColor = RGB(216, 253, 130)
                    Vkwh03 = txtKwh
                    Mostrar_3
                    CM03 = P6.Cells(A, "H")
                    RATEIO03 = P6.Cells(A, "C")
                    If B = N Then
                        Exit For
                    End If
                    N = N + 1
                  ElseIf N = 4 Then
                    rtUC04 = P6.Cells(A, 1)
                    NomeCli04.Caption = P6.Cells(A, 2)
                    Qtaux = Len(rtValorGerado)
                    Vl1 = Left(rtValorGerado, Qtaux - 2) * P6.Cells(A, "C") / 100
                    rtCreditoEstimado04 = Format(Vl1, "#,##0")
                    rtCreditoEstimado04.BackColor = RGB(216, 253, 130)
                    Vkwh04 = txtKwh
                    Mostrar_4
                    CM04 = P6.Cells(A, "H")
                    RATEIO04 = P6.Cells(A, "C")
                    If B = N Then
                        Exit For
                    End If
                    N = N + 1
                  ElseIf N = 5 Then
                    rtUC05 = P6.Cells(A, 1)
                    NomeCli05.Caption = P6.Cells(A, 2)
                    Qtaux = Len(rtValorGerado)
                    Vl1 = Left(rtValorGerado, Qtaux - 2) * P6.Cells(A, "C") / 100
                    rtCreditoEstimado05 = Format(Vl1, "#,##0")
                    rtCreditoEstimado05.BackColor = RGB(216, 253, 130)
                    Vkwh05 = txtKwh
                    Mostrar_5
                    CM05 = P6.Cells(A, "H")
                    RATEIO05 = P6.Cells(A, "C")
                    If B = N Then
                        Exit For
                    End If
                    N = N + 1
                  ElseIf N = 6 Then
                    rtUC06 = P6.Cells(A, 1)
                    NomeCli06.Caption = P6.Cells(A, 2)
                    Qtaux = Len(rtValorGerado)
                    Vl1 = Left(rtValorGerado, Qtaux - 2) * P6.Cells(A, "C") / 100
                    rtCreditoEstimado06 = Format(Vl1, "#,##0")
                    rtCreditoEstimado06.BackColor = RGB(216, 253, 130)
                    Vkwh06 = txtKwh
                    Mostrar_6
                    CM06 = P6.Cells(A, "H")
                    RATEIO06 = P6.Cells(A, "C")
                    If B = N Then
                        Exit For
                    End If
                    N = N + 1
                  ElseIf N = 7 Then
                    rtUC07 = P6.Cells(A, 1)
                    NomeCli07.Caption = P6.Cells(A, 2)
                    Qtaux = Len(rtValorGerado)
                    Vl1 = Left(rtValorGerado, Qtaux - 2) * P6.Cells(A, "C") / 100
                    rtCreditoEstimado07 = Format(Vl1, "#,##0")
                    rtCreditoEstimado07.BackColor = RGB(216, 253, 130)
                    Vkwh07 = txtKwh
                    Mostrar_7
                    CM07 = P6.Cells(A, "H")
                    RATEIO07 = P6.Cells(A, "C")
                    N = N + 1
                  ElseIf N = 8 Then
                    rtUC08 = P6.Cells(A, 1)
                    NomeCli08.Caption = P6.Cells(A, 2)
                    Qtaux = Len(rtValorGerado)
                    Vl1 = Left(rtValorGerado, Qtaux - 2) * P6.Cells(A, "C") / 100
                    rtCreditoEstimado08 = Format(Vl1, "#,##0")
                    rtCreditoEstimado08.BackColor = RGB(216, 253, 130)
                    Vkwh08 = txtKwh
                    Mostrar_8
                    CM08 = P6.Cells(A, "H")
                    RATEIO08 = P6.Cells(A, "C")
                    N = N + 1
                  ElseIf N = 9 Then
                    rtUC09 = P6.Cells(A, 1)
                    NomeCli09.Caption = P6.Cells(A, 2)
                    Qtaux = Len(rtValorGerado)
                    Vl1 = Left(rtValorGerado, Qtaux - 2) * P6.Cells(A, "C") / 100
                    rtCreditoEstimado09 = Format(Vl1, "#,##0")
                    rtCreditoEstimado09.BackColor = RGB(216, 253, 130)
                    Vkwh09 = txtKwh
                    Mostrar_9
                    CM09 = P6.Cells(A, "H")
                    RATEIO09 = P6.Cells(A, "C")
                    N = N + 1
                  ElseIf N = 10 Then
                    rtUC10 = P6.Cells(A, 1)
                    NomeCli10.Caption = P6.Cells(A, 2)
                    Qtaux = Len(rtValorGerado)
                    Vl1 = Left(rtValorGerado, Qtaux - 2) * P6.Cells(A, "C") / 100
                    rtCreditoEstimado10 = Format(Vl1, "#,##0")
                    rtCreditoEstimado10.BackColor = RGB(216, 253, 130)
                    Vkwh10 = txtKwh
                    Mostrar_10
                    CM10 = P6.Cells(A, "H")
                    RATEIO10 = P6.Cells(A, "C")
                    N = N + 1
                End If
            End If
        Next A
        Dim Vl As Double
        
        Vl = 0
        
        If RATEIO01 <> "" Then Vl = Vl + RATEIO01
        If RATEIO02 <> "" Then Vl = Vl + RATEIO02
        If RATEIO03 <> "" Then Vl = Vl + RATEIO03
        If RATEIO04 <> "" Then Vl = Vl + RATEIO04
        If RATEIO05 <> "" Then Vl = Vl + RATEIO05
        If RATEIO06 <> "" Then Vl = Vl + RATEIO06
        If RATEIO07 <> "" Then Vl = Vl + RATEIO07
        If RATEIO08 <> "" Then Vl = Vl + RATEIO08
        If RATEIO09 <> "" Then Vl = Vl + RATEIO09
        If RATEIO10 <> "" Then Vl = Vl + RATEIO10
                    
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
        btLimpar_Click
        
        LT = P0.Cells(P0.Rows.Count, 1).End(xlUp).Row
        B = 1
        For A = 2 To LT
            If P0.Range("G" & A) = CDbl(cbUnidadeGeradora) And P0.Range("A" & A) = Ano And P0.Range("B" & A) = Mes Then
                If B = 1 Then
                    END01 = A
                    AbastecerValores (B)
                    If B = N Then
                        Exit For
                    End If
                    B = B + 1
                  ElseIf B = 2 Then
                    END02 = A
                    Mostrar_2
                    AbastecerValores (B)
                    If B = N Then
                        Exit For
                    End If
                    B = B + 1
                  ElseIf B = 3 Then
                    END03 = A
                    Mostrar_3
                    AbastecerValores (B)
                    If B = N Then
                        Exit For
                    End If
                    B = B + 1
                  ElseIf B = 4 Then
                    END04 = A
                    Mostrar_4
                    AbastecerValores (B)
                    If B = N Then
                        Exit For
                    End If
                    B = B + 1
                  ElseIf B = 5 Then
                    END05 = A
                    Mostrar_5
                    AbastecerValores (B)
                    If B = N Then
                        Exit For
                    End If
                    B = B + 1
                  ElseIf B = 6 Then
                    END06 = A
                    Mostrar_6
                    AbastecerValores (B)
                    If B = N Then
                        Exit For
                    End If
                    B = B + 1
                  ElseIf B = 7 Then
                    END07 = A
                    Mostrar_7
                    AbastecerValores (B)
                    B = B + 1
                  ElseIf B = 8 Then
                    END08 = A
                    Mostrar_8
                    AbastecerValores (B)
                    B = B + 1
                  ElseIf B = 9 Then
                    END09 = A
                    Mostrar_9
                    AbastecerValores (B)
                    B = B + 1
                  ElseIf B = 10 Then
                    END10 = A
                    Mostrar_10
                    AbastecerValores (B)
                    B = B + 1
                End If
            End If
        Next A
        
        btIncluir.Caption = "Alterar"
        
        Vl = 0
        CredLan = 0
        If RATEIO01 <> "" Then Vl = Vl + RATEIO01
        If RATEIO02 <> "" Then Vl = Vl + RATEIO02
        If RATEIO03 <> "" Then Vl = Vl + RATEIO03
        If RATEIO04 <> "" Then Vl = Vl + RATEIO04
        If RATEIO05 <> "" Then Vl = Vl + RATEIO05
        If RATEIO06 <> "" Then Vl = Vl + RATEIO06
        If RATEIO07 <> "" Then Vl = Vl + RATEIO07
        If RATEIO08 <> "" Then Vl = Vl + RATEIO08
        If RATEIO09 <> "" Then Vl = Vl + RATEIO09
        If RATEIO10 <> "" Then Vl = Vl + RATEIO10
                    
        If rtCreditoEstimado01 <> "0" Then CredLan = CredLan + rtCreditoEstimado01
        If rtCreditoEstimado02 <> "0" Then CredLan = CredLan + rtCreditoEstimado02
        If rtCreditoEstimado03 <> "0" Then CredLan = CredLan + rtCreditoEstimado03
        If rtCreditoEstimado04 <> "0" Then CredLan = CredLan + rtCreditoEstimado04
        If rtCreditoEstimado05 <> "0" Then CredLan = CredLan + rtCreditoEstimado05
        If rtCreditoEstimado06 <> "0" Then CredLan = CredLan + rtCreditoEstimado06
        If rtCreditoEstimado07 <> "0" Then CredLan = CredLan + rtCreditoEstimado07
        If rtCreditoEstimado08 <> "0" Then CredLan = CredLan + rtCreditoEstimado08
        If rtCreditoEstimado09 <> "0" Then CredLan = CredLan + rtCreditoEstimado09
        If rtCreditoEstimado10 <> "0" Then CredLan = CredLan + rtCreditoEstimado10
        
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
        
        VlGer = Replace(rtValorGerado, "kw", "")
        
        If CredLan = 0 And VlGer > 0 Then
            If rtCreditoEstimado01.Visible = True Then
                rtCreditoEstimado01 = Round(VlGer * RATEIO01 / 100, 0)
                P0.Cells(CLng(END01), "G") = Round(VlGer * RATEIO01 / 100, 0)
              Else
                rtCreditoEstimado01 = ""
            End If
            
            If rtCreditoEstimado02.Visible = True Then
                rtCreditoEstimado02 = Round(VlGer * RATEIO02 / 100, 0)
                P0.Cells(CLng(END02), "G") = Round(VlGer * RATEIO02 / 100, 0)
              Else
                rtCreditoEstimado02 = ""
            End If
            
            If rtCreditoEstimado03.Visible = True Then
                rtCreditoEstimado03 = Round(VlGer * RATEIO03 / 100, 0)
                P0.Cells(CLng(END03), "G") = Round(VlGer * RATEIO03 / 100, 0)
              Else
                rtCreditoEstimado03 = ""
            End If
            
            If rtCreditoEstimado04.Visible = True Then
                rtCreditoEstimado04 = Round(VlGer * RATEIO04 / 100, 0)
                P0.Cells(CLng(END04), "G") = Round(VlGer * RATEIO04 / 100, 0)
              Else
                rtCreditoEstimado04 = ""
            End If
            
            If rtCreditoEstimado05.Visible = True Then
                rtCreditoEstimado05 = Round(VlGer * RATEIO05 / 100, 0)
                P0.Cells(CLng(END05), "G") = Round(VlGer * RATEIO05 / 100, 0)
              Else
                rtCreditoEstimado05 = ""
            End If
            
            If rtCreditoEstimado06.Visible = True Then
                rtCreditoEstimado06 = Round(VlGer * RATEIO06 / 100, 0)
                P0.Cells(CLng(END06), "G") = Round(VlGer * RATEIO06 / 100, 0)
              Else
                rtCreditoEstimado06 = ""
            End If
            
            If rtCreditoEstimado07.Visible = True Then
                rtCreditoEstimado07 = Round(VlGer * RATEIO07 / 100, 0)
                P0.Cells(CLng(END07), "G") = Round(VlGer * RATEIO07 / 100, 0)
              Else
                rtCreditoEstimado07 = ""
            End If
            
          ElseIf VlGer = 0 Then
            rtCreditoEstimado01 = ""
            rtCreditoEstimado02 = ""
            rtCreditoEstimado03 = ""
            rtCreditoEstimado04 = ""
            rtCreditoEstimado05 = ""
            rtCreditoEstimado06 = ""
            rtCreditoEstimado07 = ""
            rtCreditoEstimado08 = ""
            rtCreditoEstimado09 = ""
            rtCreditoEstimado10 = ""
        End If
        ActiveWorkbook.Save
    End If
    CalculoGeracao
End Sub

Private Sub cbPeriodoRelatorio_Change()
    On Error Resume Next
    btLimpar_Click
    OcultarTudo
    CalculoGeracao
    cbUnidadeGeradora_Change
End Sub

Private Sub txtConsumo01_AfterUpdate()
    txtCreditoGeracaoSolar01_AfterUpdate
End Sub

Private Sub txtConsumo02_AfterUpdate()
    txtCreditoGeracaoSolar02_AfterUpdate
End Sub

Private Sub txtConsumo03_AfterUpdate()
    txtCreditoGeracaoSolar03_AfterUpdate
End Sub

Private Sub txtConsumo04_AfterUpdate()
    txtCreditoGeracaoSolar04_AfterUpdate
End Sub

Private Sub txtConsumo05_AfterUpdate()
    txtCreditoGeracaoSolar05_AfterUpdate
End Sub

Private Sub txtConsumo06_AfterUpdate()
    txtCreditoGeracaoSolar06_AfterUpdate
End Sub

Private Sub txtConsumo07_AfterUpdate()
    txtCreditoGeracaoSolar07_AfterUpdate
End Sub

Private Sub txtConsumo08_AfterUpdate()
    txtCreditoGeracaoSolar08_AfterUpdate
End Sub

Private Sub txtConsumo09_AfterUpdate()
    txtCreditoGeracaoSolar09_AfterUpdate
End Sub

Private Sub txtConsumo10_AfterUpdate()
    txtCreditoGeracaoSolar10_AfterUpdate
End Sub

Private Sub txtCreditoGeracaoSolar01_AfterUpdate()
    On Error Resume Next
    
    If cbPeriodoRelatorio.Text = "" Then
        Exit Sub
    End If
    
    If txtCreditoGeracaoSolar01 = "" Then
        Exit Sub
    End If
    
    If Len(cbPeriodoRelatorio) = 6 Then
        Ano = CDbl(Left(cbPeriodoRelatorio, 4))
        Mes = CDbl(Right(cbPeriodoRelatorio, 1))
    Else
        Ano = CDbl(Left(cbPeriodoRelatorio, 4))
        Mes = CDbl(Right(cbPeriodoRelatorio, 2))
    End If

    'Mostrar Valor
    Vl1 = txtCreditoGeracaoSolar01 * Vkwh01
    rtValorBruto01 = Format(Vl1, "#,##0.00")
    
    'Percentual atendido
    Vl1 = Round(txtConsumo01 / rtCreditoEstimado01 * 100, 0)
    rtPercDemandaAtendida01 = Format(Vl1, "0.00")
    'Demanda
    rtDemandaGeracaoAtendida01 = rtCreditoEstimado01 - txtConsumo01
End Sub

Private Sub txtCreditoGeracaoSolar02_AfterUpdate()
    On Error Resume Next
    Dim N1 As String
    Dim N2 As String
    Dim N3 As String
    Dim N4 As String
    
    If cbPeriodoRelatorio.Text = "" Then
        Exit Sub
    End If
    
    If txtCreditoGeracaoSolar02 = "" Then
        Exit Sub
    End If
    
    If Len(cbPeriodoRelatorio) = 6 Then
        Ano = CDbl(Left(cbPeriodoRelatorio, 4))
        Mes = CDbl(Right(cbPeriodoRelatorio, 1))
    Else
        Ano = CDbl(Left(cbPeriodoRelatorio, 4))
        Mes = CDbl(Right(cbPeriodoRelatorio, 2))
    End If
    
    'Mostrar Valor
    Vl1 = txtCreditoGeracaoSolar02 * Vkwh02
    rtValorBruto02 = Format(Vl1, "#,##0.00")
    
    'Percentual atendido
    Vl1 = Round(txtConsumo02 / rtCreditoEstimado02 * 100, 0)
    rtPercDemandaAtendida02 = Format(Vl1, "0.00")
    'Demanda
    rtDemandaGeracaoAtendida02 = rtCreditoEstimado02 - txtConsumo02
    
End Sub

Private Sub txtCreditoGeracaoSolar03_AfterUpdate()
    On Error Resume Next
    If cbPeriodoRelatorio.Text = "" Then
        Exit Sub
    End If
    
    If txtCreditoGeracaoSolar03 = "" Then
        Exit Sub
    End If
    
    If Len(cbPeriodoRelatorio) = 6 Then
        Ano = CDbl(Left(cbPeriodoRelatorio, 4))
        Mes = CDbl(Right(cbPeriodoRelatorio, 1))
    Else
        Ano = CDbl(Left(cbPeriodoRelatorio, 4))
        Mes = CDbl(Right(cbPeriodoRelatorio, 2))
    End If
    
    'Mostrar Valor
    Vl1 = txtCreditoGeracaoSolar03 * Vkwh03
    rtValorBruto03 = Format(Vl1, "#,##0.00")
    
    'Percentual atendido
    Vl1 = Round(txtConsumo03 / rtCreditoEstimado03 * 100, 0)
    rtPercDemandaAtendida03 = Format(Vl1, "0.00")
    'Demanda
    rtDemandaGeracaoAtendida03 = rtCreditoEstimado03 - txtConsumo03
    
End Sub

Private Sub txtCreditoGeracaoSolar04_AfterUpdate()
    On Error Resume Next
    If cbPeriodoRelatorio.Text = "" Then
        Exit Sub
    End If
    
    If txtCreditoGeracaoSolar04 = "" Then
        Exit Sub
    End If
    
    If Len(cbPeriodoRelatorio) = 6 Then
        Ano = CDbl(Left(cbPeriodoRelatorio, 4))
        Mes = CDbl(Right(cbPeriodoRelatorio, 1))
    Else
        Ano = CDbl(Left(cbPeriodoRelatorio, 4))
        Mes = CDbl(Right(cbPeriodoRelatorio, 2))
    End If
    
    'Mostrar Valor
    Vl1 = txtCreditoGeracaoSolar04 * Vkwh04
    rtValorBruto04 = Format(Vl1, "#,##0.00")
    
    'Percentual atendido
    Vl1 = Round(txtConsumo04 / rtCreditoEstimado04 * 100, 0)
    rtPercDemandaAtendida04 = Format(Vl1, "0.00")
    'Demanda
    rtDemandaGeracaoAtendida04 = rtCreditoEstimado04 - txtConsumo04
    
End Sub

Private Sub txtCreditoGeracaoSolar05_AfterUpdate()
    On Error Resume Next
    If cbPeriodoRelatorio = "" Then
        Exit Sub
    End If
    
    If txtCreditoGeracaoSolar05 = "" Then
        Exit Sub
    End If
    
    If Len(cbPeriodoRelatorio) = 6 Then
        Ano = CDbl(Left(cbPeriodoRelatorio, 4))
        Mes = CDbl(Right(cbPeriodoRelatorio, 1))
    Else
        Ano = CDbl(Left(cbPeriodoRelatorio, 4))
        Mes = CDbl(Right(cbPeriodoRelatorio, 2))
    End If
    
    'Mostrar Valor
    Vl1 = txtCreditoGeracaoSolar05 * Vkwh05
    rtValorBruto05 = Format(Vl1, "#,##0.00")
    
    'Percentual atendido
    Vl1 = Round(txtConsumo05 / rtCreditoEstimado05 * 100, 0)
    rtPercDemandaAtendida05 = Format(Vl1, "0.00")
    'Demanda
    rtDemandaGeracaoAtendida05 = rtCreditoEstimado05 - txtConsumo05
    
End Sub

Private Sub txtCreditoGeracaoSolar06_AfterUpdate()
    On Error Resume Next
    If cbPeriodoRelatorio.Text = "" Then
        Exit Sub
    End If
    
    If txtCreditoGeracaoSolar06 = "" Then
        Exit Sub
    End If
    
    If Len(cbPeriodoRelatorio) = 6 Then
        Ano = CDbl(Left(cbPeriodoRelatorio, 4))
        Mes = CDbl(Right(cbPeriodoRelatorio, 1))
    Else
        Ano = CDbl(Left(cbPeriodoRelatorio, 4))
        Mes = CDbl(Right(cbPeriodoRelatorio, 2))
    End If
    
    'Mostrar Valor
    Vl1 = txtCreditoGeracaoSolar06 * Vkwh06
    rtValorBruto06 = Format(Vl1, "#,##0.00")
    
    'Percentual atendido
    Vl1 = Round(txtConsumo06 / rtCreditoEstimado06 * 100, 0)
    rtPercDemandaAtendida06 = Format(Vl1, "0.00")
    'Demanda
    rtDemandaGeracaoAtendida06 = rtCreditoEstimado06 - txtConsumo06
    
End Sub

Private Sub txtCreditoGeracaoSolar07_AfterUpdate()
    On Error Resume Next
    If cbPeriodoRelatorio.Text = "" Then
        Exit Sub
    End If
    
    If txtCreditoGeracaoSolar07 = "" Then
        Exit Sub
    End If
    
    If Len(cbPeriodoRelatorio) = 6 Then
        Ano = CDbl(Left(cbPeriodoRelatorio, 4))
        Mes = CDbl(Right(cbPeriodoRelatorio, 1))
    Else
        Ano = CDbl(Left(cbPeriodoRelatorio, 4))
        Mes = CDbl(Right(cbPeriodoRelatorio, 2))
    End If
    
    'Mostrar Valor
    Vl1 = txtCreditoGeracaoSolar07 * Vkwh07
    rtValorBruto07 = Format(Vl1, "#,##0.00")
    
    'Percentual atendido
    Vl1 = Round(txtConsumo07 / rtCreditoEstimado07 * 100, 0)
    rtPercDemandaAtendida07 = Format(Vl1, "0.00")
    'Demanda
    rtDemandaGeracaoAtendida07 = rtCreditoEstimado07 - txtConsumo07
    
End Sub

Private Sub txtCreditoGeracaoSolar08_AfterUpdate()
    On Error Resume Next
    If cbPeriodoRelatorio.Text = "" Then
        Exit Sub
    End If
    
    If txtCreditoGeracaoSolar08 = "" Then
        Exit Sub
    End If
    
    If Len(cbPeriodoRelatorio) = 6 Then
        Ano = CDbl(Left(cbPeriodoRelatorio, 4))
        Mes = CDbl(Right(cbPeriodoRelatorio, 1))
    Else
        Ano = CDbl(Left(cbPeriodoRelatorio, 4))
        Mes = CDbl(Right(cbPeriodoRelatorio, 2))
    End If
    
    'Mostrar Valor
    Vl1 = txtCreditoGeracaoSolar08 * Vkwh08
    rtValorBruto08 = Format(Vl1, "#,##0.00")
    
    'Percentual atendido
    Vl1 = Round(txtConsumo08 / rtCreditoEstimado08 * 100, 0)
    rtPercDemandaAtendida08 = Format(Vl1, "0.00")
    'Demanda
    rtDemandaGeracaoAtendida08 = rtCreditoEstimado07 - txtConsumo08
    
End Sub

Private Sub txtCreditoGeracaoSolar09_AfterUpdate()
    On Error Resume Next
    If cbPeriodoRelatorio.Text = "" Then
        Exit Sub
    End If
    
    If txtCreditoGeracaoSolar09 = "" Then
        Exit Sub
    End If
    
    If Len(cbPeriodoRelatorio) = 6 Then
        Ano = CDbl(Left(cbPeriodoRelatorio, 4))
        Mes = CDbl(Right(cbPeriodoRelatorio, 1))
    Else
        Ano = CDbl(Left(cbPeriodoRelatorio, 4))
        Mes = CDbl(Right(cbPeriodoRelatorio, 2))
    End If
    
    'Mostrar Valor
    Vl1 = txtCreditoGeracaoSolar09 * Vkwh09
    rtValorBruto09 = Format(Vl1, "#,##0.00")
    
    'Percentual atendido
    Vl1 = Round(txtConsumo09 / rtCreditoEstimado09 * 100, 0)
    rtPercDemandaAtendida09 = Format(Vl1, "0.00")
    'Demanda
    rtDemandaGeracaoAtendida09 = rtCreditoEstimado09 - txtConsumo09
    
End Sub

Private Sub txtCreditoGeracaoSolar10_AfterUpdate()
    On Error Resume Next
    If cbPeriodoRelatorio.Text = "" Then
        Exit Sub
    End If
    
    If txtCreditoGeracaoSolar10 = "" Then
        Exit Sub
    End If
    
    If Len(cbPeriodoRelatorio) = 6 Then
        Ano = CDbl(Left(cbPeriodoRelatorio, 4))
        Mes = CDbl(Right(cbPeriodoRelatorio, 1))
    Else
        Ano = CDbl(Left(cbPeriodoRelatorio, 4))
        Mes = CDbl(Right(cbPeriodoRelatorio, 2))
    End If
    
    'Mostrar Valor
    Vl1 = txtCreditoGeracaoSolar10 * Vkwh10
    rtValorBruto10 = Format(Vl1, "#,##0.00")
    
    'Percentual atendido
    Vl1 = Round(txtConsumo10 / rtCreditoEstimado10 * 100, 0)
    rtPercDemandaAtendida10 = Format(Vl1, "0.00")
    'Demanda
    rtDemandaGeracaoAtendida10 = rtCreditoEstimado10 - txtConsumo10
    
End Sub

Private Sub txtkwh_AfterUpdate()
    If P4.Cells(2, 10).Value <> CDbl(txtKwh) Then
        P4.Cells(2, 10) = CDbl(txtKwh)
    End If
End Sub

Private Sub txtVencimento01_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
     On Error Resume Next
     txtVencimento01.MaxLength = 10
    Select Case KeyAscii
        Case 8
        
        Case 48 To 57
            If txtVencimento01.SelStart = 2 Then txtVencimento01.SelText = "/"
            If txtVencimento01.SelStart = 5 Then txtVencimento01.SelText = "/"
        Case Else
            KeyAscii = 0
    End Select
End Sub

Private Sub txtVencimento02_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
     On Error Resume Next
     txtVencimento02.MaxLength = 10
    Select Case KeyAscii
        Case 8
        
        Case 48 To 57
            If txtVencimento02.SelStart = 2 Then txtVencimento02.SelText = "/"
            If txtVencimento02.SelStart = 5 Then txtVencimento02.SelText = "/"
        Case Else
            KeyAscii = 0
    End Select
End Sub

Private Sub txtVencimento03_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
     On Error Resume Next
     txtVencimento03.MaxLength = 10
    Select Case KeyAscii
        Case 8
        
        Case 48 To 57
            If txtVencimento03.SelStart = 2 Then txtVencimento03.SelText = "/"
            If txtVencimento03.SelStart = 5 Then txtVencimento03.SelText = "/"
        Case Else
            KeyAscii = 0
    End Select
End Sub

Private Sub txtVencimento04_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
     On Error Resume Next
     txtVencimento04.MaxLength = 10
    Select Case KeyAscii
        Case 8
        
        Case 48 To 57
            If txtVencimento04.SelStart = 2 Then txtVencimento04.SelText = "/"
            If txtVencimento04.SelStart = 5 Then txtVencimento04.SelText = "/"
        Case Else
            KeyAscii = 0
    End Select
End Sub

Private Sub txtVencimento05_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
     On Error Resume Next
     txtVencimento05.MaxLength = 10
    Select Case KeyAscii
        Case 8
        
        Case 48 To 57
            If txtVencimento05.SelStart = 2 Then txtVencimento05.SelText = "/"
            If txtVencimento05.SelStart = 5 Then txtVencimento05.SelText = "/"
        Case Else
            KeyAscii = 0
    End Select
End Sub

Private Sub txtVencimento06_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
     txtVencimento06.MaxLength = 10
    Select Case KeyAscii
        Case 8
        
        Case 48 To 57
            If txtVencimento06.SelStart = 2 Then txtVencimento06.SelText = "/"
            If txtVencimento06.SelStart = 5 Then txtVencimento06.SelText = "/"
        Case Else
            KeyAscii = 0
    End Select
End Sub

Private Sub txtVencimento07_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
     txtVencimento07.MaxLength = 10
    Select Case KeyAscii
        Case 8
        
        Case 48 To 57
            If txtVencimento07.SelStart = 2 Then txtVencimento07.SelText = "/"
            If txtVencimento07.SelStart = 5 Then txtVencimento07.SelText = "/"
        Case Else
            KeyAscii = 0
    End Select
End Sub

Private Sub txtVencimento08_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
     txtVencimento08.MaxLength = 10
    Select Case KeyAscii
        Case 8
        
        Case 48 To 57
            If txtVencimento08.SelStart = 2 Then txtVencimento08.SelText = "/"
            If txtVencimento08.SelStart = 5 Then txtVencimento08.SelText = "/"
        Case Else
            KeyAscii = 0
    End Select
End Sub

Private Sub txtVencimento09_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
     txtVencimento09.MaxLength = 10
    Select Case KeyAscii
        Case 8
        
        Case 48 To 57
            If txtVencimento09.SelStart = 2 Then txtVencimento09.SelText = "/"
            If txtVencimento09.SelStart = 5 Then txtVencimento09.SelText = "/"
        Case Else
            KeyAscii = 0
    End Select
End Sub

Private Sub txtVencimento10_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
     txtVencimento10.MaxLength = 10
    Select Case KeyAscii
        Case 8
        
        Case 48 To 57
            If txtVencimento10.SelStart = 2 Then txtVencimento10.SelText = "/"
            If txtVencimento10.SelStart = 5 Then txtVencimento10.SelText = "/"
        Case Else
            KeyAscii = 0
    End Select
End Sub

Private Sub UserForm_Initialize()
    On Error Resume Next
    Dim Laux        As Long
    P0.AutoFilterMode = False
    
    txtKwh = Format(P4.Cells(2, "Q"), "0.000")
    
    'Abastecer Combobox
    L = P2.Cells(P2.Rows.Count, 1).End(xlUp).Row
    N = 0
     With cbUnidadeGeradora
        .Clear
        .ColumnCount = 2
        .ColumnWidths = "0;100"
    End With
    
    For A = 2 To L
        With cbUnidadeGeradora
            .AddItem
            .List(.ListCount - 1, 0) = P2.Cells(A, 1)
            .List(.ListCount - 1, 1) = P2.Cells(A, 2)
            N = WorksheetFunction.CountIf(P6.Columns(5), P2.Cells(A, 1))
            .List(.ListCount - 1, 2) = N
        End With
    Next A
    
    OcultarTudo
    
    CalculoGeracao
    
    'ABASTECER PERÍODO
    Laux = P5.Cells(P5.Rows.Count, 1).End(xlUp).Row
    For A = 2 To Laux
        cbPeriodoRelatorio.AddItem (P5.Cells(A, 1))
    Next A
    cbPeriodoRelatorio = P5.Cells(2, 1)
    
    P1.btConsumo.BackColor = RGB(0, 0, 240)
    P1.btConsumo.ForeColor = vbWhite
    
    Me.StartUpPosition = 0 ' Define como manual
    Me.Top = 130 ' Distância do topo
    Me.Left = 180 ' Distância da esquerda
    
    Exit Sub
    
End Sub

Private Sub Ocultar_10()
    Vkwh10.Visible = False
    rtUC10.Visible = False
    txtConsumo10.Visible = False
    txtCreditoGeracaoSolar10.Visible = False
    rtValorBruto10.Visible = False
    rtCreditoEstimado10.Visible = False
    txtVencimento10.Visible = False
    rtPercDemandaAtendida10.Visible = False
    rtDemandaGeracaoAtendida10.Visible = False
    txtSaldoAcumuladoGeral10.Visible = False
    txtCreditoAposFechamento10.Visible = False
    txtValorEnel_10.Visible = False
    CM10.Visible = False
    RATEIO10.Visible = False
    btIncluir.Top = 350
    btLimpar.Top = 350
    btSair.Top = 350
    Me.Height = 425
End Sub

Private Sub Ocultar_9()
    Vkwh09.Visible = False
    rtUC09.Visible = False
    txtConsumo09.Visible = False
    txtCreditoGeracaoSolar09.Visible = False
    rtValorBruto09.Visible = False
    rtCreditoEstimado09.Visible = False
    txtVencimento09.Visible = False
    rtPercDemandaAtendida09.Visible = False
    rtDemandaGeracaoAtendida09.Visible = False
    txtSaldoAcumuladoGeral09.Visible = False
    txtCreditoAposFechamento09.Visible = False
    txtValorEnel_09.Visible = False
    CM09.Visible = False
    RATEIO09.Visible = False
    btIncluir.Top = 325
    btLimpar.Top = 325
    btSair.Top = 325
    Me.Height = 400
End Sub

Private Sub Ocultar_8()
    Vkwh08.Visible = False
    rtUC08.Visible = False
    txtConsumo08.Visible = False
    txtCreditoGeracaoSolar08.Visible = False
    rtValorBruto08.Visible = False
    rtCreditoEstimado08.Visible = False
    txtVencimento08.Visible = False
    rtPercDemandaAtendida08.Visible = False
    rtDemandaGeracaoAtendida08.Visible = False
    txtSaldoAcumuladoGeral08.Visible = False
    txtCreditoAposFechamento08.Visible = False
    txtValorEnel_08.Visible = False
    CM08.Visible = False
    RATEIO08.Visible = False
    btIncluir.Top = 300
    btLimpar.Top = 300
    btSair.Top = 300
    Me.Height = 375
End Sub

Private Sub Ocultar_7()
    Vkwh07.Visible = False
    rtUC07.Visible = False
    txtConsumo07.Visible = False
    txtCreditoGeracaoSolar07.Visible = False
    rtValorBruto07.Visible = False
    rtCreditoEstimado07.Visible = False
    txtVencimento07.Visible = False
    rtPercDemandaAtendida07.Visible = False
    rtDemandaGeracaoAtendida07.Visible = False
    txtSaldoAcumuladoGeral07.Visible = False
    txtCreditoAposFechamento07.Visible = False
    txtValorEnel_07.Visible = False
    CM07.Visible = False
    RATEIO07.Visible = False
    btIncluir.Top = 275
    btLimpar.Top = 275
    btSair.Top = 275
    Me.Height = 350
End Sub

Private Sub Ocultar_6()
    Vkwh06.Visible = False
    rtUC06.Visible = False
    txtConsumo06.Visible = False
    txtCreditoGeracaoSolar06.Visible = False
    rtCreditoEstimado06.Visible = False
    rtValorBruto06.Visible = False
    txtVencimento06.Visible = False
    rtPercDemandaAtendida06.Visible = False
    rtDemandaGeracaoAtendida06.Visible = False
    txtSaldoAcumuladoGeral06.Visible = False
    txtCreditoAposFechamento06.Visible = False
    txtValorEnel_06.Visible = False
    CM06.Visible = False
    RATEIO06.Visible = False
    btIncluir.Top = 250
    btLimpar.Top = 250
    btSair.Top = 250
    Me.Height = 325
End Sub

Private Sub Ocultar_5()
    Vkwh05.Visible = False
    rtUC05.Visible = False
    txtConsumo05.Visible = False
    txtCreditoGeracaoSolar05.Visible = False
    rtCreditoEstimado05.Visible = False
    rtValorBruto05.Visible = False
    txtVencimento05.Visible = False
    rtPercDemandaAtendida05.Visible = False
    rtDemandaGeracaoAtendida05.Visible = False
    txtSaldoAcumuladoGeral05.Visible = False
    txtCreditoAposFechamento05.Visible = False
    txtValorEnel_05.Visible = False
    CM05.Visible = False
    RATEIO05.Visible = False
    btIncluir.Top = 225
    btLimpar.Top = 225
    btSair.Top = 225
    Me.Height = 300
End Sub
Private Sub Ocultar_4()
    Vkwh04.Visible = False
    rtUC04.Visible = False
    txtConsumo04.Visible = False
    txtCreditoGeracaoSolar04.Visible = False
    rtCreditoEstimado04.Visible = False
    rtValorBruto04.Visible = False
    txtVencimento04.Visible = False
    rtPercDemandaAtendida04.Visible = False
    rtDemandaGeracaoAtendida04.Visible = False
    txtSaldoAcumuladoGeral04.Visible = False
    txtCreditoAposFechamento04.Visible = False
    txtValorEnel_04.Visible = False
    CM04.Visible = False
    RATEIO04.Visible = False
    btIncluir.Top = 200
    btLimpar.Top = 200
    btSair.Top = 200
    Me.Height = 275
End Sub
Private Sub Ocultar_3()
    Vkwh03.Visible = False
    rtUC03.Visible = False
    txtConsumo03.Visible = False
    txtCreditoGeracaoSolar03.Visible = False
    rtCreditoEstimado03.Visible = False
    rtValorBruto03.Visible = False
    txtVencimento03.Visible = False
    rtPercDemandaAtendida03.Visible = False
    rtDemandaGeracaoAtendida03.Visible = False
    txtSaldoAcumuladoGeral03.Visible = False
    txtCreditoAposFechamento03.Visible = False
    txtValorEnel_03.Visible = False
    CM03.Visible = False
    RATEIO03.Visible = False
    btIncluir.Top = 175
    btLimpar.Top = 175
    btSair.Top = 175
    Me.Height = 250
End Sub
Private Sub Ocultar_2()
    Vkwh02.Visible = False
    rtUC02.Visible = False
    txtConsumo02.Visible = False
    txtCreditoGeracaoSolar02.Visible = False
    rtCreditoEstimado02.Visible = False
    rtValorBruto02.Visible = False
    txtVencimento02.Visible = False
    rtPercDemandaAtendida02.Visible = False
    rtDemandaGeracaoAtendida02.Visible = False
    txtSaldoAcumuladoGeral02.Visible = False
    txtCreditoAposFechamento02.Visible = False
    txtValorEnel_02.Visible = False
    CM02.Visible = False
    RATEIO02.Visible = False
    btIncluir.Top = 150
    btLimpar.Top = 150
    btSair.Top = 150
    Me.Height = 225
End Sub
Private Sub Mostrar_2()
    Vkwh02.Visible = True
    rtUC02.Visible = True
    txtConsumo02.Visible = True
    txtCreditoGeracaoSolar02.Visible = True
    rtCreditoEstimado02.Visible = True
    rtValorBruto02.Visible = True
    txtVencimento02.Visible = True
    rtPercDemandaAtendida02.Visible = True
    rtDemandaGeracaoAtendida02.Visible = True
    txtSaldoAcumuladoGeral02.Visible = True
    txtCreditoAposFechamento02.Visible = True
    txtValorEnel_02.Visible = True
    btIncluir.Top = 175
    btLimpar.Top = 175
    btSair.Top = 175
    Me.Height = 250
    CM02.Visible = True
    RATEIO02.Visible = True
End Sub
Private Sub Mostrar_3()
    Vkwh03.Visible = True
    rtUC03.Visible = True
    txtConsumo03.Visible = True
    txtCreditoGeracaoSolar03.Visible = True
    rtCreditoEstimado03.Visible = True
    rtValorBruto03.Visible = True
    txtVencimento03.Visible = True
    rtPercDemandaAtendida03.Visible = True
    rtDemandaGeracaoAtendida03.Visible = True
    txtSaldoAcumuladoGeral03.Visible = True
    txtCreditoAposFechamento03.Visible = True
    txtValorEnel_03.Visible = True
    btIncluir.Top = 200
    btLimpar.Top = 200
    CM03.Visible = True
    btSair.Top = 200
    Me.Height = 275
    RATEIO03.Visible = True
End Sub
Private Sub Mostrar_4()
    Vkwh04.Visible = True
    rtUC04.Visible = True
    txtConsumo04.Visible = True
    txtCreditoGeracaoSolar04.Visible = True
    rtCreditoEstimado04.Visible = True
    rtValorBruto04.Visible = True
    txtVencimento04.Visible = True
    rtPercDemandaAtendida04.Visible = True
    rtDemandaGeracaoAtendida04.Visible = True
    txtSaldoAcumuladoGeral04.Visible = True
    txtCreditoAposFechamento04.Visible = True
    txtValorEnel_04.Visible = True
    btIncluir.Top = 225
    btLimpar.Top = 225
    CM04.Visible = True
    btSair.Top = 225
    Me.Height = 300
    RATEIO04.Visible = True
End Sub
Private Sub Mostrar_5()
    Vkwh05.Visible = True
    rtUC05.Visible = True
    txtConsumo05.Visible = True
    txtCreditoGeracaoSolar05.Visible = True
    rtCreditoEstimado05.Visible = True
    rtValorBruto05.Visible = True
    txtVencimento05.Visible = True
    rtPercDemandaAtendida05.Visible = True
    rtDemandaGeracaoAtendida05.Visible = True
    txtSaldoAcumuladoGeral05.Visible = True
    txtCreditoAposFechamento05.Visible = True
    txtValorEnel_05.Visible = True
    btIncluir.Top = 250
    btLimpar.Top = 250
    btSair.Top = 250
    CM05.Visible = True
    Me.Height = 325
    RATEIO05.Visible = True
End Sub

Private Sub Mostrar_6()
    Vkwh06.Visible = True
    rtUC06.Visible = True
    txtConsumo06.Visible = True
    txtCreditoGeracaoSolar06.Visible = True
    rtCreditoEstimado06.Visible = True
    rtValorBruto06.Visible = True
    txtVencimento06.Visible = True
    rtPercDemandaAtendida06.Visible = True
    rtDemandaGeracaoAtendida06.Visible = True
    txtSaldoAcumuladoGeral06.Visible = True
    txtCreditoAposFechamento06.Visible = True
    txtValorEnel_06.Visible = True
    btIncluir.Top = 275
    btLimpar.Top = 275
    btSair.Top = 275
    CM06.Visible = True
    Me.Height = 350
    RATEIO06.Visible = True
End Sub

Private Sub Mostrar_7()
    Vkwh07.Visible = True
    rtUC07.Visible = True
    txtConsumo07.Visible = True
    txtCreditoGeracaoSolar07.Visible = True
    rtCreditoEstimado07.Visible = True
    rtValorBruto07.Visible = True
    txtVencimento07.Visible = True
    rtPercDemandaAtendida07.Visible = True
    rtDemandaGeracaoAtendida07.Visible = True
    txtSaldoAcumuladoGeral07.Visible = True
    txtCreditoAposFechamento07.Visible = True
    txtValorEnel_07.Visible = True
    btIncluir.Top = 300
    btLimpar.Top = 300
    btSair.Top = 300
    Me.Height = 375
    CM07.Visible = True
    RATEIO07.Visible = True
End Sub

Private Sub Mostrar_8()
    Vkwh08.Visible = True
    rtUC08.Visible = True
    txtConsumo08.Visible = True
    txtCreditoGeracaoSolar08.Visible = True
    rtCreditoEstimado08.Visible = True
    rtValorBruto08.Visible = True
    txtVencimento08.Visible = True
    rtPercDemandaAtendida08.Visible = True
    rtDemandaGeracaoAtendida08.Visible = True
    txtSaldoAcumuladoGeral08.Visible = True
    txtCreditoAposFechamento08.Visible = True
    txtValorEnel_08.Visible = True
    btIncluir.Top = 325
    btLimpar.Top = 325
    btSair.Top = 325
    Me.Height = 400
    CM08.Visible = True
    RATEIO08.Visible = True
End Sub

Private Sub Mostrar_9()
    Vkwh09.Visible = True
    rtUC09.Visible = True
    txtConsumo09.Visible = True
    txtCreditoGeracaoSolar09.Visible = True
    rtCreditoEstimado09.Visible = True
    rtValorBruto09.Visible = True
    txtVencimento09.Visible = True
    rtPercDemandaAtendida09.Visible = True
    rtDemandaGeracaoAtendida09.Visible = True
    txtSaldoAcumuladoGeral09.Visible = True
    txtCreditoAposFechamento09.Visible = True
    txtValorEnel_09.Visible = True
    btIncluir.Top = 350
    btLimpar.Top = 350
    btSair.Top = 350
    Me.Height = 425
    CM09.Visible = True
    RATEIO09.Visible = True
End Sub

Private Sub Mostrar_10()
    Vkwh10.Visible = True
    rtUC10.Visible = True
    txtConsumo10.Visible = True
    txtCreditoGeracaoSolar10.Visible = True
    rtCreditoEstimado10.Visible = True
    rtValorBruto10.Visible = True
    txtVencimento10.Visible = True
    rtPercDemandaAtendida10.Visible = True
    rtDemandaGeracaoAtendida10.Visible = True
    txtSaldoAcumuladoGeral10.Visible = True
    txtCreditoAposFechamento10.Visible = True
    txtValorEnel_10.Visible = True
    btIncluir.Top = 375
    btLimpar.Top = 375
    btSair.Top = 375
    Me.Height = 445
    CM10.Visible = True
    RATEIO10.Visible = True
End Sub

Private Sub AbastecerValores(N)
    On Error Resume Next
    Dim Valor As Double
    Dim D As Long
            
    If N = 1 Then
        'UC
        rtUC01 = P0.Cells(A, "D")
        'Nome Cliente
        NomeCli01.Caption = P0.Cells(A, 5)
        'Rateio Estimado
        RATEIO01 = P0.Cells(A, "S")
        'Crédito Estimado
        rtCreditoEstimado01 = P0.Cells(A, "F")
        rtCreditoEstimado01.BackColor = RGB(216, 253, 130)
        Vkwh01 = P0.Cells(A, "K")
        'Consumo
        txtConsumo01 = P0.Cells(A, "I")
        'Crédito Geração Solar
        txtCreditoGeracaoSolar01 = P0.Cells(A, "M")
        'Valor Final
        rtValorBruto01 = P0.Cells(A, "L")
        rtValorBruto01.BackColor = RGB(220, 220, 220)
        'Vencimento
        txtVencimento01 = P0.Cells(A, "C")
        '% demanda Atendida
        rtPercDemandaAtendida01 = P0.Cells(A, "N")
        'Demanda Geração atendida
        rtDemandaGeracaoAtendida01 = P0.Cells(A, "O")
        'Saldo Acumulado Geral
        txtSaldoAcumuladoGeral01 = P0.Cells(A, "P")
        'Crédito após Fechamento
        txtCreditoAposFechamento01 = P0.Cells(A, "Q")
        'Consumo Médio
        CM01 = P0.Cells(A, "R")
        'Rateio
        RATEIO01 = P0.Cells(A, "S")
        'txtValorEnel
        txtValorEnel_01 = P0.Cells(A, "T")
        R_Rateio = ""
      ElseIf N = 2 Then
        'UC
        rtUC02 = P0.Cells(A, "D")
        'Nome Cliente
        NomeCli02.Caption = P0.Cells(A, 5)
        'Rateio Estimado
        RATEIO02 = P0.Cells(A, "S")
        'Local no BD
        ID02 = A
        'Crédito Estimado
        rtCreditoEstimado02 = P0.Cells(A, "J")
        rtCreditoEstimado02.BackColor = RGB(216, 253, 130)
        Vkwh02 = P0.Cells(A, "K")
        'Consumo
        txtConsumo02 = P0.Cells(A, "I")
        'Crédito Geração Solar
        txtCreditoGeracaoSolar02 = P0.Cells(A, "M")
        'Valor Final
        rtValorBruto02 = P0.Cells(A, "L")
        rtValorBruto02.BackColor = RGB(220, 220, 220)
        'Vencimento
        txtVencimento02 = P0.Cells(A, "C")
        '% demanda Atendida
        rtPercDemandaAtendida02 = P0.Cells(A, "N")
        'Demanda Geração atendida
        rtDemandaGeracaoAtendida02 = P0.Cells(A, "O")
        'Saldo Acumulado Geral
        txtSaldoAcumuladoGeral02 = P0.Cells(A, "P")
        'Crédito após Fechamento
        txtCreditoAposFechamento02 = P0.Cells(A, "Q")
        'Consumo Médio
        CM02 = P0.Cells(A, "R")
        'Rateio
        RATEIO02 = P0.Cells(A, "S")
        'txtValorEnel
        txtValorEnel_02 = P0.Cells(A, "T")
        R_Rateio = ""
      ElseIf N = 3 Then
        'UC
        rtUC03 = P0.Cells(A, "D")
        'Nome Cliente
        NomeCli03.Caption = P0.Cells(A, 5)
        'Rateio Estimado
        RATEIO03 = P0.Cells(A, "S")
        'Local no BD
        ID03 = A
        'Crédito Estimado
        rtCreditoEstimado03 = P0.Cells(A, "J")
        rtCreditoEstimado03.BackColor = RGB(216, 253, 130)
        Vkwh03 = P0.Cells(A, "K")
        'Consumo
        txtConsumo03 = P0.Cells(A, "I")
        'Crédito Geração Solar
        txtCreditoGeracaoSolar03 = P0.Cells(A, "M")
        'Valor Final
        rtValorBruto03 = P0.Cells(A, "L")
        rtValorBruto03.BackColor = RGB(220, 220, 220)
        'Vencimento
        txtVencimento03 = P0.Cells(A, "C")
        '% demanda Atendida
        rtPercDemandaAtendida03 = P0.Cells(A, "N")
        'Demanda Geração atendida
        rtDemandaGeracaoAtendida03 = P0.Cells(A, "O")
        'Saldo Acumulado Geral
        txtSaldoAcumuladoGeral03 = P0.Cells(A, "P")
        'Crédito após Fechamento
        txtCreditoAposFechamento03 = P0.Cells(A, "Q")
        'Consumo Médio
        CM03 = P0.Cells(A, "R")
        'Rateio
        RATEIO03 = P0.Cells(A, "S")
        'txtValorEnel
        txtValorEnel_03 = P0.Cells(A, "T")
        R_Rateio = ""
      ElseIf N = 4 Then
        'UC
        rtUC04 = P0.Cells(A, "D")
        'Nome Cliente
        NomeCli04.Caption = P0.Cells(A, 5)
        'Rateio Estimado
        RATEIO04 = P0.Cells(A, "S")
        'Local no BD
        ID04 = A
        'Crédito Estimado
        rtCreditoEstimado04 = P0.Cells(A, "J")
        rtCreditoEstimado04.BackColor = RGB(216, 253, 130)
        Vkwh04 = P0.Cells(A, "K")
        'Consumo
        txtConsumo04 = P0.Cells(A, "I")
        'Crédito Geração Solar
        txtCreditoGeracaoSolar04 = P0.Cells(A, "M")
        'Valor Final
        rtValorBruto04 = P0.Cells(A, "L")
        rtValorBruto04.BackColor = RGB(220, 220, 220)
        'Vencimento
        txtVencimento04 = P0.Cells(A, "C")
        '% demanda Atendida
        rtPercDemandaAtendida04 = P0.Cells(A, "N")
        'Demanda Geração atendida
        rtDemandaGeracaoAtendida04 = P0.Cells(A, "O")
        'Saldo Acumulado Geral
        txtSaldoAcumuladoGeral04 = P0.Cells(A, "P")
        'Crédito após Fechamento
        txtCreditoAposFechamento04 = P0.Cells(A, "Q")
        'Consumo Médio
        CM04 = P0.Cells(A, "R")
        'Rateio
        RATEIO04 = P0.Cells(A, "S")
        'txtValorEnel
        txtValorEnel_04 = P0.Cells(A, "T")
        R_Rateio = ""
      ElseIf N = 5 Then
        'UC
        rtUC05 = P0.Cells(A, "D")
        'Nome Cliente
        NomeCli05.Caption = P0.Cells(A, 5)
        'Rateio Estimado
        RATEIO05 = P0.Cells(A, "S")
        'Local no BD
        ID05 = A
        'Crédito Estimado
        rtCreditoEstimado05 = P0.Cells(A, "J")
        rtCreditoEstimado05.BackColor = RGB(216, 253, 130)
        Vkwh05 = P0.Cells(A, "K")
        'Consumo
        txtConsumo05 = P0.Cells(A, "I")
        'Crédito Geração Solar
        txtCreditoGeracaoSolar05 = P0.Cells(A, "M")
        'Valor Final
        rtValorBruto05 = P0.Cells(A, "L")
        rtValorBruto05.BackColor = RGB(220, 220, 220)
        'Vencimento
        txtVencimento05 = P0.Cells(A, "C")
        '% demanda Atendida
        rtPercDemandaAtendida05 = P0.Cells(A, "N")
        'Demanda Geração atendida
        rtDemandaGeracaoAtendida05 = P0.Cells(A, "O")
        'Saldo Acumulado Geral
        txtSaldoAcumuladoGeral05 = P0.Cells(A, "P")
        'Crédito após Fechamento
        txtCreditoAposFechamento05 = P0.Cells(A, "Q")
        'Consumo Médio
        CM05 = P0.Cells(A, "R")
        'Rateio
        RATEIO05 = P0.Cells(A, "S")
        'txtValorEnel
        txtValorEnel_05 = P0.Cells(A, "T")
        R_Rateio = ""
      ElseIf N = 6 Then
        'UC
        rtUC06 = P0.Cells(A, "D")
        'Nome Cliente
        NomeCli06.Caption = P0.Cells(A, 5)
        'Rateio Estimado
        RATEIO06 = P0.Cells(A, "S")
        'Local no BD
        ID06 = A
        'Crédito Estimado
        rtCreditoEstimado06 = P0.Cells(A, "J")
        rtCreditoEstimado06.BackColor = RGB(216, 253, 130)
        Vkwh06 = P0.Cells(A, "K")
        'Consumo
        txtConsumo06 = P0.Cells(A, "I")
        'Crédito Geração Solar
        txtCreditoGeracaoSolar06 = P0.Cells(A, "M")
        'Valor Final
        rtValorBruto06 = P0.Cells(A, "L")
        rtValorBruto06.BackColor = RGB(220, 220, 220)
        'Vencimento
        txtVencimento06 = P0.Cells(A, "C")
        '% demanda Atendida
        rtPercDemandaAtendida06 = P0.Cells(A, "N")
        'Demanda Geração atendida
        rtDemandaGeracaoAtendida06 = P0.Cells(A, "O")
        'Saldo Acumulado Geral
        txtSaldoAcumuladoGeral06 = P0.Cells(A, "P")
        'Crédito após Fechamento
        txtCreditoAposFechamento06 = P0.Cells(A, "Q")
        'Consumo Médio
        CM06 = P0.Cells(A, "R")
        'Rateio
        RATEIO06 = P0.Cells(A, "S")
        'txtValorEnel
        txtValorEnel_06 = P0.Cells(A, "T")
        R_Rateio = ""
      ElseIf N = 7 Then
        'UC
        rtUC07 = P0.Cells(A, "D")
        'Nome Cliente
        NomeCli07.Caption = P0.Cells(A, 5)
        'Rateio Estimado
        RATEIO07 = P0.Cells(A, "S")
        'Local no BD
        ID07 = A
        'Crédito Estimado
        rtCreditoEstimado07 = P0.Cells(A, "J")
        rtCreditoEstimado07.BackColor = RGB(216, 253, 130)
        Vkwh07 = P0.Cells(A, "K")
        'Consumo
        txtConsumo07 = P0.Cells(A, "I")
        'Crédito Geração Solar
        txtCreditoGeracaoSolar07 = P0.Cells(A, "M")
        'Valor Final
        rtValorBruto07 = P0.Cells(A, "L")
        rtValorBruto07.BackColor = RGB(220, 220, 220)
        'Vencimento
        txtVencimento07 = P0.Cells(A, "C")
        '% demanda Atendida
        rtPercDemandaAtendida07 = P0.Cells(A, "N")
        'Demanda Geração atendida
        rtDemandaGeracaoAtendida07 = P0.Cells(A, "O")
        'Saldo Acumulado Geral
        txtSaldoAcumuladoGeral07 = P0.Cells(A, "P")
        'Crédito após Fechamento
        txtCreditoAposFechamento07 = P0.Cells(A, "Q")
        'Consumo Médio
        CM07 = P0.Cells(A, "R")
        'Rateio
        RATEIO07 = P0.Cells(A, "S")
        'txtValorEnel
        txtValorEnel_07 = P0.Cells(A, "T")
        R_Rateio = ""
      ElseIf N = 8 Then
        'UC
        rtUC08 = P0.Cells(A, "D")
        'Nome Cliente
        NomeCli08.Caption = P0.Cells(A, 5)
        'Rateio Estimado
        RATEIO08 = P0.Cells(A, "S")
        'Local no BD
        ID08 = A
        'Crédito Estimado
        rtCreditoEstimado08 = P0.Cells(A, "J")
        rtCreditoEstimado08.BackColor = RGB(216, 253, 130)
        Vkwh08 = P0.Cells(A, "K")
        'Consumo
        txtConsumo08 = P0.Cells(A, "I")
        'Crédito Geração Solar
        txtCreditoGeracaoSolar08 = P0.Cells(A, "M")
        'Valor Final
        rtValorBruto08 = P0.Cells(A, "L")
        rtValorBruto08.BackColor = RGB(220, 220, 220)
        'Vencimento
        txtVencimento08 = P0.Cells(A, "C")
        '% demanda Atendida
        rtPercDemandaAtendida08 = P0.Cells(A, "N")
        'Demanda Geração atendida
        rtDemandaGeracaoAtendida08 = P0.Cells(A, "O")
        'Saldo Acumulado Geral
        txtSaldoAcumuladoGeral08 = P0.Cells(A, "P")
        'Crédito após Fechamento
        txtCreditoAposFechamento08 = P0.Cells(A, "Q")
        'Consumo Médio
        CM08 = P0.Cells(A, "R")
        'Rateio
        RATEIO08 = P0.Cells(A, "S")
        'txtValorEnel
        txtValorEnel_08 = P0.Cells(A, "T")
        R_Rateio = ""
      ElseIf N = 9 Then
        'UC
        rtUC09 = P0.Cells(A, "D")
        'Nome Cliente
        NomeCli09.Caption = P0.Cells(A, 5)
        'Rateio Estimado
        RATEIO09 = P0.Cells(A, "S")
        'Local no BD
        ID09 = A
        'Crédito Estimado
        rtCreditoEstimado09 = P0.Cells(A, "J")
        rtCreditoEstimado09.BackColor = RGB(216, 253, 130)
        Vkwh09 = P0.Cells(A, "K")
        'Consumo
        txtConsumo09 = P0.Cells(A, "I")
        'Crédito Geração Solar
        txtCreditoGeracaoSolar09 = P0.Cells(A, "M")
        'Valor Final
        rtValorBruto09 = P0.Cells(A, "L")
        rtValorBruto09.BackColor = RGB(220, 220, 220)
        'Vencimento
        txtVencimento09 = P0.Cells(A, "C")
        '% demanda Atendida
        rtPercDemandaAtendida09 = P0.Cells(A, "N")
        'Demanda Geração atendida
        rtDemandaGeracaoAtendida09 = P0.Cells(A, "O")
        'Saldo Acumulado Geral
        txtSaldoAcumuladoGeral09 = P0.Cells(A, "P")
        'Crédito após Fechamento
        txtCreditoAposFechamento09 = P0.Cells(A, "Q")
        'Consumo Médio
        CM09 = P0.Cells(A, "R")
        'Rateio
        RATEIO09 = P0.Cells(A, "S")
        'txtValorEnel
        txtValorEnel_09 = P0.Cells(A, "T")
        R_Rateio = ""
      ElseIf N = 10 Then
        'UC
        rtUC10 = P0.Cells(A, "D")
        'Nome Cliente
        NomeCli10.Caption = P0.Cells(A, 5)
        'Rateio Estimado
        RATEIO10 = P0.Cells(A, "S")
        'Local no BD
        ID10 = A
        'Crédito Estimado
        rtCreditoEstimado10 = P0.Cells(A, "J")
        rtCreditoEstimado10.BackColor = RGB(216, 253, 130)
        Vkwh10 = P0.Cells(A, "K")
        'Consumo
        txtConsumo10 = P0.Cells(A, "I")
        'Crédito Geração Solar
        txtCreditoGeracaoSolar10 = P0.Cells(A, "M")
        'Valor Final
        rtValorBruto10 = P0.Cells(A, "L")
        rtValorBruto10.BackColor = RGB(220, 220, 220)
        'Vencimento
        txtVencimento10 = P0.Cells(A, "C")
        '% demanda Atendida
        rtPercDemandaAtendida10 = P0.Cells(A, "N")
        'Demanda Geração atendida
        rtDemandaGeracaoAtendida10 = P0.Cells(A, "O")
        'Saldo Acumulado Geral
        txtSaldoAcumuladoGeral10 = P0.Cells(A, "P")
        'Crédito após Fechamento
        txtCreditoAposFechamento10 = P0.Cells(A, "Q")
        'Consumo Médio
        CM10 = P0.Cells(A, "R")
        'Rateio
        RATEIO10 = P0.Cells(A, "S")
        'txtValorEnel
        txtValorEnel_10 = P0.Cells(A, "T")
        R_Rateio = ""
    End If
End Sub

Private Sub CalculoGeracao()
    On Error Resume Next
    If cbPeriodoRelatorio.Text = "" Then
        Exit Sub
    ElseIf cbUnidadeGeradora.Text = "" Then
        Exit Sub
    End If
    
    If Len(cbPeriodoRelatorio) = 6 Then
        Ano = CDbl(Left(cbPeriodoRelatorio, 4))
        Mes = CDbl(Right(cbPeriodoRelatorio, 1))
    Else
        Ano = CDbl(Left(cbPeriodoRelatorio, 4))
        Mes = CDbl(Right(cbPeriodoRelatorio, 2))
    End If
    
    'calculo da Geração
    Vl1 = WorksheetFunction.SumIfs(P4.Range("E:E"), P4.Range("A:A"), Ano, P4.Range("B:B"), Mes, P4.Range("C:C"), CDbl(cbUnidadeGeradora))
    rtValorGerado = Format(Vl1, "#,##0") & " kw"
    
    'Calculo do Faturamento
    Vl1 = WorksheetFunction.SumIfs(P0.Range("L:L"), P0.Range("A:A"), Ano, P0.Range("B:B"), Mes, P0.Range("G:G"), CDbl(cbUnidadeGeradora))
    rtFaturamentoGerado = "R$ " & Format(Vl1, "#,##0.00")
    
    'Calculo do Consumo
    Vl1 = WorksheetFunction.SumIfs(P0.Range("I:I"), P0.Range("A:A"), Ano, P0.Range("B:B"), Mes, P0.Range("G:G"), CDbl(cbUnidadeGeradora))
    rtConsumoGerado = Format(Vl1, "#,##0") & " kw"
    
    'Calculo do Crédito
    Vl1 = WorksheetFunction.SumIfs(P0.Range("M:M"), P0.Range("A:A"), Ano, P0.Range("B:B"), Mes, P0.Range("G:G"), CDbl(cbUnidadeGeradora))
    rtCreditoGerado = Format(Vl1, "#,##0") & " kw"
    
End Sub

Private Sub Incluir()
    On Error Resume Next
    Dim Valor(17) As Double
    Dim NomeCliente As String
    
INICIO:
    
    If A = 1 Then
        Valor(0) = CDbl(rtUC01)
        Valor(1) = CDbl(rtCreditoEstimado01)
        Valor(2) = CDbl(txtConsumo01)
        Valor(3) = CDbl(txtCreditoGeracaoSolar01)
        Valor(4) = CDbl(Vkwh01)
        Valor(5) = CDbl(rtValorBruto01)
        'VENCIMENTO
        If txtVencimento01 = "" Then
            Valor(13) = 0
          Else
            Valor(13) = CDate(txtVencimento01)
        End If
        Valor(6) = CDbl(rtPercDemandaAtendida01)
        Valor(7) = CDbl(rtDemandaGeracaoAtendida01)
        Valor(8) = CDbl(txtSaldoAcumuladoGeral01)
        If txtCreditoAposFechamento01 = "" Then
            Valor(9) = 0
          Else
            Valor(9) = CDbl(txtCreditoAposFechamento01)
        End If
        Valor(10) = CM01
        Valor(11) = RATEIO01
        Valor(12) = txtValorEnel_01
        NomeCliente = NomeCli01.Caption
    ElseIf A = 2 Then
        Valor(0) = CDbl(rtUC02)
        Valor(1) = CDbl(rtCreditoEstimado02)
        Valor(2) = CDbl(txtConsumo02)
        Valor(3) = CDbl(txtCreditoGeracaoSolar02)
        Valor(4) = CDbl(Vkwh02)
        Valor(5) = CDbl(rtValorBruto02)
        'VENCIMENTO
        If txtVencimento02 = "" Then
            Valor(13) = 0
          Else
            Valor(13) = CDate(txtVencimento02)
        End If
        Valor(6) = CDbl(rtPercDemandaAtendida02)
        Valor(7) = CDbl(rtDemandaGeracaoAtendida02)
        Valor(8) = CDbl(txtSaldoAcumuladoGeral02)
        If txtCreditoAposFechamento02 = "" Then
            Valor(9) = 0
          Else
            Valor(9) = CDbl(txtCreditoAposFechamento02)
        End If
        Valor(10) = CM02
        Valor(11) = RATEIO02
        Valor(12) = txtValorEnel_02
        NomeCliente = NomeCli02.Caption
    ElseIf A = 3 Then
        Valor(0) = CDbl(rtUC03)
        Valor(1) = CDbl(rtCreditoEstimado03)
        Valor(2) = CDbl(txtConsumo03)
        Valor(3) = CDbl(txtCreditoGeracaoSolar03)
        Valor(4) = CDbl(Vkwh03)
        Valor(5) = CDbl(rtValorBruto03)
        'VENCIMENTO
        If txtVencimento03 = "" Then
            Valor(13) = 0
          Else
            Valor(13) = CDate(txtVencimento03)
        End If
        Valor(6) = CDbl(rtPercDemandaAtendida03)
        Valor(7) = CDbl(rtDemandaGeracaoAtendida03)
        Valor(8) = CDbl(txtSaldoAcumuladoGeral03)
        If txtCreditoAposFechamento03 = "" Then
            Valor(9) = 0
          Else
            Valor(9) = CDbl(txtCreditoAposFechamento03)
        End If
        Valor(10) = CM03
        Valor(11) = RATEIO03
        Valor(12) = txtValorEnel_03
        NomeCliente = NomeCli03.Caption
    ElseIf A = 4 Then
        Valor(0) = CDbl(rtUC04)
        Valor(1) = CDbl(rtCreditoEstimado04)
        Valor(2) = CDbl(txtConsumo04)
        Valor(3) = CDbl(txtCreditoGeracaoSolar04)
        Valor(4) = CDbl(Vkwh04)
        Valor(5) = CDbl(rtValorBruto04)
        'VENCIMENTO
        If txtVencimento04 = "" Then
            Valor(13) = 0
          Else
            Valor(13) = CDate(txtVencimento04)
        End If
        Valor(6) = CDbl(rtPercDemandaAtendida04)
        Valor(7) = CDbl(rtDemandaGeracaoAtendida04)
        Valor(8) = CDbl(txtSaldoAcumuladoGeral04)
        If txtCreditoAposFechamento04 = "" Then
            Valor(9) = 0
          Else
            Valor(9) = CDbl(txtCreditoAposFechamento04)
        End If
        Valor(10) = CM04
        Valor(11) = RATEIO04
        Valor(12) = txtValorEnel_04
        NomeCliente = NomeCli04.Caption
    ElseIf A = 5 Then
        Valor(0) = CDbl(rtUC05)
        Valor(1) = CDbl(rtCreditoEstimado05)
        Valor(2) = CDbl(txtConsumo05)
        Valor(3) = CDbl(txtCreditoGeracaoSolar05)
        Valor(4) = CDbl(Vkwh05)
        Valor(5) = CDbl(rtValorBruto05)
        'VENCIMENTO
        If txtVencimento05 = "" Then
            Valor(13) = 0
          Else
            Valor(13) = CDate(txtVencimento05)
        End If
        Valor(6) = CDbl(rtPercDemandaAtendida05)
        Valor(7) = CDbl(rtDemandaGeracaoAtendida05)
        Valor(8) = CDbl(txtSaldoAcumuladoGeral05)
        If txtCreditoAposFechamento05 = "" Then
            Valor(9) = 0
          Else
            Valor(9) = CDbl(txtCreditoAposFechamento05)
        End If
        Valor(10) = CM05
        Valor(11) = RATEIO05
        Valor(12) = txtValorEnel_05
        NomeCliente = NomeCli05.Caption
    ElseIf A = 6 Then
        Valor(0) = CDbl(rtUC06)
        Valor(1) = CDbl(rtCreditoEstimado06)
        Valor(2) = CDbl(txtConsumo06)
        Valor(3) = CDbl(txtCreditoGeracaoSolar06)
        Valor(4) = CDbl(Vkwh06)
        Valor(5) = CDbl(rtValorBruto06)
        'VENCIMENTO
        If txtVencimento06 = "" Then
            Valor(13) = 0
          Else
            Valor(13) = CDate(txtVencimento06)
        End If
        Valor(6) = CDbl(rtPercDemandaAtendida06)
        Valor(7) = CDbl(rtDemandaGeracaoAtendida06)
        Valor(8) = CDbl(txtSaldoAcumuladoGeral06)
        If txtCreditoAposFechamento06 = "" Then
            Valor(9) = 0
          Else
            Valor(9) = CDbl(txtCreditoAposFechamento06)
        End If
        Valor(10) = CM06
        Valor(11) = RATEIO06
        Valor(12) = txtValorEnel_06
        NomeCliente = NomeCli06.Caption
    ElseIf A = 7 Then
        Valor(0) = CDbl(rtUC07)
        Valor(1) = CDbl(rtCreditoEstimado07)
        Valor(2) = CDbl(txtConsumo07)
        Valor(3) = CDbl(txtCreditoGeracaoSolar07)
        Valor(4) = CDbl(Vkwh07)
        Valor(5) = CDbl(rtValorBruto07)
        'VENCIMENTO
        If txtVencimento07 = "" Then
            Valor(13) = 0
          Else
            Valor(13) = CDate(txtVencimento07)
        End If
        Valor(6) = CDbl(rtPercDemandaAtendida07)
        Valor(7) = CDbl(rtDemandaGeracaoAtendida07)
        Valor(8) = CDbl(txtSaldoAcumuladoGeral07)
        If txtCreditoAposFechamento07 = "" Then
            Valor(9) = 0
          Else
            Valor(9) = CDbl(txtCreditoAposFechamento07)
        End If
        Valor(10) = CM07
        Valor(11) = RATEIO07
        Valor(12) = txtValorEnel_07
        NomeCliente = NomeCli07.Caption
      ElseIf A = 8 Then
        Valor(0) = CDbl(rtUC08)
        Valor(1) = CDbl(rtCreditoEstimado08)
        Valor(2) = CDbl(txtConsumo08)
        Valor(3) = CDbl(txtCreditoGeracaoSolar08)
        Valor(4) = CDbl(Vkwh08)
        Valor(5) = CDbl(rtValorBruto08)
        'VENCIMENTO
        If txtVencimento08 = "" Then
            Valor(13) = 0
          Else
            Valor(13) = CDate(txtVencimento08)
        End If
        Valor(6) = CDbl(rtPercDemandaAtendida08)
        Valor(7) = CDbl(rtDemandaGeracaoAtendida08)
        Valor(8) = CDbl(txtSaldoAcumuladoGeral08)
        If txtCreditoAposFechamento08 = "" Then
            Valor(9) = 0
          Else
            Valor(9) = CDbl(txtCreditoAposFechamento08)
        End If
        Valor(10) = CM08
        Valor(11) = RATEIO08
        Valor(12) = txtValorEnel_08
        NomeCliente = NomeCli08.Caption
      ElseIf A = 9 Then
        Valor(0) = CDbl(rtUC09)
        Valor(1) = CDbl(rtCreditoEstimado09)
        Valor(2) = CDbl(txtConsumo09)
        Valor(3) = CDbl(txtCreditoGeracaoSolar09)
        Valor(4) = CDbl(Vkwh09)
        Valor(5) = CDbl(rtValorBruto09)
        'VENCIMENTO
        If txtVencimento09 = "" Then
            Valor(13) = 0
          Else
            Valor(13) = CDate(txtVencimento09)
        End If
        Valor(6) = CDbl(rtPercDemandaAtendida09)
        Valor(7) = CDbl(rtDemandaGeracaoAtendida09)
        Valor(8) = CDbl(txtSaldoAcumuladoGeral09)
        If txtCreditoAposFechamento09 = "" Then
            Valor(9) = 0
          Else
            Valor(9) = CDbl(txtCreditoAposFechamento09)
        End If
        Valor(10) = CM09
        Valor(11) = RATEIO09
        Valor(12) = txtValorEnel_09
        NomeCliente = NomeCli09.Caption
      ElseIf A = 10 Then
        Valor(0) = CDbl(rtUC10)
        Valor(1) = CDbl(rtCreditoEstimado10)
        Valor(2) = CDbl(txtConsumo10)
        Valor(3) = CDbl(txtCreditoGeracaoSolar10)
        Valor(4) = CDbl(Vkwh10)
        Valor(5) = CDbl(rtValorBruto10)
        'VENCIMENTO
        If txtVencimento10 = "" Then
            Valor(13) = 0
          Else
            Valor(13) = CDate(txtVencimento10)
        End If
        Valor(6) = CDbl(rtPercDemandaAtendida10)
        Valor(7) = CDbl(rtDemandaGeracaoAtendida10)
        Valor(8) = CDbl(txtSaldoAcumuladoGeral10)
        If txtCreditoAposFechamento10 = "" Then
            Valor(9) = 0
          Else
            Valor(9) = CDbl(txtCreditoAposFechamento10)
        End If
        Valor(10) = CM10
        Valor(11) = RATEIO10
        Valor(12) = txtValorEnel_10
        NomeCliente = NomeCli10.Caption
    End If
    'Ano
    P0.Range("A" & L) = Ano
    'Mês
    P0.Range("B" & L) = Mes
    'DATA VENCIMENTO
    If Valor(13) = 0 Then
        P0.Range("C" & L) = Empty
      Else
        P0.Range("C" & L) = Format(Valor(13), "dd/mm/yyyy")
    End If
    'UC
    P0.Range("D" & L) = Valor(0)
    'NOME CLIENTE
    P0.Range("E" & L) = NomeCliente
    'kwh
    P0.Range("F" & L) = Valor(1)
    'UG
    P0.Range("G" & L) = CDbl(cbUnidadeGeradora)
    'NOME FORNECEDOR
    P0.Range("H" & L) = cbUnidadeGeradora.Column(1)
    'CONSUMO MENSAL
    P0.Range("I" & L) = Valor(2)
    'kw/h
    P0.Range("J" & L) = Valor(1)
    'CREDITO GERAÇÃO SOLAR KWH
    P0.Range("K" & L) = Valor(4)
    'VALOR Kwh
    P0.Range("L" & L) = Valor(5)
    'CREDITO SOLAR TOTAL DO MÊS kwh
    P0.Range("M" & L) = Valor(3)
    '% DEMANDA ATENDIDA
    P0.Range("N" & L) = Valor(6)
    'DEMANDA GERAÇÃO ATENDIDA Kwh
    P0.Range("O" & L) = Valor(7)
    'SALDO ACUMULADO GERAL Kwh
    P0.Range("P" & L) = Valor(8)
    'DESCONTO ENEL
    P0.Range("Q" & L) = Valor(9)
    'CONSUMO MÉDIO
    P0.Range("R" & L) = Valor(10)
    'RATEIO
    P0.Range("S" & L) = Valor(11)
    'VALOR ENEL
    P0.Range("T" & L) = Valor(12)
End Sub

Private Sub OcultarTudo()
    On Error Resume Next
    Ocultar_10
    Ocultar_9
    Ocultar_8
    Ocultar_7
    Ocultar_6
    Ocultar_5
    Ocultar_4
    Ocultar_3
    Ocultar_2
End Sub

Private Sub ProcuraLinhaParaAlterar(AN As String, M1 As String, UG As String, UC As String)
    Dim AN1 As String, M2 As String, UC1 As String, UG1 As String
    L = P0.Cells(P0.Rows.Count, 1).End(xlUp).Row
    For B = 2 To L
        AN1 = P0.Cells(B, "A")
        M2 = P0.Cells(B, "B")
        UG1 = P0.Cells(B, "G")
        UC1 = P0.Cells(B, "D")
        If AN = AN1 And M1 = M2 And UG = UG1 And UC = UC1 Then
            L = B
            Exit For
        End If
    Next B
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        P1.btConsumo.BackColor = &H8000000F
        P1.btConsumo.ForeColor = RGB(0, 0, 0)
    End If
End Sub
