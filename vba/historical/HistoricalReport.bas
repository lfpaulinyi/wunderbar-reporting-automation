Attribute VB_Name = "HistoricalReport"
' Historical source by Luis Felipe Paulinyi; portfolio redactions and comment translation (2026).
' Archive for code review only; requires the original-era workbook layout.
' Internal references and old workbook-specific test paths removed.
Sub Macro1()
'
' Macro1 generates an HTML report for an internal portal.
'

Dim qual1 As String
Dim perc1 As Double
Dim erro As Boolean
Dim Servico1, Servico2, Servico3 As String
Dim arquivo As String
Dim Assunto_DDA(12), Assunto_CHAT(20) As String
Dim Quant_DDA(12), Quant_CHAT(20) As Integer

arquivo = Application.GetOpenFilename(, , "Open workbook")
Workbooks.Open arquivo



Sheets("1 General - Data").Visible = True
Sheets("2 In Person - Data").Visible = True
Sheets("3 Cases - Data").Visible = True
Sheets("4 Contact - Data").Visible = True
Sheets("5 Chat - Data").Visible = True

erro = False

' Get the current date.
hoje = Date
dia_semana = Weekday(hoje)
If dia_semana = 2 Then hoje = hoje - 2

' #################################################################
' IN-PERSON SERVICE
' #################################################################

' Retrieve service counts for the two reporting days.
Sheets("1 General - Data").Activate
i = 1
While Cells(i, 1) <> hoje - 1 And Cells(i, 1) <> ""
    i = i + 1
Wend
' Display an error message if the reporting date cannot be found.
If Cells(i, 1) = "" Then
    MsgBox ("Não foi localizada a informação de ATENDIMENTO PRESENCIAL para a elaboração do texto")
    erro = True
End If
' Find national totals for the day and the previous day.

If erro = False Then
    While Cells(i, 2) <> "NATIONAL"
        i = i + 1
    Wend
    QAP_ontem = Cells(i, 3)
    CHAT_ontem = Cells(i, 4)
    CCORP_ontem = Cells(i, 7)
    eCAC_ontem = Cells(i, 8)
    If dia_semana = 3 Then
        QAP_anterior = Cells(i - 33, 3)
        DDA_anterior = Cells(i - 33, 5)
        CHAT_anterior = Cells(i - 33, 4)
        CCORP_anterior = Cells(i - 33, 7)
        eCAC_anterior = Cells(i - 33, 8)
    Else
        QAP_anterior = Cells(i - 11, 3)
        DDA_anterior = Cells(i - 11, 5)
        CHAT_anterior = Cells(i - 11, 4)
        CCORP_anterior = Cells(i - 11, 7)
        eCAC_anterior = Cells(i - 11, 8)
    End If
    ' Calculate the percentage increase or decrease.
    If QAP_ontem > QAP_anterior Then
        qualQAP = "aumento de"
        percQAP = Format(((QAP_ontem / QAP_anterior) - 1) * 100, "0.00")
        Else
            If QAP_ontem = QAP_anterior Then
                qualQAP = "estabilidade"
                percQAP = ""
            Else
                qualQAP = "redução de"
                percQAP = Format(((QAP_ontem / QAP_anterior) - 1) * 100 * -1, "0.00")
            End If
    End If
End If

' Find the most requested services.
Sheets("2 In Person - Data").Activate
i = 1
While Cells(i, 1) <> hoje - 1 And Cells(i, 1) <> ""
    i = i + 1
Wend
If Cells(i, 1) = "" Then
    MsgBox ("Não foi localizada a informação de atendimento presencial para a elaboração do texto")
    erro = True
End If
If erro = False Then
    linha_inicial = i
    While Cells(i, 1) <> ""
        i = i + 1
    Wend
    linha_final = i - 2
    If Cells(linha_final, 6) > 0.9 Then linha_final = linha_final - 1
    If Cells(linha_final - 1, 6) > 0.9 Then linha_final = linha_final - 2
    maior = 0
    linha_maior = linha_inicial
    For i = linha_inicial To linha_final
        valor = Cells(i, 5)
        If valor > maior Then
            maior = valor
            linha_maior = i
        End If
    Next i
    maior2 = 0
    linha_maior2 = linha_inicial
    For i = linha_inicial To linha_final
        If i <> linha_maior Then
            valor = Cells(i, 5)
            If valor > maior2 Then
                maior2 = valor
                linha_maior2 = i
            End If
        End If
    Next i
    maior3 = 0
    linha_maior3 = linha_inicial
    For i = linha_inicial To linha_final
        If i <> linha_maior And i <> linha_maior2 Then
            valor = Cells(i, 5)
            If valor > maior3 Then
                maior3 = valor
                linha_maior3 = i
            End If
        End If
    Next i
Servico1 = Cells(linha_maior, 4)
perc1 = Cells(linha_maior, 6) * 100
Servico2 = Cells(linha_maior2, 4)
perc2 = Cells(linha_maior2, 6) * 100
Servico3 = Cells(linha_maior3, 4)
perc3 = Cells(linha_maior3, 6) * 100
Perc_tot = (perc1 + perc2 + perc3)

End If

' #################################################################
' CONTACT CENTER
' #################################################################

Sheets("4 Contact - Data").Activate
i = 1
While Cells(i, 1) <> hoje - 1 And Cells(i, 1) <> ""
    i = i + 1
Wend
' Display an error message if the reporting date cannot be found.
If Cells(i, 1) = "" Then
    MsgBox ("Não foi localizada a informação do FALE CONOSCO para a elaboração do texto")
    erro = True
End If
If erro = False Then
    While Cells(i, 2) <> "National"
        i = i + 1
    Wend
    Fale_acessos = Cells(i, 3)
    Fale_msg = Cells(i, 4)
End If

' #################################################################
' DIGITAL CASES
' #################################################################
Sheets("3 Cases - Data").Activate

i = 1
j = 1
While Cells(i, 1) <> hoje - 1 And Cells(i, 1) <> ""
    i = i + 1
Wend
' Display an error message if the reporting date cannot be found.
If Cells(i, 1) = "" Then
    MsgBox ("Não foi localizada a informação do FALE CONOSCO para a elaboração do texto")
    erro = True
End If
If erro = False Then
    Assunto_DDA(j) = Cells(i, 3)
    Quant_DDA(j) = 0
    While Cells(i, 3) = Assunto_DDA(j)
        i = i + 1
    Wend
    Quant_DDA(j) = Cells(i - 1, 4)
    j = j + 1
    Assunto_DDA(j) = Cells(i, 3)
    
    If dia_semana = 2 Then
        While Assunto_DDA(j) <> Assunto_DDA(1)
            Quant_DDA(j) = 0
            While Cells(i, 3) = Assunto_DDA(j)
                i = i + 1
            Wend
            Quant_DDA(j) = Cells(i - 1, 4)
            j = j + 1
            Assunto_DDA(j) = Cells(i, 3)
        Wend
        Else
            While Assunto_DDA(j) <> ""  'Assunto_DDA(1)
                Quant_DDA(j) = 0
                While Cells(i, 3) = Assunto_DDA(j)
                    i = i + 1
                Wend
                Quant_DDA(j) = Cells(i - 1, 4)
                j = j + 1
                Assunto_DDA(j) = Cells(i, 3)
            Wend
    End If
    assuntos = j - 1
    Maior_DDA = 1
    Total_DDA = Quant_DDA(1)
    For i = 2 To assuntos
        If Quant_DDA(i) > Quant_DDA(Maior_DDA) Then Maior_DDA = i
        Total_DDA = Total_DDA + Quant_DDA(i)
    Next i
    Perc_DDA2 = (Quant_DDA(Maior_DDA) / Total_DDA) * 100
    
    If Total_DDA > DDA_anterior Then
    qual_DDA = "aumento de "
    Perc_DDA = ((Total_DDA / DDA_anterior) - 1) * 100
        Else
            If Total_DDA = DDA_anterior Then
                qual_DDA = "estabilidade"
                Perc_DDA = ""
            Else
            qual_DDA = "redução de "
            Perc_DDA = ((Total_DDA / DDA_anterior) - 1) * 100 * -1
            End If
    End If

End If
' #################################################################
' CHAT
' #################################################################
Sheets("5 Chat - Data").Activate
i = 1
While Cells(i, 1) <> hoje - 1 And Cells(i, 1) <> ""
    i = i + 1
Wend
' Display an error message if the reporting date cannot be found.
If Cells(i, 1) = "" Then
    MsgBox ("Não foi localizada a informação do CHAT para a elaboração do texto")
    erro = True
End If
DR = 0
Assunto_CHAT(1) = Cells(i, 5)
tot_assunto_chat = 1
If erro = False Then
    While Cells(i, 1) = hoje - 1
        DR = DR + Cells(i, 4)
        For j = 1 To tot_assunto_chat
            If Cells(i, 5) = Assunto_CHAT(j) Then
                novo_assunto = False
                Quant_CHAT(j) = Quant_CHAT(j) + Cells(i, 3)
                j = tot_assunto_chat
            Else
                novo_assunto = True
            End If
        Next j
        If novo_assunto = True Then
            tot_assunto_chat = tot_assunto_chat + 1
            Assunto_CHAT(tot_assunto_chat) = Cells(i, 5)
            Quant_CHAT(tot_assunto_chat) = Cells(i, 3)
        End If
        i = i + 1
    Wend
    
    
    Maior_Chat = 1
    Total_Maior_CHAT = Quant_CHAT(1)
    For i = 2 To tot_assunto_chat
        If Quant_CHAT(i) > Quant_CHAT(Maior_Chat) Then Maior_Chat = i
    Next i
    Perc_chat2 = (Quant_CHAT(Maior_Chat) / CHAT_ontem) * 100
    
    
    If CHAT_ontem > CHAT_anterior Then
    qual_CHAT = "aumento de "
    Perc_CHAT = ((CHAT_ontem / CHAT_anterior) - 1) * 100
        Else
            If CHAT_ontem = CHAT_anterior Then
                qual_CHAT = "estabilidade"
                Perc_CHAT = ""
            Else
            qual_CHAT = "redução de "
            Perc_CHAT = ((CHAT_ontem / CHAT_anterior) - 1) * 100 * -1
            End If
    End If
End If
' #################################################################
' SHARED MAILBOX
' #################################################################

If erro = False Then
    If CCORP_ontem > CCORP_anterior Then
    qual_CCORP = "aumento de "
    perc_CCORP = ((CCORP_ontem / CCORP_anterior) - 1) * 100
        Else
            If CCORP_ontem = CCORP_anterior Then
                qual_CCORP = "estabilidade"
                perc_CCORP = ""
            Else
            qual_CCORP = "redução de "
            perc_CCORP = ((CCORP_ontem / CCORP_anterior) - 1) * 100 * -1
            End If
    End If
End If

' #################################################################
' SELF-SERVICE PORTAL
' #################################################################

If erro = False Then
    If eCAC_ontem > eCAC_anterior Then
    qual_eCAC = "aumento de "
    perc_eCAC = ((eCAC_ontem / eCAC_anterior) - 1) * 100
        Else
            If eCAC_ontem = eCAC_anterior Then
                qual_eCAC = "estabilidade"
                perc_eCAC = ""
            Else
            qual_eCAC = "redução de "
            perc_eCAC = ((eCAC_ontem / eCAC_anterior) - 1) * 100 * -1
            End If
    End If
End If




' #################################################################
' FILE OUTPUT
' #################################################################
' Write the HTML file only if no errors were encountered when reading the workbook.
If erro = False Then
    Open "relatorio_wunderbar.txt" For Output As #1
    ' Begin writing the output file.
    Print #1, "<p> </p>"
    ' Internal portal asset or link removed from this portfolio edition.
    Print #1, "<p style=""text-align: justify; "">O Painel diário do Atendimento consolida os principais dados do atendimento presencial e dos canais virtuais (Online chat, DDA, Fale Conosco, Caixas Corporativas e Portal Self-service portal), com dados a partir de janeiro de 2020.</p>"
    Print #1, "<blockquote class=""pullquote"" style=""text-align: justify; "">Última atualização: " & Date & "</blockquote>"
    Print #1, "<table class=""invisible"">"
    Print #1, "<tbody>"
    Print #1, "<tr>"
    ' Internal portal asset or link removed from this portfolio edition.
    Print #1, "</tr>"
    Print #1, "</tbody>"
    Print #1, "</table>"
    Print #1, "<p style=""text-align: center; ""> </p>"
    Print #1, "<h2 style=""text-align: center; "">Análise comparativa dos dados</h2>"
    Print #1, "<p style=""text-align: center; "">(baseada no último dia útil de atendimento)</p>"
    Print #1, "<h3>Atendimento Presencial</h3>"
    Print #1, "<p>1. Foram realizados " & Format(QAP_ontem, "#,###") & " atendimentos presenciais, representando " & qualQAP & " " & percQAP & "% comparando-se com o dia útil anterior (" & Format(QAP_anterior, "#,###") & ").</p>"
    Print #1, "<p>2. Os três serviços mais procurados (" & Format(Perc_tot, "##.##") & "%) foram:</p>"
    Print #1, "<p>- " & Servico1 & " (" & Format(perc1, "##.##") & "%)</p>"
    Print #1, "<p>- " & Servico2 & " (" & Format(perc2, "##.##") & "%)</p>"
    Print #1, "<p>- " & Servico3 & " (" & Format(perc3, "##.##") & "%)</p>"
    Print #1, "<h3>Fale Conosco</h3>"
    Print #1, "<p>1. O canal Fale Conosco recebeu " & Format(Fale_acessos, "#,###") & " consultas de contribuintes, tendo sido formuladas " & Format(Fale_msg, "#,###") & " mensagens para tratamento.</p>"
    Print #1, "<h3>DDA</h3>"
    Print #1, "<p>1. Foram recebidos " & Format(Total_DDA, "#,###") & " dossiês, representando " & qual_DDA & Format(Perc_DDA, "#.##") & "% comparando-se com o dia útil anterior (" & Format(DDA_anterior, "#,###") & ").</p>"
    Print #1, "<p>2. O serviço mais procurado foi " & Assunto_DDA(Maior_DDA) & " (" & Format(Quant_DDA(Maior_DDA), "#,###") & ") representando " & Format(Perc_DDA2, "#.##") & "% do volume da demanda total.</p>"
    Print #1, "<h3>Online chat</h3>"
    Print #1, "<p>1.  Foram realizados " & Format(CHAT_ontem, "#,###") & " atendimentos pelo canal Online chat, representando " & qual_CHAT & Format(Perc_CHAT, "#.##") & "% comparando-se com o dia útil anterior (" & Format(CHAT_anterior, "#,###") & ").</p>"
    Print #1, "<p>2. A demanda reprimida diária foi de " & Format(DR, "#,###") & ".</p>"
    Print #1, "<p>3. O grupo de assuntos mais procurado foi """ & Assunto_CHAT(Maior_Chat) & """, com " & Format(Perc_chat2, "#.##") & "% do total.</p>"
    Print #1, "<h3>Caixas Corporativas</h3>"
    Print #1, "<p>1.  O quantitativo de mensagens recebidas através das Caixas Corporativas (" & Format(CCORP_ontem, "#,###") & ") apresentou " & qual_CCORP & Format(perc_CCORP, "#.##") & "% comparando-se com o dia útil anterior (" & Format(CCORP_anterior, "#,###") & ").</p>"
    Print #1, "<h3>Portal Self-service portal</h3>"
    Print #1, "<p>1. O número de acessos ao Portal (" & Format(eCAC_ontem, "#,###") & ") apresentou " & qual_eCAC & Format(perc_eCAC, "#.##") & "% comparando-se com o dia útil anterior (" & Format(eCAC_anterior, "#,###") & ").</p>"
    Print #1, "<div style=""text-align: justify; "">"
    Print #1, "<table class=""invisible"">"
    Print #1, "<tbody>"
    Print #1, "<tr>"
    Print #1, "<th></th><th></th>"
    Print #1, "</tr>"
    Print #1, "<tr>"
    Print #1, "<td></td>"
    Print #1, "<td></td>"
    Print #1, "</tr>"
    Print #1, "<tr>"
    Print #1, "<td></td>"
    Print #1, "<td></td>"
    Print #1, "</tr>"
    Print #1, "<tr>"
    Print #1, "<td></td>"
    Print #1, "<td></td>"
    Print #1, "</tr>"
    Print #1, "<tr>"
    Print #1, "<td></td>"
    Print #1, "<td></td>"
    Print #1, "</tr>"
    Print #1, "</tbody>"
    Print #1, "</table>"
    Print #1, "</div>"
    Print #1, "<div style=""text-align: justify; ""></div>"
    Print #1, "<div style=""text-align: justify; ""></div>"
    Print #1, "<div style=""text-align: justify; ""></div>"
    Print #1, "<div style=""text-align: justify; ""></div>"
    Print #1, "<div style=""text-align: justify; ""></div>"
    Print #1, "<div style=""text-align: justify; ""></div>"
    ' Internal portal asset or link removed from this portfolio edition.

    Close #1
End If


    ActiveWorkbook.Close


End Sub
