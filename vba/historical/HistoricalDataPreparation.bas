Attribute VB_Name = "HistoricalDataPreparation"
' Historical source by Luis Felipe Paulinyi; portfolio redactions and comment translation (2026).
' Archive for code review only; requires the original-era workbook layout.
' Internal references and old workbook-specific test paths removed.
Sub Macro2()
'
' Macro2 prepares the workbook for data entry.
'

'
' Open the file.
Dim DDA(11) As String

arquivo = Application.GetOpenFilename(, , "Open workbook")
Workbooks.Open arquivo


hoje = Date

' Make the general data sheet visible.
Sheets("1 General - Data").Visible = True
Sheets("4 Contact - Data").Visible = True
Sheets("3 Cases - Data").Visible = True
Sheets("6 Mailboxes - Data").Visible = True

dia_semana = Weekday(hoje)

' #########################################
' # GENERAL DATA SHEET
' #########################################
Sheets("1 General - Data").Activate

' Count the rows already populated.
i = 1
While Cells(i, 1) <> ""
    i = i + 1
Wend
linha_i_cinza = i
linha_f_cinza = i + 9
linha_i = i

If dia_semana = 2 Then
    For k = 1 To 3
        For j = 1 To 9
            Cells(i, 2) = "Region0" & j
            Cells(i, 1) = hoje - 4 + k
            Cells(i, 9) = ""
            i = i + 1
        Next j
        Cells(i, 2) = "Region10"
        Cells(i, 1) = hoje - 4 + k
        Cells(i, 9) = ""
        i = i + 1
        Cells(i, 2) = "NATIONAL"
        Cells(i, 1) = hoje - 4 + k
        If k = 1 Then Cells(i, 3) = "=SUM(R[-10]C:R[-1]C)"

        i = i + 1
        
        If k = 1 Then
            Range("H" & linha_i_cinza & ":I" & linha_f_cinza).Select
            With Selection.Interior
                .Pattern = xlSolid
                .PatternColorIndex = xlAutomatic
                .ThemeColor = xlThemeColorDark2
                .TintAndShade = -0.499984740745262
                .PatternTintAndShade = 0
            End With
            Range("F" & linha_i_cinza & ":F" & linha_f_cinza).Select
            With Selection.Interior
                .Pattern = xlSolid
                .PatternColorIndex = xlAutomatic
                .ThemeColor = xlThemeColorDark2
                .TintAndShade = -0.499984740745262
                .PatternTintAndShade = 0
            End With
            Range("D" & linha_i_cinza & ":D" & linha_f_cinza).Select
            With Selection.Interior
                .Pattern = xlSolid
                .PatternColorIndex = xlAutomatic
                .ThemeColor = xlThemeColorDark2
                .TintAndShade = -0.499984740745262
                .PatternTintAndShade = 0
            End With
        Else
            Range("H" & linha_i_cinza & ":I" & linha_f_cinza).Select
                With Selection.Interior
                .Pattern = xlSolid
                .PatternColorIndex = xlAutomatic
                .ThemeColor = xlThemeColorDark2
                .TintAndShade = -0.499984740745262
                .PatternTintAndShade = 0
            End With
            Range("F" & linha_i_cinza & ":F" & linha_f_cinza).Select
            With Selection.Interior
                .Pattern = xlSolid
                .PatternColorIndex = xlAutomatic
                .ThemeColor = xlThemeColorDark2
                .TintAndShade = -0.499984740745262
                .PatternTintAndShade = 0
            Range("C" & linha_i_cinza & ":D" & linha_f_cinza + 1).Select
            With Selection.Interior
                .Pattern = xlSolid
                .PatternColorIndex = xlAutomatic
                .ThemeColor = xlThemeColorDark2
                .TintAndShade = -0.499984740745262
                .PatternTintAndShade = 0
            End With

            End With
        End If
    linha_i_cinza = i
    linha_f_cinza = i + 9

    Next k


Else
    For j = 1 To 9
        Cells(i, 2) = "Region0" & j
        Cells(i, 1) = hoje - 1
        Cells(i, 9) = ""
        i = i + 1
    Next j
    Cells(i, 2) = "Region10"
    Cells(i, 1) = hoje - 1
    Cells(i, 9) = ""
    i = i + 1
    Cells(i, 2) = "NATIONAL"
    Cells(i, 1) = hoje - 1
    Cells(i, 3) = "=SUM(R[-10]C:R[-1]C)"
    i = i + 1

    Range("H" & linha_i_cinza & ":I" & linha_f_cinza).Select
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorDark2
        .TintAndShade = -0.499984740745262
        .PatternTintAndShade = 0
    End With
    Range("F" & linha_i_cinza & ":F" & linha_f_cinza).Select
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorDark2
        .TintAndShade = -0.499984740745262
        .PatternTintAndShade = 0
    End With
    Range("D" & linha_i_cinza & ":D" & linha_f_cinza).Select
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorDark2
        .TintAndShade = -0.499984740745262
        .PatternTintAndShade = 0
    End With
End If

' #########################################
' # CONTACT CENTER DATA SHEET
' #########################################
Sheets("4 Contact - Data").Activate

' Count the rows already populated.
i = 1
While Cells(i, 1) <> ""
    i = i + 1
Wend

If dia_semana = 2 Then
    For k = 1 To 3
        For j = 1 To 10
            If j < 4 Then
                Cells(i, 2) = "Contact0" & j
                Cells(i, 1) = hoje - 4 + k
                Cells(i, 9) = ""
                i = i + 1
            Else
                Cells(i, 2) = "Contact0" & j - 1
                Cells(i, 1) = hoje - 4 + k
                Cells(i, 9) = ""
                i = i + 1
            End If
            If j = 4 Then
                Cells(i - 1, 2) = "Contact03A"
                Cells(i - 1, 1) = hoje - 4 + k
            End If
        Next j
        Cells(i, 2) = "Contact10"
        Cells(i, 1) = hoje - 4 + k
        Cells(i, 9) = ""
        i = i + 1
        Cells(i, 2) = "National"
        Cells(i, 1) = hoje - 4 + k
        i = i + 1
    Next k
Else
    For j = 1 To 10
        If j < 4 Then
            Cells(i, 2) = "Contact0" & j
            Cells(i, 1) = hoje - 1
            Cells(i, 9) = ""
            i = i + 1
        Else
            Cells(i, 2) = "Contact0" & j - 1
            Cells(i, 1) = hoje - 1
            Cells(i, 9) = ""
            i = i + 1
        End If
        If j = 4 Then
            Cells(i - 1, 2) = "Contact03A"
            Cells(i - 1, 1) = hoje - 1
        End If
    Next j
    Cells(i, 2) = "Contact10"
    Cells(i, 1) = hoje - 1
    Cells(i, 9) = ""
    i = i + 1
    Cells(i, 2) = "National"
    Cells(i, 1) = hoje - 1
    i = i + 1
End If


' #########################################
' # SHARED MAILBOX DATA SHEET
' #########################################
Sheets("6 Mailboxes - Data").Activate

' Count the rows already populated.
i = 1
While Cells(i, 1) <> ""
    i = i + 1
Wend
Linha_i_CCorp = i

If dia_semana = 2 Then
    For k = 1 To 3
        For j = 1 To 9
            Cells(i, 2) = "Region0" & j
            Cells(i, 1) = hoje - 4 + k
            i = i + 1
        Next j
        Cells(i, 2) = "Region10"
        Cells(i, 1) = hoje - 4 + k
        i = i + 1
        Cells(i, 2) = "National"
        Cells(i, 1) = hoje - 4 + k
        i = i + 1
    Next k
    
    r = linha_i - i + 33
    Sheets("1 General - Data").Activate
    
    ' Copy shared mailbox information to the general data sheet.
    For j = 1 To 33
        Cells(linha_i + j - 1, 7) = "='6 Mailboxes - Data'!R[-" & r & "]C[-4]"
    Next j



Else
    For j = 1 To 10
        If j < 10 Then
            Cells(i, 2) = "Region0" & j
            Cells(i, 1) = hoje - 1
            Cells(i, 9) = ""
            i = i + 1
        Else
            Cells(i, 2) = "Region10"
            Cells(i, 1) = hoje - 1
            Cells(i, 9) = ""
            i = i + 1
        End If
    Next j
    Cells(i, 2) = "National"
    Cells(i, 1) = hoje - 1
    i = i + 1
    r = linha_i - i + 11
    Sheets("1 General - Data").Activate
    
    ' Copy shared mailbox information to the general data sheet.
    For j = 1 To 11
        Cells(linha_i + j - 1, 7) = "='6 Mailboxes - Data'!R[-" & r & "]C[-4]"
    Next j
End If

' #########################################
' # DIGITAL CASES DATA SHEET
' #########################################
Sheets("3 Cases - Data").Activate

' Count the rows already populated.
i = 1
While Cells(i, 1) <> ""
    i = i + 1
Wend

DDA(1) = "Business registration"
DDA(2) = "Compliance certificate"
DDA(3) = "Service category 03"
DDA(4) = "Service category 04"
DDA(5) = "Payment correction"
DDA(6) = "Service category 06"
DDA(7) = "Authorization"
DDA(8) = "Service category 08"
DDA(9) = "Service category 09"
DDA(10) = "Service category 10"
DDA(11) = "Service category 11"

If dia_semana = 2 Then
    For m = 1 To 3
        For j = 1 To 11
            For k = 1 To 10
                If k < 10 Then
                    Cells(i, 2) = "Region0" & k
                    Cells(i, 1) = hoje - 4 + m
                    Cells(i, 3) = DDA(j)
                    i = i + 1
                Else
                    Cells(i, 2) = "Region10"
                    Cells(i, 1) = hoje - 4 + m
                    Cells(i, 3) = DDA(j)
                    i = i + 1
                End If
            Next k
            Cells(i, 2) = "National"
            Cells(i, 1) = hoje - 4 + m
            Cells(i, 3) = DDA(j)
            Cells(i, 4) = "=SUM(R[-10]C:R[-1]C)"
            i = i + 1
        Next j
    Next m
Else

    For j = 1 To 11
        For k = 1 To 10
            If k < 10 Then
                Cells(i, 2) = "Region0" & k
                Cells(i, 1) = hoje - 1
                Cells(i, 3) = DDA(j)
                i = i + 1
            Else
                Cells(i, 2) = "Region10"
                Cells(i, 1) = hoje - 1
                Cells(i, 3) = DDA(j)
                i = i + 1
            End If
        Next k
        Cells(i, 2) = "National"
        Cells(i, 1) = hoje - 1
        Cells(i, 3) = DDA(j)
        Cells(i, 4) = "=SUM(R[-10]C:R[-1]C)"
        i = i + 1
    Next j

End If






End Sub
