VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Entrada 
   Caption         =   "Movimientos de Dinero"
   ClientHeight    =   9422.001
   ClientLeft      =   126
   ClientTop       =   462
   ClientWidth     =   10752
   OleObjectBlob   =   "Entrada.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Entrada"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CommandButton1_Click()
If Label14 = 0 Or Label15 = 0 Then

MsgBox "Realiza un movimiento de Dinero", vbInformation

Else

If Label13 = 0 Then

Sheets("eys").Cells(6, 6) = TextBox100.Value
Sheets("eys").Cells(7, 6) = TextBox101.Value
Sheets("eys").Cells(8, 6) = TextBox102.Value
Sheets("eys").Cells(9, 6) = TextBox103.Value
Sheets("eys").Cells(10, 6) = TextBox104.Value
Sheets("eys").Cells(11, 6) = TextBox105.Value
Sheets("eys").Cells(12, 6) = TextBox106.Value
Sheets("eys").Cells(13, 6) = TextBox107.Value
Sheets("eys").Cells(14, 6) = TextBox108.Value
Sheets("eys").Cells(15, 6) = TextBox109.Value
Sheets("eys").Cells(16, 6) = TextBox110.Value
Sheets("eys").Cells(17, 6) = TextBox111.Value





Sheets("eys").Cells(6, 7) = TextBox112.Value
Sheets("eys").Cells(7, 7) = TextBox113.Value
Sheets("eys").Cells(8, 7) = TextBox114.Value
Sheets("eys").Cells(9, 7) = TextBox115.Value
Sheets("eys").Cells(10, 7) = TextBox116.Value
Sheets("eys").Cells(11, 7) = TextBox117.Value
Sheets("eys").Cells(12, 7) = TextBox118.Value
Sheets("eys").Cells(13, 7) = TextBox119.Value
Sheets("eys").Cells(14, 7) = TextBox120.Value
Sheets("eys").Cells(15, 7) = TextBox121.Value
Sheets("eys").Cells(16, 7) = TextBox122.Value
Sheets("eys").Cells(17, 7) = TextBox123.Value




















Sheets("eys").Cells(6, 8) = TextBox124.Value
Sheets("eys").Cells(7, 8) = TextBox125.Value
Sheets("eys").Cells(8, 8) = TextBox126.Value
Sheets("eys").Cells(9, 8) = TextBox127.Value
Sheets("eys").Cells(10, 8) = TextBox128.Value
Sheets("eys").Cells(11, 8) = TextBox129.Value
Sheets("eys").Cells(12, 8) = TextBox130.Value
Sheets("eys").Cells(13, 8) = TextBox131.Value
Sheets("eys").Cells(14, 8) = TextBox132.Value
Sheets("eys").Cells(15, 8) = TextBox133.Value
Sheets("eys").Cells(16, 8) = TextBox134.Value
Sheets("eys").Cells(17, 8) = TextBox135.Value





 TextBox136.Value = Sheets("eys").Cells(6, 9)
 TextBox137.Value = Sheets("eys").Cells(7, 9)
 TextBox138.Value = Sheets("eys").Cells(8, 9)
 TextBox139.Value = Sheets("eys").Cells(9, 9)
 TextBox140.Value = Sheets("eys").Cells(10, 9)
 TextBox141.Value = Sheets("eys").Cells(11, 9)
 TextBox142.Value = Sheets("eys").Cells(12, 9)
 TextBox143.Value = Sheets("eys").Cells(13, 9)
 TextBox144.Value = Sheets("eys").Cells(14, 9)
 TextBox145.Value = Sheets("eys").Cells(15, 9)
 TextBox146.Value = Sheets("eys").Cells(16, 9)
 TextBox147.Value = Sheets("eys").Cells(17, 9)






Sheets("eys").Cells(6, 11) = TextBox150.Value
Sheets("eys").Cells(7, 11) = TextBox151.Value
Sheets("eys").Cells(8, 11) = TextBox152.Value
Sheets("eys").Cells(9, 11) = TextBox153.Value
Sheets("eys").Cells(10, 11) = TextBox154.Value
Sheets("eys").Cells(11, 11) = TextBox155.Value
Sheets("eys").Cells(12, 11) = TextBox156.Value
Sheets("eys").Cells(13, 11) = TextBox157.Value
Sheets("eys").Cells(14, 11) = TextBox158.Value
Sheets("eys").Cells(15, 11) = TextBox159.Value
Sheets("eys").Cells(16, 11) = TextBox160.Value
Sheets("eys").Cells(17, 11) = TextBox161.Value

Sheets("eys").Cells(6, 12) = TextBox162.Value
Sheets("eys").Cells(7, 12) = TextBox163.Value
Sheets("eys").Cells(8, 12) = TextBox164.Value
Sheets("eys").Cells(9, 12) = TextBox165.Value
Sheets("eys").Cells(10, 12) = TextBox166.Value
Sheets("eys").Cells(11, 12) = TextBox167.Value
Sheets("eys").Cells(12, 12) = TextBox168.Value
Sheets("eys").Cells(13, 12) = TextBox169.Value
Sheets("eys").Cells(14, 12) = TextBox170.Value
Sheets("eys").Cells(15, 12) = TextBox171.Value
Sheets("eys").Cells(16, 12) = TextBox172.Value
Sheets("eys").Cells(17, 12) = TextBox173.Value




Sheets("eys").Cells(6, 13) = TextBox174.Value
Sheets("eys").Cells(7, 13) = TextBox175.Value
Sheets("eys").Cells(8, 13) = TextBox176.Value
Sheets("eys").Cells(9, 13) = TextBox177.Value
Sheets("eys").Cells(10, 13) = TextBox178.Value
Sheets("eys").Cells(11, 13) = TextBox179.Value
Sheets("eys").Cells(12, 13) = TextBox180.Value
Sheets("eys").Cells(13, 13) = TextBox181.Value
Sheets("eys").Cells(14, 13) = TextBox182.Value
Sheets("eys").Cells(15, 13) = TextBox183.Value
Sheets("eys").Cells(16, 13) = TextBox184.Value
Sheets("eys").Cells(17, 13) = TextBox185.Value
 
 
 
 
 
 TextBox186.Value = Sheets("eys").Cells(6, 14)
 TextBox187.Value = Sheets("eys").Cells(7, 14)
 TextBox188.Value = Sheets("eys").Cells(8, 14)
 TextBox189.Value = Sheets("eys").Cells(9, 14)
 TextBox190.Value = Sheets("eys").Cells(10, 14)
 TextBox191.Value = Sheets("eys").Cells(11, 14)
 TextBox192.Value = Sheets("eys").Cells(12, 14)
 TextBox193.Value = Sheets("eys").Cells(13, 14)
 TextBox194.Value = Sheets("eys").Cells(14, 14)
 TextBox195.Value = Sheets("eys").Cells(15, 14)
 TextBox196.Value = Sheets("eys").Cells(16, 14)
 TextBox197.Value = Sheets("eys").Cells(17, 14)



 Label13.Caption = Sheets("eys").Cells(18, 3)
 Label14.Caption = Sheets("eys").Cells(18, 6)
 Label15.Caption = Sheets("eys").Cells(18, 11)



Sheets("Inicio").Cells(6, 7) = Sheets("Ajuste").Cells(26, 7)
Sheets("Inicio").Cells(7, 7) = Sheets("Ajuste").Cells(27, 7)
Sheets("Inicio").Cells(8, 7) = Sheets("Ajuste").Cells(28, 7)
Sheets("Inicio").Cells(9, 7) = Sheets("Ajuste").Cells(29, 7)
Sheets("Inicio").Cells(10, 7) = Sheets("Ajuste").Cells(30, 7)
Sheets("Inicio").Cells(11, 7) = Sheets("Ajuste").Cells(31, 7)
Sheets("Inicio").Cells(12, 7) = Sheets("Ajuste").Cells(32, 7)
Sheets("Inicio").Cells(13, 7) = Sheets("Ajuste").Cells(33, 7)
Sheets("Inicio").Cells(14, 7) = Sheets("Ajuste").Cells(34, 7)
Sheets("Inicio").Cells(15, 7) = Sheets("Ajuste").Cells(35, 7)
Sheets("Inicio").Cells(16, 7) = Sheets("Ajuste").Cells(36, 7)
Sheets("Inicio").Cells(17, 7) = Sheets("Ajuste").Cells(37, 7)








Sheets("Inicio").Cells(6, 8) = Sheets("Ajuste").Cells(26, 8)
Sheets("Inicio").Cells(7, 8) = Sheets("Ajuste").Cells(27, 8)
Sheets("Inicio").Cells(8, 8) = Sheets("Ajuste").Cells(28, 8)
Sheets("Inicio").Cells(9, 8) = Sheets("Ajuste").Cells(29, 8)
Sheets("Inicio").Cells(10, 8) = Sheets("Ajuste").Cells(30, 8)
Sheets("Inicio").Cells(11, 8) = Sheets("Ajuste").Cells(31, 8)
Sheets("Inicio").Cells(12, 8) = Sheets("Ajuste").Cells(32, 8)
Sheets("Inicio").Cells(13, 8) = Sheets("Ajuste").Cells(33, 8)
Sheets("Inicio").Cells(14, 8) = Sheets("Ajuste").Cells(34, 8)
Sheets("Inicio").Cells(15, 8) = Sheets("Ajuste").Cells(35, 8)
Sheets("Inicio").Cells(16, 8) = Sheets("Ajuste").Cells(36, 8)
Sheets("Inicio").Cells(17, 8) = Sheets("Ajuste").Cells(37, 8)




Sheets("Inicio").Cells(6, 9) = Sheets("Ajuste").Cells(26, 9)
Sheets("Inicio").Cells(7, 9) = Sheets("Ajuste").Cells(27, 9)
Sheets("Inicio").Cells(8, 9) = Sheets("Ajuste").Cells(28, 9)
Sheets("Inicio").Cells(9, 9) = Sheets("Ajuste").Cells(29, 9)
Sheets("Inicio").Cells(10, 9) = Sheets("Ajuste").Cells(30, 9)
Sheets("Inicio").Cells(11, 9) = Sheets("Ajuste").Cells(31, 9)
Sheets("Inicio").Cells(12, 9) = Sheets("Ajuste").Cells(32, 9)
Sheets("Inicio").Cells(13, 9) = Sheets("Ajuste").Cells(33, 9)
Sheets("Inicio").Cells(14, 9) = Sheets("Ajuste").Cells(34, 9)
Sheets("Inicio").Cells(15, 9) = Sheets("Ajuste").Cells(35, 9)
Sheets("Inicio").Cells(16, 9) = Sheets("Ajuste").Cells(36, 9)
Sheets("Inicio").Cells(17, 9) = Sheets("Ajuste").Cells(37, 9)




Sheets("Inicio").Cells(5, 19) = Sheets("Ajuste").Cells(25, 22)






Sheets("Inicio").Cells(11, 19) = Sheets("Ajuste").Cells(31, 22)







Worksheets("Historial").Activate


Dim Ultima As Long


Ultima = Range("A65536").End(xlUp).Row






Ultima = Ultima + 1

Cells(Ultima, 1).Select



Sheets("Historial").Cells(Ultima, 1) = "Ingreso"
Sheets("Historial").Cells(Ultima, 2) = Val(TextBox136 / 50000)
Sheets("Historial").Cells(Ultima, 3) = Val(TextBox137 / 20000)
Sheets("Historial").Cells(Ultima, 4) = Val(TextBox138 / 10000)
Sheets("Historial").Cells(Ultima, 5) = Val(TextBox139 / 5000)
Sheets("Historial").Cells(Ultima, 6) = Val(TextBox140 / 2000)
Sheets("Historial").Cells(Ultima, 7) = Val(TextBox141 / 1000)
Sheets("Historial").Cells(Ultima, 8) = Val(TextBox142 / 500)
Sheets("Historial").Cells(Ultima, 9) = Val(TextBox143 / 100)
Sheets("Historial").Cells(Ultima, 10) = Val(TextBox144 / 50)
Sheets("Historial").Cells(Ultima, 11) = Val(TextBox145 / 25)
Sheets("Historial").Cells(Ultima, 12) = Val(TextBox146 / 10)
Sheets("Historial").Cells(Ultima, 13) = Val(TextBox147 / 5)
Sheets("Historial").Cells(Ultima, 14) = Format(Date, "mm/dd/yy")



Ultima = Ultima + 1

Cells(Ultima, 1).Select


Sheets("Historial").Cells(Ultima, 1) = "Egreso"
Sheets("Historial").Cells(Ultima, 2) = Val(TextBox186 / 50000)
Sheets("Historial").Cells(Ultima, 3) = Val(TextBox187 / 20000)
Sheets("Historial").Cells(Ultima, 4) = Val(TextBox188 / 10000)
Sheets("Historial").Cells(Ultima, 5) = Val(TextBox189 / 5000)
Sheets("Historial").Cells(Ultima, 6) = Val(TextBox190 / 2000)
Sheets("Historial").Cells(Ultima, 7) = Val(TextBox191 / 1000)
Sheets("Historial").Cells(Ultima, 8) = Val(TextBox192 / 500)
Sheets("Historial").Cells(Ultima, 9) = Val(TextBox193 / 100)
Sheets("Historial").Cells(Ultima, 10) = Val(TextBox194 / 50)
Sheets("Historial").Cells(Ultima, 11) = Val(TextBox195 / 25)
Sheets("Historial").Cells(Ultima, 12) = Val(TextBox196 / 10)
Sheets("Historial").Cells(Ultima, 13) = Val(TextBox197 / 5)
Sheets("Historial").Cells(Ultima, 14) = Format(Date, "mm/dd/yy")










ActiveWorkbook.Save








Else

MsgBox "Verifique los montos ingresados", vbCritical


End If

Sheets("eys").Select
Range("F6:H17").Select
Selection.ClearContents


Sheets("Cajeros").Select


Sheets("eys").Select
Range("J6:M17").Select
Selection.ClearContents
Sheets("Cajeros").Select

MsgBox "Se ha Realizado un cambio de Menudo", vbInformation

End If










Unload Me

End Sub

Private Sub TextBox1_Change()
Sheets("Inicio").Cells(6, 7) = TextBox1.Value


End Sub

Private Sub TextBox10_Change()

Sheets("Inicio").Cells(15, 7) = TextBox10.Value










End Sub

Private Sub TextBox11_Change()

Sheets("Inicio").Cells(16, 7) = TextBox11.Value




End Sub

Private Sub TextBox12_Change()

Sheets("Inicio").Cells(17, 7) = TextBox12.Value














End Sub

Private Sub TextBox13_Change()
Sheets("Inicio").Cells(6, 8) = TextBox13.Value











End Sub

Private Sub TextBox14_Change()

Sheets("Inicio").Cells(7, 8) = TextBox14.Value










End Sub

Private Sub TextBox15_Change()

Sheets("Inicio").Cells(8, 8) = TextBox15.Value



End Sub

Private Sub TextBox16_Change()

Sheets("Inicio").Cells(9, 8) = TextBox16.Value




End Sub

Private Sub TextBox17_Change()

Sheets("Inicio").Cells(10, 8) = TextBox17.Value




End Sub

Private Sub TextBox18_Change()

Sheets("Inicio").Cells(11, 8) = TextBox18.Value



End Sub

Private Sub TextBox19_Change()

Sheets("Inicio").Cells(12, 8) = TextBox19.Value

End Sub

Private Sub TextBox2_Change()
Sheets("Inicio").Cells(7, 7) = TextBox2.Value











End Sub

Private Sub TextBox20_Change()

Sheets("Inicio").Cells(13, 8) = TextBox20.Value


End Sub

Private Sub TextBox21_Change()

Sheets("Inicio").Cells(14, 8) = TextBox21.Value




End Sub

Private Sub TextBox22_Change()

Sheets("Inicio").Cells(15, 8) = TextBox22.Value

End Sub

Private Sub TextBox23_Change()

Sheets("Inicio").Cells(16, 8) = TextBox23.Value


End Sub

Private Sub TextBox24_Change()

Sheets("Inicio").Cells(17, 8) = TextBox24.Value

End Sub

Private Sub TextBox25_Change()
Sheets("Inicio").Cells(6, 9) = TextBox25.Value



End Sub

Private Sub TextBox26_Change()

Sheets("Inicio").Cells(7, 9) = TextBox26.Value


End Sub

Private Sub TextBox27_Change()

Sheets("Inicio").Cells(8, 9) = TextBox27.Value


End Sub

Private Sub TextBox28_Change()

Sheets("Inicio").Cells(9, 9) = TextBox28.Value



End Sub

Private Sub TextBox29_Change()

Sheets("Inicio").Cells(10, 9) = TextBox29.Value


End Sub

Private Sub TextBox3_Change()

Sheets("Inicio").Cells(8, 7) = TextBox3.Value


End Sub

Private Sub TextBox30_Change()

Sheets("Inicio").Cells(11, 9) = TextBox30.Value

End Sub

Private Sub TextBox31_Change()

Sheets("Inicio").Cells(12, 9) = TextBox31.Value

End Sub

Private Sub TextBox32_Change()

Sheets("Inicio").Cells(13, 9) = TextBox32.Value


End Sub

Private Sub TextBox33_Change()

Sheets("Inicio").Cells(14, 9) = TextBox33.Value



End Sub

Private Sub TextBox34_Change()

Sheets("Inicio").Cells(15, 9) = TextBox34.Value

End Sub

Private Sub TextBox35_Change()

Sheets("Inicio").Cells(16, 9) = TextBox35.Value



End Sub

Private Sub TextBox36_Change()

Sheets("Inicio").Cells(17, 9) = TextBox36.Value

End Sub


Private Sub TextBox198_Change()
Label17.Caption = Val(TextBox198.Text) * 85000
Sheets("eys").Cells(6, 10) = TextBox198.Value

End Sub



Private Sub TextBox4_Change()
Sheets("Inicio").Cells(9, 7) = TextBox4.Value
End Sub

Private Sub TextBox5_Change()
Sheets("Inicio").Cells(10, 7) = TextBox5.Value
End Sub

Private Sub TextBox6_Change()
Sheets("Inicio").Cells(11, 7) = TextBox6.Value
End Sub

Private Sub TextBox7_Change()
Sheets("Inicio").Cells(12, 7) = TextBox7.Value
End Sub

Private Sub TextBox8_Change()
Sheets("Inicio").Cells(13, 7) = TextBox8.Value
End Sub

Private Sub TextBox9_Change()
Sheets("Inicio").Cells(14, 7) = TextBox9.Value
End Sub

Private Sub UserForm_Click()

End Sub

Private Sub UserForm_Initialize()









TextBox1.Value = Sheets("Inicio").Cells(6, 7)
TextBox2.Value = Sheets("Inicio").Cells(7, 7)
TextBox3.Value = Sheets("Inicio").Cells(8, 7)
TextBox4.Value = Sheets("Inicio").Cells(9, 7)
TextBox5.Value = Sheets("Inicio").Cells(10, 7)
TextBox6.Value = Sheets("Inicio").Cells(11, 7)
TextBox7.Value = Sheets("Inicio").Cells(12, 7)
TextBox8.Value = Sheets("Inicio").Cells(13, 7)
TextBox9.Value = Sheets("Inicio").Cells(14, 7)
TextBox10.Value = Sheets("Inicio").Cells(15, 7)
TextBox11.Value = Sheets("Inicio").Cells(16, 7)
TextBox12.Value = Sheets("Inicio").Cells(17, 7)





TextBox13.Value = Sheets("Inicio").Cells(6, 8)
TextBox14.Value = Sheets("Inicio").Cells(7, 8)
TextBox15.Value = Sheets("Inicio").Cells(8, 8)
TextBox16.Value = Sheets("Inicio").Cells(9, 8)
TextBox17.Value = Sheets("Inicio").Cells(10, 8)
TextBox18.Value = Sheets("Inicio").Cells(11, 8)
TextBox19.Value = Sheets("Inicio").Cells(12, 8)
TextBox20.Value = Sheets("Inicio").Cells(13, 8)
TextBox21.Value = Sheets("Inicio").Cells(14, 8)
TextBox22.Value = Sheets("Inicio").Cells(15, 8)
TextBox23.Value = Sheets("Inicio").Cells(16, 8)
TextBox24.Value = Sheets("Inicio").Cells(17, 8)



TextBox25.Value = Sheets("Inicio").Cells(6, 9)
TextBox26.Value = Sheets("Inicio").Cells(7, 9)
TextBox27.Value = Sheets("Inicio").Cells(8, 9)
TextBox28.Value = Sheets("Inicio").Cells(9, 9)
TextBox29.Value = Sheets("Inicio").Cells(10, 9)
TextBox30.Value = Sheets("Inicio").Cells(11, 9)
TextBox31.Value = Sheets("Inicio").Cells(12, 9)
TextBox32.Value = Sheets("Inicio").Cells(13, 9)
TextBox33.Value = Sheets("Inicio").Cells(14, 9)
TextBox34.Value = Sheets("Inicio").Cells(15, 9)
TextBox35.Value = Sheets("Inicio").Cells(16, 9)
TextBox36.Value = Sheets("Inicio").Cells(17, 9)


Principal.Label2.Caption = Sheets("Inicio").Cells(2, 21)
Principal.Label3.Caption = Format(Date, "dddd d mmmm yyyy")
Principal.Label5.Caption = Sheets("Inicio").Cells(1, 13)
Principal.Label6.Caption = Sheets("Ajuste").Cells(29, 22)





End Sub


Private Sub TextBox100_Change()

Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox100.Value
    Largo = Len(Me.TextBox100.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox100.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

Sheets("eys").Cells(6, 6) = TextBox100.Value
TextBox136.Text = Sheets("eys").Cells(6, 9)





Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)




Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)




End Sub

Private Sub TextBox101_Change()


Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox101.Value
    Largo = Len(Me.TextBox101.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox101.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

Sheets("eys").Cells(7, 6) = TextBox101.Value
TextBox137.Text = Sheets("eys").Cells(7, 9)












Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)

End Sub

Private Sub TextBox102_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox102.Value
    Largo = Len(Me.TextBox102.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox102.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
Sheets("eys").Cells(8, 6) = TextBox102.Value
TextBox138.Text = Sheets("eys").Cells(8, 9)

Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)


End Sub


Private Sub TextBox103_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox103.Value
    Largo = Len(Me.TextBox103.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox103.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


Sheets("eys").Cells(9, 6) = TextBox103.Value
 TextBox139.Value = Sheets("eys").Cells(9, 9)




Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)

End Sub

Private Sub TextBox104_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox104.Value
    Largo = Len(Me.TextBox104.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox104.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
Sheets("eys").Cells(10, 6) = TextBox104.Value
TextBox140.Text = Sheets("eys").Cells(10, 9)

Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)



End Sub

Private Sub TextBox105_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox105.Value
    Largo = Len(Me.TextBox105.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox105.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
Sheets("eys").Cells(11, 6) = TextBox105.Value

 TextBox141.Value = Sheets("eys").Cells(11, 9)


Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)
Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)

End Sub

Private Sub TextBox106_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox106.Value
    Largo = Len(Me.TextBox106.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox106.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
Sheets("eys").Cells(12, 6) = TextBox106.Value

 TextBox142.Value = Sheets("eys").Cells(12, 9)





Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)

End Sub


Private Sub TextBox107_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox107.Value
    Largo = Len(Me.TextBox107.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox107.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

Sheets("eys").Cells(13, 6) = TextBox107.Value


 TextBox143.Value = Sheets("eys").Cells(13, 9)



Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)

End Sub

Private Sub TextBox108_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox108.Value
    Largo = Len(Me.TextBox108.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox108.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

Sheets("eys").Cells(14, 6) = TextBox108.Value


 TextBox144.Value = Sheets("eys").Cells(14, 9)



Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)
End Sub

Private Sub TextBox109_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox109.Value
    Largo = Len(Me.TextBox109.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox109.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
 Sheets("eys").Cells(15, 6) = TextBox109.Value

 TextBox145.Value = Sheets("eys").Cells(15, 9)

Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)

End Sub

Private Sub TextBox110_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox110.Value
    Largo = Len(Me.TextBox110.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox110.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

 Sheets("eys").Cells(16, 6) = TextBox110.Value

 TextBox146.Value = Sheets("eys").Cells(16, 9)



Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)
Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)

End Sub

Private Sub TextBox111_Change()
 Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox111.Value
    Largo = Len(Me.TextBox111.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox111.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
  Sheets("eys").Cells(17, 6) = TextBox111.Value
 
 TextBox147.Value = Sheets("eys").Cells(17, 9)

Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)


End Sub

Private Sub TextBox112_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox112.Value
    Largo = Len(Me.TextBox112.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox112.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

Sheets("eys").Cells(6, 7) = TextBox112.Value
TextBox136.Value = Sheets("eys").Cells(6, 9)


Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)
Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)


End Sub

Private Sub TextBox113_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox113.Value
    Largo = Len(Me.TextBox113.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox113.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

Sheets("eys").Cells(7, 7) = TextBox113.Value
TextBox137.Text = Sheets("eys").Cells(7, 9)

Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)

End Sub
Private Sub TextBox114_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox114.Value
    Largo = Len(Me.TextBox114.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox114.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
Sheets("eys").Cells(8, 7) = TextBox114.Value
TextBox138.Text = Sheets("eys").Cells(8, 9)


Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)
Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)

End Sub

Private Sub TextBox115_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox115.Value
    Largo = Len(Me.TextBox115.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox115.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
Sheets("eys").Cells(9, 7) = TextBox115.Value
TextBox139.Text = Sheets("eys").Cells(9, 9)


Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)

End Sub

Private Sub TextBox116_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox116.Value
    Largo = Len(Me.TextBox116.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox116.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
Sheets("eys").Cells(10, 7) = TextBox116.Value
TextBox140.Text = Sheets("eys").Cells(10, 9)

Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)
Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)

End Sub

Private Sub TextBox117_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox117.Value
    Largo = Len(Me.TextBox117.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox117.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

Sheets("eys").Cells(11, 7) = TextBox117.Value

 TextBox141.Value = Sheets("eys").Cells(11, 9)




Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)
Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)

End Sub

Private Sub TextBox118_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox118.Value
    Largo = Len(Me.TextBox118.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox118.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

Sheets("eys").Cells(12, 7) = TextBox118.Value


 TextBox142.Value = Sheets("eys").Cells(12, 9)





Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)

End Sub


Private Sub TextBox119_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox119.Value
    Largo = Len(Me.TextBox119.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox119.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

Sheets("eys").Cells(13, 7) = TextBox119.Value

 TextBox143.Value = Sheets("eys").Cells(13, 9)




Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)

End Sub

Private Sub TextBox120_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox120.Value
    Largo = Len(Me.TextBox120.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox120.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


 Sheets("eys").Cells(14, 7) = TextBox120.Value

 TextBox144.Value = Sheets("eys").Cells(14, 9)
 

Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)


Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)
End Sub

Private Sub TextBox121_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox121.Value
    Largo = Len(Me.TextBox121.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox121.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


 Sheets("eys").Cells(15, 7) = TextBox121.Value

 TextBox145.Value = Sheets("eys").Cells(15, 9)



Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)
End Sub

Private Sub TextBox122_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox122.Value
    Largo = Len(Me.TextBox122.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox122.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

 Sheets("eys").Cells(16, 7) = TextBox122.Value

 TextBox146.Value = Sheets("eys").Cells(16, 9)

Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)

End Sub

Private Sub TextBox123_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox123.Value
    Largo = Len(Me.TextBox123.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox123.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

  Sheets("eys").Cells(17, 7) = TextBox123.Value

 TextBox147.Value = Sheets("eys").Cells(17, 9)

Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)
End Sub

Private Sub TextBox124_Change()

Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox124.Value
    Largo = Len(Me.TextBox124.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox124.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

Sheets("eys").Cells(6, 8) = TextBox124.Value
TextBox136.Value = Sheets("eys").Cells(6, 9)

Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)
Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)
End Sub

Private Sub TextBox125_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox125.Value
    Largo = Len(Me.TextBox125.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox125.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
Sheets("eys").Cells(7, 8) = TextBox125.Value

TextBox137.Text = Sheets("eys").Cells(7, 9)

Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)

End Sub

Private Sub TextBox126_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox126.Value
    Largo = Len(Me.TextBox126.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox126.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
Sheets("eys").Cells(8, 8) = TextBox126.Value
TextBox138.Text = Sheets("eys").Cells(8, 9)

Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)

End Sub

Private Sub TextBox127_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox127.Value
    Largo = Len(Me.TextBox127.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox127.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
Sheets("eys").Cells(9, 8) = TextBox127.Value
TextBox139.Text = Sheets("eys").Cells(9, 9)


Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)
Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)
End Sub

Private Sub TextBox128_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox128.Value
    Largo = Len(Me.TextBox128.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox128.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
Sheets("eys").Cells(10, 8) = TextBox128.Value
TextBox140.Text = Sheets("eys").Cells(10, 9)



Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)


Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)
End Sub

Private Sub TextBox129_Change()

Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox129.Value
    Largo = Len(Me.TextBox129.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox129.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
Sheets("eys").Cells(11, 8) = TextBox129.Value
 TextBox141.Value = Sheets("eys").Cells(11, 9)




Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)
Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)
End Sub

Private Sub TextBox130_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox130.Value
    Largo = Len(Me.TextBox130.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox130.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

Sheets("eys").Cells(12, 8) = TextBox130.Value


 TextBox142.Value = Sheets("eys").Cells(12, 9)



Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)
Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)

End Sub

Private Sub TextBox131_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox131.Value
    Largo = Len(Me.TextBox131.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox131.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

Sheets("eys").Cells(13, 8) = TextBox131.Value

 TextBox143.Value = Sheets("eys").Cells(13, 9)





Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)
Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)
End Sub

Private Sub TextBox132_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox132.Value
    Largo = Len(Me.TextBox132.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox132.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
 Sheets("eys").Cells(14, 8) = TextBox132.Value

 TextBox144.Value = Sheets("eys").Cells(14, 9)
 

Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)
End Sub

Private Sub TextBox133_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox133.Value
    Largo = Len(Me.TextBox133.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox133.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

 Sheets("eys").Cells(15, 8) = TextBox133.Value

 TextBox145.Value = Sheets("eys").Cells(15, 9)



Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)
Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)
End Sub

Private Sub TextBox134_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox134.Value
    Largo = Len(Me.TextBox134.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox134.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
 Sheets("eys").Cells(16, 8) = TextBox134.Value

 TextBox146.Value = Sheets("eys").Cells(16, 9)

Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)
Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)
End Sub

Private Sub TextBox135_Change()
 Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox135.Value
    Largo = Len(Me.TextBox135.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox135.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
 
 
  Sheets("eys").Cells(17, 8) = TextBox135.Value
 TextBox147.Value = Sheets("eys").Cells(17, 9)
 

Label14.Caption = Val(TextBox136.Text) + Val(TextBox137.Text) + Val(TextBox138.Text) + Val(TextBox139.Text) + Val(TextBox140.Text) + Val(TextBox141.Text) + Val(TextBox142.Text) + Val(TextBox143.Text) + Val(TextBox144.Text) + Val(TextBox145.Text) + Val(TextBox146.Text) + Val(TextBox147.Text)
Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption)
End Sub








Private Sub TextBox150_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox150.Value
    Largo = Len(Me.TextBox150.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox150.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

If Val(TextBox1.Text) >= Val(TextBox150.Text) Then


Sheets("eys").Cells(6, 11) = TextBox150.Value
TextBox186.Text = Sheets("eys").Cells(6, 14)





Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)





Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)

Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox150.Text = ""

End If



End Sub

Private Sub TextBox151_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox151.Value
    Largo = Len(Me.TextBox151.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox151.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
If Val(TextBox2.Text) >= Val(TextBox151.Text) Then

Sheets("eys").Cells(7, 11) = TextBox151.Value
TextBox187.Text = Sheets("eys").Cells(7, 14)





Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)





Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)

Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox151.Text = ""

End If



End Sub

Private Sub TextBox152_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox152.Value
    Largo = Len(Me.TextBox152.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox152.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
If Val(TextBox3.Text) >= Val(TextBox152.Text) Then

Sheets("eys").Cells(8, 11) = TextBox152.Value
TextBox188.Text = Sheets("eys").Cells(8, 14)

Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox152.Text = ""

End If


End Sub


Private Sub TextBox153_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox153.Value
    Largo = Len(Me.TextBox153.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox153.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
If Val(TextBox4.Text) >= Val(TextBox153.Text) Then

Sheets("eys").Cells(9, 11) = TextBox153.Value
 TextBox189.Value = Sheets("eys").Cells(9, 14)



Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox153.Text = ""

End If



End Sub

Private Sub TextBox154_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox154.Value
    Largo = Len(Me.TextBox154.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox154.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

If Val(TextBox5.Text) >= Val(TextBox154.Text) Then

Sheets("eys").Cells(10, 11) = TextBox154.Value
TextBox190.Text = Sheets("eys").Cells(10, 14)


Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)


Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox154.Text = ""

End If


End Sub

Private Sub TextBox155_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox155.Value
    Largo = Len(Me.TextBox155.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox155.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
If Val(TextBox6.Text) >= Val(TextBox155.Text) Then

Sheets("eys").Cells(11, 11) = TextBox155.Value

 TextBox191.Value = Sheets("eys").Cells(11, 14)


Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox155.Text = ""

End If


End Sub

Private Sub TextBox156_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox156.Value
    Largo = Len(Me.TextBox156.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox156.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
If Val(TextBox7.Text) >= Val(TextBox156.Text) Then

Sheets("eys").Cells(12, 11) = TextBox156.Value

 TextBox192.Value = Sheets("eys").Cells(12, 14)



Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)



Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox156.Text = ""

End If


End Sub


Private Sub TextBox157_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox157.Value
    Largo = Len(Me.TextBox157.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox157.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

If Val(TextBox8.Text) >= Val(TextBox157.Text) Then

Sheets("eys").Cells(13, 11) = TextBox157.Value


 TextBox193.Value = Sheets("eys").Cells(13, 14)


Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)

Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox157.Text = ""

End If



End Sub

Private Sub TextBox158_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox158.Value
    Largo = Len(Me.TextBox158.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox158.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

If Val(TextBox9.Text) >= Val(TextBox158.Text) Then

Sheets("eys").Cells(14, 11) = TextBox158.Value


 TextBox194.Value = Sheets("eys").Cells(14, 14)

Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)


Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox158.Text = ""

End If



End Sub

Private Sub TextBox159_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox159.Value
    Largo = Len(Me.TextBox159.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox159.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

If Val(TextBox10.Text) >= Val(TextBox159.Text) Then

 Sheets("eys").Cells(15, 11) = TextBox159.Value

 TextBox195.Value = Sheets("eys").Cells(15, 14)


Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)



Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox159.Text = ""

End If



End Sub

Private Sub TextBox160_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox160.Value
    Largo = Len(Me.TextBox160.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox160.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
If Val(TextBox11.Text) >= Val(TextBox160.Text) Then

 Sheets("eys").Cells(16, 11) = TextBox160.Value

 TextBox196.Value = Sheets("eys").Cells(16, 14)

Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)


Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox160.Text = ""

End If



End Sub

Private Sub TextBox161_Change()
 
 Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox161.Value
    Largo = Len(Me.TextBox161.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox161.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
If Val(TextBox12.Text) >= Val(TextBox161.Text) Then

  Sheets("eys").Cells(17, 11) = TextBox161.Value
 
 TextBox197.Value = Sheets("eys").Cells(17, 14)

Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox161.Text = ""

End If


End Sub

Private Sub TextBox162_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox162.Value
    Largo = Len(Me.TextBox162.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox162.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
If Val(TextBox13.Text) >= Val(TextBox162.Text) Then

Sheets("eys").Cells(6, 12) = TextBox162.Value
TextBox186.Value = Sheets("eys").Cells(6, 14)



Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)


Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox162.Text = ""

End If


End Sub

Private Sub TextBox163_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox163.Value
    Largo = Len(Me.TextBox163.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox163.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
If Val(TextBox14.Text) >= Val(TextBox163.Text) Then

Sheets("eys").Cells(7, 12) = TextBox163.Value
TextBox187.Text = Sheets("eys").Cells(7, 14)


Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)


Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox163.Text = ""

End If


End Sub
Private Sub TextBox164_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox164.Value
    Largo = Len(Me.TextBox164.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox164.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
If Val(TextBox15.Text) >= Val(TextBox164.Text) Then
Sheets("eys").Cells(8, 12) = TextBox164.Value
TextBox188.Text = Sheets("eys").Cells(8, 14)

Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)


Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox164.Text = ""

End If


End Sub

Private Sub TextBox165_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox165.Value
    Largo = Len(Me.TextBox165.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox165.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0



If Val(TextBox16.Text) >= Val(TextBox165.Text) Then
Sheets("eys").Cells(9, 12) = TextBox165.Value
TextBox189.Text = Sheets("eys").Cells(9, 14)


Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox165.Text = ""

End If



End Sub

Private Sub TextBox166_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox166.Value
    Largo = Len(Me.TextBox166.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox166.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


If Val(TextBox17.Text) >= Val(TextBox166.Text) Then
Sheets("eys").Cells(10, 12) = TextBox166.Value
TextBox190.Text = Sheets("eys").Cells(10, 14)

Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox166.Text = ""

End If


End Sub

Private Sub TextBox167_Change()

Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox167.Value
    Largo = Len(Me.TextBox167.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox167.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

If Val(TextBox18.Text) >= Val(TextBox167.Text) Then

Sheets("eys").Cells(11, 12) = TextBox167.Value

 TextBox191.Value = Sheets("eys").Cells(11, 14)

Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)


Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox167.Text = ""

End If



End Sub

Private Sub TextBox168_Change()

Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox168.Value
    Largo = Len(Me.TextBox168.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox168.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


If Val(TextBox19.Text) >= Val(TextBox168.Text) Then

Sheets("eys").Cells(12, 12) = TextBox168.Value


 TextBox192.Value = Sheets("eys").Cells(12, 14)




Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox168.Text = ""

End If




End Sub


Private Sub TextBox169_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox169.Value
    Largo = Len(Me.TextBox169.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox169.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
If Val(TextBox20.Text) >= Val(TextBox169.Text) Then
Sheets("eys").Cells(13, 12) = TextBox169.Value

 TextBox193.Value = Sheets("eys").Cells(13, 14)



Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)


Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox169.Text = ""

End If


End Sub

Private Sub TextBox170_Change()


Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox170.Value
    Largo = Len(Me.TextBox170.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox170.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


If Val(TextBox21.Text) >= Val(TextBox170.Text) Then

 Sheets("eys").Cells(14, 12) = TextBox170.Value

 TextBox194.Value = Sheets("eys").Cells(14, 14)
 
Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)


Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox170.Text = ""

End If



End Sub

Private Sub TextBox171_Change()

Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox171.Value
    Largo = Len(Me.TextBox171.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox171.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


If Val(TextBox22.Text) >= Val(TextBox171.Text) Then

 Sheets("eys").Cells(15, 12) = TextBox171.Value

 TextBox195.Value = Sheets("eys").Cells(15, 14)

Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)


Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox171.Text = ""

End If



End Sub

Private Sub TextBox172_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox172.Value
    Largo = Len(Me.TextBox172.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox172.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

If Val(TextBox23.Text) >= Val(TextBox172.Text) Then
 Sheets("eys").Cells(16, 12) = TextBox172.Value

 TextBox196.Value = Sheets("eys").Cells(16, 14)


Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)


Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox172.Text = ""

End If


End Sub

Private Sub TextBox173_Change()

Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox173.Value
    Largo = Len(Me.TextBox173.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox173.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


If Val(TextBox24.Text) >= Val(TextBox173.Text) Then
  Sheets("eys").Cells(17, 12) = TextBox173.Value

 TextBox197.Value = Sheets("eys").Cells(17, 14)
 
 Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)


Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
 Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox173.Text = ""

End If



End Sub

Private Sub TextBox174_Change()


Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox174.Value
    Largo = Len(Me.TextBox174.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox174.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

If Val(TextBox25.Text) >= Val(TextBox174.Text) Then

Sheets("eys").Cells(6, 13) = TextBox174.Value
TextBox186.Value = Sheets("eys").Cells(6, 14)

Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)



Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox174.Text = ""

End If



End Sub

Private Sub TextBox175_Change()




Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox175.Value
    Largo = Len(Me.TextBox175.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox175.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0




If Val(TextBox26.Text) >= Val(TextBox175.Text) Then
Sheets("eys").Cells(7, 13) = TextBox175.Value

TextBox187.Text = Sheets("eys").Cells(7, 14)

Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)


Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox175.Text = ""

End If


End Sub

Private Sub TextBox176_Change()

Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox176.Value
    Largo = Len(Me.TextBox176.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox176.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


If Val(TextBox27.Text) >= Val(TextBox176.Text) Then
Sheets("eys").Cells(8, 13) = TextBox176.Value
TextBox188.Text = Sheets("eys").Cells(8, 14)

Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)

Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox176.Text = ""

End If


End Sub

Private Sub TextBox177_Change()


Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox177.Value
    Largo = Len(Me.TextBox177.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox177.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

If Val(TextBox28.Text) >= Val(TextBox177.Text) Then
Sheets("eys").Cells(9, 13) = TextBox177.Value
TextBox189.Text = Sheets("eys").Cells(9, 14)

Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox177.Text = ""

End If



End Sub

Private Sub TextBox178_Change()



Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox178.Value
    Largo = Len(Me.TextBox178.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox178.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0





If Val(TextBox29.Text) >= Val(TextBox178.Text) Then
Sheets("eys").Cells(10, 13) = TextBox178.Value
TextBox190.Text = Sheets("eys").Cells(10, 14)

Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)



Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox178.Text = ""

End If


End Sub

Private Sub TextBox179_Change()

Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox179.Value
    Largo = Len(Me.TextBox179.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox179.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


If Val(TextBox30.Text) >= Val(TextBox179.Text) Then
Sheets("eys").Cells(11, 13) = TextBox179.Value
 TextBox191.Value = Sheets("eys").Cells(11, 14)

Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)


Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox179.Text = ""

End If


End Sub

Private Sub TextBox180_Change()

Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox180.Value
    Largo = Len(Me.TextBox180.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox180.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


If Val(TextBox31.Text) >= Val(TextBox180.Text) Then
Sheets("eys").Cells(12, 13) = TextBox180.Value


 TextBox192.Value = Sheets("eys").Cells(12, 14)


Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)


Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox180.Text = ""

End If



End Sub

Private Sub TextBox181_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox181.Value
    Largo = Len(Me.TextBox181.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox181.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
If Val(TextBox32.Text) >= Val(TextBox181.Text) Then
Sheets("eys").Cells(13, 13) = TextBox181.Value

 TextBox193.Value = Sheets("eys").Cells(13, 14)



Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)


Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox181.Text = ""

End If


End Sub

Private Sub TextBox182_Change()

Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox182.Value
    Largo = Len(Me.TextBox182.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox182.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


If Val(TextBox33.Text) >= Val(TextBox182.Text) Then
 Sheets("eys").Cells(14, 13) = TextBox182.Value

 TextBox194.Value = Sheets("eys").Cells(14, 14)
 

Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)


Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)

Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox182.Text = ""

End If

End Sub

Private Sub TextBox183_Change()

Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox183.Value
    Largo = Len(Me.TextBox183.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox183.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

If Val(TextBox34.Text) >= Val(TextBox183.Text) Then
 Sheets("eys").Cells(15, 13) = TextBox183.Value

 TextBox195.Value = Sheets("eys").Cells(15, 14)


Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)

Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox183.Text = ""

End If






End Sub

Private Sub TextBox184_Change()



Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox184.Value
    Largo = Len(Me.TextBox184.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox184.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


If Val(TextBox35.Text) >= Val(TextBox184.Text) Then
 Sheets("eys").Cells(16, 13) = TextBox184.Value

 TextBox196.Value = Sheets("eys").Cells(16, 14)
 
 
 Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)



Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox184.Text = ""

End If


End Sub

Private Sub TextBox185_Change()

Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox185.Value
    Largo = Len(Me.TextBox185.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox185.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

 If Val(TextBox36.Text) >= Val(TextBox185.Text) Then
 
 
  Sheets("eys").Cells(17, 13) = TextBox185.Value
 TextBox197.Value = Sheets("eys").Cells(17, 14)
 

Label15.Caption = Val(TextBox186.Text) + Val(TextBox187.Text) + Val(TextBox188.Text) + Val(TextBox189.Text) + Val(TextBox190.Text) + Val(TextBox191.Text) + Val(TextBox192.Text) + Val(TextBox193.Text) + Val(TextBox194.Text) + Val(TextBox195.Text) + Val(TextBox196.Text) + Val(TextBox197.Text)


Label13.Caption = Val(Label14.Caption) - Val(Label15.Caption) + Val(Label17.Caption)
Else


MsgBox "La cantidad Ingresada debe ser menor a la cantidad disponible", vbInformation

TextBox185.Text = ""

End If



End Sub





















