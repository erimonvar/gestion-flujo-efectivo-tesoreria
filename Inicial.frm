VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Inicial 
   Caption         =   "Arqueo Inicial"
   ClientHeight    =   9422.001
   ClientLeft      =   126
   ClientTop       =   462
   ClientWidth     =   10752
   OleObjectBlob   =   "Inicial.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Inicial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub CommandButton1_Click()

Sheets("Ajuste").Cells(29, 22) = Sheets("Inicio").Cells(9, 19)
Sheets("Ajuste").Cells(31, 22) = Sheets("Inicio").Cells(11, 19)










TextBox62.Text = Sheets("Inicio").Cells(18, 10)



TextBox48.Value = Sheets("Inicio").Cells(17, 10)

Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value


Sheets("Inicio").Cells(6, 7) = TextBox1
Sheets("Inicio").Cells(6, 8) = TextBox13
Sheets("Inicio").Cells(6, 9) = TextBox25

Sheets("Inicio").Cells(7, 7) = TextBox2
Sheets("Inicio").Cells(7, 8) = TextBox14
Sheets("Inicio").Cells(7, 9) = TextBox26

Sheets("Inicio").Cells(8, 7) = TextBox3
Sheets("Inicio").Cells(8, 8) = TextBox15
Sheets("Inicio").Cells(8, 9) = TextBox27

Sheets("Inicio").Cells(9, 7) = TextBox4
Sheets("Inicio").Cells(9, 8) = TextBox16
Sheets("Inicio").Cells(9, 9) = TextBox28


Sheets("Inicio").Cells(10, 7) = TextBox5
Sheets("Inicio").Cells(10, 8) = TextBox17
Sheets("Inicio").Cells(10, 9) = TextBox29


Sheets("Inicio").Cells(11, 7) = TextBox6
Sheets("Inicio").Cells(11, 8) = TextBox18
Sheets("Inicio").Cells(11, 9) = TextBox30


Sheets("Inicio").Cells(12, 7) = TextBox7
Sheets("Inicio").Cells(12, 8) = TextBox19
Sheets("Inicio").Cells(12, 9) = TextBox31


Sheets("Inicio").Cells(13, 7) = TextBox8
Sheets("Inicio").Cells(13, 8) = TextBox20
Sheets("Inicio").Cells(13, 9) = TextBox32


Sheets("Inicio").Cells(14, 7) = TextBox9
Sheets("Inicio").Cells(14, 8) = TextBox21
Sheets("Inicio").Cells(14, 9) = TextBox32
 
Sheets("Inicio").Cells(15, 7) = TextBox10
Sheets("Inicio").Cells(15, 8) = TextBox22
Sheets("Inicio").Cells(15, 9) = TextBox33



Sheets("Inicio").Cells(16, 7) = TextBox11
Sheets("Inicio").Cells(16, 8) = TextBox23
Sheets("Inicio").Cells(16, 9) = TextBox34

Sheets("Inicio").Cells(17, 7) = TextBox12
Sheets("Inicio").Cells(17, 8) = TextBox24
Sheets("Inicio").Cells(17, 9) = TextBox35


Sheets("Inicio").Cells(5, 19) = TextBox50
Sheets("Inicio").Cells(7, 19) = TextBox66
Sheets("Inicio").Cells(9, 19) = TextBox53
Sheets("Inicio").Cells(11, 19) = TextBox56
Sheets("Inicio").Cells(13, 19) = TextBox63

Sheets("Inicio").Cells(20, 17) = TextBox58.Value
Sheets("Inicio").Cells(23, 17) = TextBox59.Value
Sheets("Inicio").Cells(26, 17) = TextBox60.Value




ActiveWorkbook.Save


MsgBox "El Arqueo Inicial ha Sido Guardado", vbInformation




End Sub

Private Sub CommandButton2_Click()
Sheets("Inicio").Select
Range("G6:I17").Select
Selection.ClearContents
Sheets("Cajeros").Select
End Sub

Private Sub Frame1_Click()

End Sub

Private Sub TextBox1_Change()


Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox1.Value
    Largo = Len(Me.TextBox1.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox1.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

TextBox62.Text = Sheets("Inicio").Cells(18, 10)

Sheets("Inicio").Cells(6, 7) = TextBox1.Value

TextBox37.Value = Sheets("Inicio").Cells(6, 10)
Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)
End Sub

Private Sub TextBox10_Change()


Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox10.Value
    Largo = Len(Me.TextBox10.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox10.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(15, 7) = TextBox10.Value
TextBox46.Value = Sheets("Inicio").Cells(15, 10)
Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)
End Sub

Private Sub TextBox11_Change()



Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox11.Value
    Largo = Len(Me.TextBox11.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox11.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(16, 7) = TextBox11.Value
TextBox47.Value = Sheets("Inicio").Cells(16, 10)

Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)


End Sub

Private Sub TextBox12_Change()




Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox12.Value
    Largo = Len(Me.TextBox12.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox12.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(17, 7) = TextBox12.Value
TextBox48.Value = Sheets("Inicio").Cells(17, 10)

Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)



End Sub

Private Sub TextBox13_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox13.Value
    Largo = Len(Me.TextBox13.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox13.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
TextBox62.Text = Sheets("Inicio").Cells(18, 10)

Sheets("Inicio").Cells(6, 8) = TextBox13.Value
TextBox37.Value = Sheets("Inicio").Cells(6, 10)

Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)



End Sub

Private Sub TextBox14_Change()


Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox14.Value
    Largo = Len(Me.TextBox14.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox14.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(7, 8) = TextBox14.Value
TextBox38.Value = Sheets("Inicio").Cells(7, 10)

Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)



End Sub

Private Sub TextBox15_Change()

Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox15.Value
    Largo = Len(Me.TextBox15.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox15.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(8, 8) = TextBox15.Value
TextBox39.Value = Sheets("Inicio").Cells(8, 11)

Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)


End Sub

Private Sub TextBox16_Change()


Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox16.Value
    Largo = Len(Me.TextBox16.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox16.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0



TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(9, 8) = TextBox16.Value
TextBox40.Value = Sheets("Inicio").Cells(9, 10)

Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)



End Sub

Private Sub TextBox17_Change()


Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox17.Value
    Largo = Len(Me.TextBox17.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox17.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0



TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(10, 8) = TextBox17.Value
TextBox41.Value = Sheets("Inicio").Cells(10, 10)
Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)



End Sub

Private Sub TextBox18_Change()



Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox18.Value
    Largo = Len(Me.TextBox18.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox18.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(11, 8) = TextBox18.Value
TextBox42.Value = Sheets("Inicio").Cells(11, 10)

Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)


End Sub

Private Sub TextBox19_Change()


Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox19.Value
    Largo = Len(Me.TextBox19.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox19.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(12, 8) = TextBox19.Value
TextBox43.Value = Sheets("Inicio").Cells(12, 10)
Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)



End Sub

Private Sub TextBox2_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox2.Value
    Largo = Len(Me.TextBox2.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox2.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

TextBox62.Text = Sheets("Inicio").Cells(18, 10)

Sheets("Inicio").Cells(7, 7) = TextBox2.Value
TextBox38.Value = Sheets("Inicio").Cells(7, 10)
Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)

End Sub

Private Sub TextBox20_Change()


Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox20.Value
    Largo = Len(Me.TextBox20.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox20.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0



TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(13, 8) = TextBox20.Value
TextBox44.Value = Sheets("Inicio").Cells(13, 10)
Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)



End Sub

Private Sub TextBox21_Change()


Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox21.Value
    Largo = Len(Me.TextBox21.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox21.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(14, 8) = TextBox21.Value

TextBox45.Value = Sheets("Inicio").Cells(14, 10)

Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)


End Sub

Private Sub TextBox22_Change()


Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox22.Value
    Largo = Len(Me.TextBox22.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox22.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0



TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(15, 8) = TextBox22.Value
TextBox46.Value = Sheets("Inicio").Cells(15, 10)
Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)
End Sub

Private Sub TextBox23_Change()



Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox23.Value
    Largo = Len(Me.TextBox23.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox23.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0




TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(16, 8) = TextBox23.Value
TextBox47.Value = Sheets("Inicio").Cells(16, 10)

Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)

End Sub

Private Sub TextBox24_Change()


Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox24.Value
    Largo = Len(Me.TextBox24.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox24.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0



TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(17, 8) = TextBox24.Value
TextBox48.Value = Sheets("Inicio").Cells(17, 10)
Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)



End Sub

Private Sub TextBox25_Change()


Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox25.Value
    Largo = Len(Me.TextBox25.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox25.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0



TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(6, 9) = TextBox25.Value
TextBox37.Value = Sheets("Inicio").Cells(6, 10)


Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)


End Sub

Private Sub TextBox26_Change()


Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox26.Value
    Largo = Len(Me.TextBox26.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox26.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0



TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(7, 9) = TextBox26.Value
TextBox38.Value = Sheets("Inicio").Cells(7, 10)

Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)


End Sub

Private Sub TextBox27_Change()


Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox27.Value
    Largo = Len(Me.TextBox27.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox27.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(8, 9) = TextBox27.Value

TextBox39.Value = Sheets("Inicio").Cells(8, 10)

Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)



End Sub

Private Sub TextBox28_Change()


Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox28.Value
    Largo = Len(Me.TextBox28.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox28.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0



TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(9, 9) = TextBox28.Value
TextBox40.Value = Sheets("Inicio").Cells(9, 10)

Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)


End Sub

Private Sub TextBox29_Change()


Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox29.Value
    Largo = Len(Me.TextBox29.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox29.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(10, 9) = TextBox29.Value
TextBox41.Value = Sheets("Inicio").Cells(10, 10)

Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)


End Sub

Private Sub TextBox3_Change()

Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox3.Value
    Largo = Len(Me.TextBox3.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox3.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(8, 7) = TextBox3.Value
TextBox39.Value = Sheets("Inicio").Cells(8, 11)


Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)

End Sub

Private Sub TextBox30_Change()


Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox30.Value
    Largo = Len(Me.TextBox30.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox30.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(11, 9) = TextBox30.Value
TextBox42.Value = Sheets("Inicio").Cells(11, 10)

Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)
End Sub

Private Sub TextBox31_Change()

Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox31.Value
    Largo = Len(Me.TextBox31.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox31.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(12, 9) = TextBox31.Value
TextBox43.Value = Sheets("Inicio").Cells(12, 10)

Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)

End Sub

Private Sub TextBox32_Change()


Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox32.Value
    Largo = Len(Me.TextBox32.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox32.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(13, 9) = TextBox32.Value
TextBox44.Value = Sheets("Inicio").Cells(13, 10)

Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)

End Sub

Private Sub TextBox33_Change()


Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox33.Value
    Largo = Len(Me.TextBox33.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox33.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(14, 9) = TextBox33.Value
TextBox45.Value = Sheets("Inicio").Cells(14, 10)

Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)


End Sub

Private Sub TextBox34_Change()


Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox34.Value
    Largo = Len(Me.TextBox34.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox34.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(15, 9) = TextBox34.Value
TextBox46.Value = Sheets("Inicio").Cells(15, 10)

Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)


End Sub

Private Sub TextBox35_Change()


Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox35.Value
    Largo = Len(Me.TextBox35.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox35.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(16, 9) = TextBox35.Value
TextBox47.Value = Sheets("Inicio").Cells(16, 10)

Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)


End Sub

Private Sub TextBox36_Change()

Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox36.Value
    Largo = Len(Me.TextBox36.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox36.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(17, 9) = TextBox36.Value
TextBox48.Value = Sheets("Inicio").Cells(17, 10)

Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)


End Sub

Private Sub TextBox37_Change()

End Sub

Private Sub TextBox38_Change()

End Sub

Private Sub TextBox39_Change()

End Sub

Private Sub TextBox4_Change()
Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox4.Value
    Largo = Len(Me.TextBox4.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox4.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0
TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(9, 7) = TextBox4.Value

TextBox40.Value = Sheets("Inicio").Cells(9, 10)

End Sub

Private Sub TextBox40_Change()

End Sub

Private Sub TextBox41_Change()

End Sub

Private Sub TextBox42_Change()

End Sub

Private Sub TextBox43_Change()

End Sub

Private Sub TextBox44_Change()

End Sub

Private Sub TextBox45_Change()

End Sub

Private Sub TextBox46_Change()

End Sub

Private Sub TextBox47_Change()

End Sub

Private Sub TextBox48_Change()

End Sub

Private Sub TextBox49_Change()
Sheets("Inicio").Cells(5, 16) = TextBox49.Value
End Sub

Private Sub TextBox5_Change()

Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox5.Value
    Largo = Len(Me.TextBox5.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox5.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(10, 7) = TextBox5.Value
TextBox41.Value = Sheets("Inicio").Cells(10, 10)

End Sub

Private Sub TextBox50_Change()
Sheets("Inicio").Cells(5, 19) = TextBox50.Value
TextBox51.Value = Sheets("Inicio").Cells(5, 21)
Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)
End Sub

Private Sub TextBox51_Change()

End Sub

Private Sub TextBox52_Change()
Sheets("Inicio").Cells(9, 16) = TextBox49.Value
End Sub

Private Sub TextBox53_Change()
Sheets("Inicio").Cells(9, 19) = TextBox53.Value

TextBox54.Value = Sheets("Inicio").Cells(9, 21)
Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)
End Sub

Private Sub TextBox55_Change()
Sheets("Inicio").Cells(11, 16) = TextBox49.Value
End Sub

Private Sub TextBox56_Change()
Sheets("Inicio").Cells(11, 19) = TextBox56.Value

TextBox57.Value = Sheets("Inicio").Cells(11, 21)

Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value










TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)

End Sub

Private Sub TextBox57_Change()

End Sub

Private Sub TextBox58_Change()

End Sub

Private Sub TextBox59_Change()

End Sub

Private Sub TextBox6_Change()

Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox6.Value
    Largo = Len(Me.TextBox6.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox6.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(11, 7) = TextBox6.Value
TextBox42.Value = Sheets("Inicio").Cells(11, 10)
End Sub

Private Sub TextBox60_Change()

End Sub

Private Sub TextBox61_Change()
Sheets("Inicio").Cells(2, 21) = TextBox61.Value
End Sub

Private Sub TextBox63_Change()
Sheets("Inicio").Cells(13, 19) = TextBox63.Value

TextBox64.Value = Sheets("Inicio").Cells(13, 21)



TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)
End Sub

Private Sub TextBox66_Change()
Sheets("Inicio").Cells(7, 19) = TextBox66.Value
TextBox67.Value = Sheets("Inicio").Cells(7, 21)
Sheets("Inicio").Cells(7, 16) = TextBox68.Value




TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)



End Sub

Private Sub TextBox7_Change()

Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox7.Value
    Largo = Len(Me.TextBox7.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox7.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0


TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(12, 7) = TextBox7.Value
TextBox43.Value = Sheets("Inicio").Cells(12, 10)
End Sub

Private Sub TextBox8_Change()


Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox8.Value
    Largo = Len(Me.TextBox8.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox8.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(13, 7) = TextBox8.Value
TextBox44.Value = Sheets("Inicio").Cells(13, 10)

End Sub

Private Sub TextBox9_Change()


Dim Texto As Variant
    Dim Caracter As Variant
    Dim Largo As Integer
    On Error Resume Next
    Texto = Me.TextBox9.Value
    Largo = Len(Me.TextBox9.Value)
    For i = 1 To Largo
        Caracter = Mid(Texto, i, 1)
        If Caracter <> "" Then
            If Caracter < Chr(48) Or Caracter > Chr(57) Then
                Me.TextBox9.Value = Replace(Texto, Caracter, "")
            Else
            End If
        End If
    Next i
    On Error GoTo 0
    Caracter = 0
    Caracter1 = 0

TextBox62.Text = Sheets("Inicio").Cells(18, 10)
Sheets("Inicio").Cells(14, 7) = TextBox9.Value
TextBox45.Value = Sheets("Inicio").Cells(14, 10)
End Sub

Private Sub UserForm_Click()

End Sub

Private Sub UserForm_Initialize()





TextBox62.Text = Sheets("Inicio").Cells(18, 10)



TextBox48.Value = Sheets("Inicio").Cells(17, 10)

Sheets("Inicio").Cells(5, 16) = TextBox49.Value



Sheets("Inicio").Cells(9, 16) = TextBox52.Value




Sheets("Inicio").Cells(9, 16) = TextBox55.Value


TextBox1 = Sheets("Inicio").Cells(6, 7)
TextBox13 = Sheets("Inicio").Cells(6, 8)
TextBox25 = Sheets("Inicio").Cells(6, 9)

TextBox2 = Sheets("Inicio").Cells(7, 7)
TextBox14 = Sheets("Inicio").Cells(7, 8)
TextBox26 = Sheets("Inicio").Cells(7, 9)

TextBox3 = Sheets("Inicio").Cells(8, 7)
TextBox15 = Sheets("Inicio").Cells(8, 8)
TextBox27 = Sheets("Inicio").Cells(8, 9)

TextBox4 = Sheets("Inicio").Cells(9, 7)
TextBox16 = Sheets("Inicio").Cells(9, 8)
TextBox28 = Sheets("Inicio").Cells(9, 9)


TextBox5 = Sheets("Inicio").Cells(10, 7)
TextBox17 = Sheets("Inicio").Cells(10, 8)
TextBox29 = Sheets("Inicio").Cells(10, 9)


TextBox6 = Sheets("Inicio").Cells(11, 7)
TextBox18 = Sheets("Inicio").Cells(11, 8)
TextBox30 = Sheets("Inicio").Cells(11, 9)


TextBox7 = Sheets("Inicio").Cells(12, 7)
TextBox19 = Sheets("Inicio").Cells(12, 8)
TextBox31 = Sheets("Inicio").Cells(12, 9)


TextBox8 = Sheets("Inicio").Cells(13, 7)
TextBox20 = Sheets("Inicio").Cells(13, 8)
TextBox32 = Sheets("Inicio").Cells(13, 9)


TextBox9 = Sheets("Inicio").Cells(14, 7)
TextBox21 = Sheets("Inicio").Cells(14, 8)
TextBox32 = Sheets("Inicio").Cells(14, 9)

TextBox10 = Sheets("Inicio").Cells(15, 7)
TextBox22 = Sheets("Inicio").Cells(15, 8)
TextBox33 = Sheets("Inicio").Cells(15, 9)



TextBox11 = Sheets("Inicio").Cells(16, 7)
TextBox23 = Sheets("Inicio").Cells(16, 8)
TextBox34 = Sheets("Inicio").Cells(16, 9)


TextBox12 = Sheets("Inicio").Cells(17, 7)
TextBox24 = Sheets("Inicio").Cells(17, 8)
TextBox35 = Sheets("Inicio").Cells(17, 9)


TextBox50 = Sheets("Inicio").Cells(5, 19)
TextBox66 = Sheets("Inicio").Cells(7, 19)
TextBox53 = Sheets("Inicio").Cells(9, 19)
TextBox56 = Sheets("Inicio").Cells(11, 19)
TextBox63 = Sheets("Inicio").Cells(13, 19)

TextBox58.Value = Sheets("Inicio").Cells(20, 17)
TextBox59.Value = Sheets("Inicio").Cells(23, 17)
TextBox60.Value = Sheets("Inicio").Cells(26, 17)
End Sub

