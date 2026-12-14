VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Principal 
   Caption         =   "CashFound"
   ClientHeight    =   9422.001
   ClientLeft      =   126
   ClientTop       =   462
   ClientWidth     =   6888
   OleObjectBlob   =   "Principal.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Principal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CommandButton1_Click()

Fondos.Show


End Sub

Private Sub TextBox2_Change()

End Sub

Private Sub CommandButton2_Click()

Arqueo.Show

End Sub

Private Sub CommandButton3_Click()

cinco = Sheets("Inicio").Cells(9, 9)
dos = Sheets("Inicio").Cells(10, 8)
un = Sheets("Inicio").Cells(11, 8)
Uno = Sheets("Inicio").Cells(11, 9)
Quini = Sheets("Inicio").Cells(12, 7)
Cien = Sheets("Inicio").Cells(13, 7)
Cincu = Sheets("Inicio").Cells(14, 7)
Veinti = Sheets("Inicio").Cells(15, 7)
Diez = Sheets("Inicio").Cells(16, 7)

Fond = Sheets("Inicio").Cells(9, 19)

If cinco >= 20 And dos >= 6 And un >= 12 And Uno >= 20 And Quini >= 1 And Cien >= 1 And Cincu >= 1 And Veinti >= 1 And Diez >= 2 Then
MsgBox "Se crearan 20 Fondos", vbInformation


Sheets("Inicio").Cells(9, 9) = cinco - 20
Sheets("Inicio").Cells(10, 8) = dos - 6
Sheets("Inicio").Cells(11, 8) = un - 12
Sheets("Inicio").Cells(11, 9) = Uno - 20
Sheets("Inicio").Cells(12, 7) = Quini - 1
Sheets("Inicio").Cells(13, 7) = Cien - 1
Sheets("Inicio").Cells(14, 7) = Cincu - 1
Sheets("Inicio").Cells(15, 7) = Veinti - 1
Sheets("Inicio").Cells(16, 7) = Diez - 2


Sheets("Inicio").Cells(9, 19) = Fond + 20



 Sheets("Ajuste").Cells(29, 22) = Fond + 20

Else

MsgBox "No hay Dinero para Fondos", vbCritical

End If

End Sub

Private Sub CommandButton4_Click()

Gastos.Show

End Sub

Private Sub CommandButton5_Click()

cinco = Sheets("Inicio").Cells(9, 9)
cinco1 = Sheets("Ajuste").Cells(29, 9)

Fond = Sheets("Inicio").Cells(9, 19)

If cinco >= 3 And Sheets("Inicio").Cells(7, 19) <= 5 Then

MsgBox "Se creo Fondo de Money Center", vbExclamation




Sheets("Inicio").Cells(9, 9) = cinco - 3



Sheets("Inicio").Cells(7, 19) = Sheets("Inicio").Cells(7, 19) + 1
Sheets("Inicio").Cells(9, 19) = Fond - 1

Sheets("Ajuste").Cells(29, 22) = Sheets("Inicio").Cells(9, 19)


 
 
 
 
Else

MsgBox "No hay Dinero para Fondos", vbCritical

End If
End Sub

Private Sub CommandButton6_Click()

Sheets("Inicio").Cells(7, 19) = Sheets("Inicio").Cells(7, 19) - 1
 Sheets("Inicio").Cells(13, 19) = Sheets("Inicio").Cells(13, 19) + 1
 MsgBox "Salida  de MC ", vbInformation
 
End Sub

Private Sub Cuadrar_Click()

Entrada.Show

End Sub

Private Sub CommandButton10_Click()
Sheets("Inicio").Cells(7, 19) = Sheets("Inicio").Cells(7, 19) - 1
 Sheets("Inicio").Cells(13, 19) = Sheets("Inicio").Cells(13, 19) + 1
 MsgBox "Salida  de MC ", vbInformation
End Sub

Private Sub CommandButton11_Click()
Inicial.Show
End Sub

Private Sub CommandButton12_Click()
Arqueo.Show
End Sub

Private Sub CommandButton13_Click()
Entrada.Show
End Sub

Private Sub CommandButton14_Click()
Fondos.Show
End Sub

Private Sub CommandButton7_Click()
Gastos.Show
End Sub

Private Sub CommandButton8_Click()

cinco = Sheets("Inicio").Cells(9, 9)
dos = Sheets("Inicio").Cells(10, 8)
Dos2 = Sheets("Inicio").Cells(10, 9)
un = Sheets("Inicio").Cells(11, 8)
Uno = Sheets("Inicio").Cells(11, 9)
Quini = Sheets("Inicio").Cells(12, 7)
Quini2 = Sheets("Inicio").Cells(12, 8)
Cincu = Sheets("Inicio").Cells(14, 7)
Veinti = Sheets("Inicio").Cells(15, 7)
Diez = Sheets("Inicio").Cells(16, 7)
Cien = Sheets("Inicio").Cells(13, 7)

Fond = Sheets("Inicio").Cells(9, 19)
If cinco >= 20 And dos >= 4 And Dos2 >= 20 And un >= 12 And Uno >= 40 And Quini >= 1 And Cincu >= 2 And Veinti >= 2 Then
MsgBox "Se crearan 20 Fondos", vbInformation


Sheets("Inicio").Cells(9, 9) = cinco - 20
Sheets("Inicio").Cells(10, 8) = dos - 4
Sheets("Inicio").Cells(10, 9) = Dos2 - 20
Sheets("Inicio").Cells(11, 8) = un - 12
Sheets("Inicio").Cells(11, 9) = Uno - 40
Sheets("Inicio").Cells(12, 7) = Quini - 1
Sheets("Inicio").Cells(14, 7) = Cincu - 2
Sheets("Inicio").Cells(15, 7) = Veinti - 1






Worksheets("Historial").Activate


Dim Ultima As Long

Ultima = 0

Ultima = Range("A65536").End(xlUp).Row






Ultima = Ultima + 1

Cells(Ultima, 1).Select



Sheets("Historial").Cells(Ultima, 1) = "Creacion de 20 Fondos"
Sheets("Historial").Cells(Ultima, 5) = "20"
Sheets("Historial").Cells(Ultima, 6) = "4"
Sheets("Historial").Cells(Ultima, 7) = "20"
Sheets("Historial").Cells(Ultima, 8) = "12"
Sheets("Historial").Cells(Ultima, 9) = "40"
Sheets("Historial").Cells(Ultima, 10) = "1"
Sheets("Historial").Cells(Ultima, 11) = "2"
Sheets("Historial").Cells(Ultima, 12) = "2"

Sheets("Historial").Cells(Ultima, 14) = Format(Date, "mm/dd/yy")





Sheets("Inicio").Cells(9, 19) = Fond + 20



 Sheets("Ajuste").Cells(29, 22) = Fond + 20

Else

MsgBox "No hay Dinero para Fondos", vbCritical

End If
End Sub

Private Sub CommandButton9_Click()
cinco = Sheets("Inicio").Cells(9, 9)
cinco1 = Sheets("Ajuste").Cells(29, 9)
dos = Sheets("Inicio").Cells(10, 9)
Fond = Sheets("Inicio").Cells(9, 19)

If cinco >= 3 And Sheets("Inicio").Cells(7, 19) <= 9 And dos >= 5 Then

MsgBox "Se creo Fondo de Money Center", vbExclamation




Sheets("Inicio").Cells(9, 9) = cinco - 3

Sheets("Inicio").Cells(10, 9) = dos - 5

Sheets("Inicio").Cells(7, 19) = Sheets("Inicio").Cells(7, 19) + 1
Sheets("Inicio").Cells(9, 19) = Fond - 1

Sheets("Ajuste").Cells(29, 22) = Sheets("Inicio").Cells(9, 19)


 
 
 
 
Else

MsgBox "No hay Dinero para Fondos", vbCritical

End If
End Sub

Private Sub Label1_Click()

End Sub

Private Sub Label3_Click()

End Sub

Private Sub Label4_Click()

End Sub

Private Sub Label5_Click()

End Sub

Private Sub Label6_Click()

End Sub

Private Sub Label7_Click()

End Sub

Private Sub Salida_Click()

Inicial.Show

End Sub

Private Sub UserForm_Click()

Label2.Caption = Sheets("Inicio").Cells(2, 21)
Label3.Caption = TimeValue(Now)
Label5.Caption = Sheets("Inicio").Cells(1, 13)
Label6.Caption = Sheets("Ajuste").Cells(29, 22)

End Sub


Private Sub UserForm_Initialize()



 

Label2.Caption = Sheets("Inicio").Cells(2, 21)
Label3.Caption = Format(Date, "dddd d mmmm yyyy")
Label5.Caption = Sheets("Inicio").Cells(1, 13)
Label6.Caption = Sheets("Ajuste").Cells(29, 22)




   Dim ctl As MSForms.Control

   
    For Each ctl In Me.Controls
        If TypeName(ctl) = "CommandButton" Then
            With ctl
                .BackColor = RGB(0, 112, 192)
                .ForeColor = vbWhite
                .Font.Name = "Segoe UI"
                .Font.Size = 10
                .Font.Bold = True
                .Height = 20
                .Width = 90
            End With
        End If
    Next ctl

 
    
End Sub


