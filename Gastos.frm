VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Gastos 
   Caption         =   "Gastos"
   ClientHeight    =   9422.001
   ClientLeft      =   126
   ClientTop       =   462
   ClientWidth     =   10752
   OleObjectBlob   =   "Gastos.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Gastos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False



Private Sub Label14_Click()

End Sub

Private Sub TextBox14_Change()
 Sheets("Inicio").Cells(7, 3) = TextBox14.Value
  Label14.Caption = Sheets("Inicio").Cells(18, 4)

End Sub

Private Sub TextBox15_Change()
Sheets("Inicio").Cells(8, 3) = TextBox15.Value
 Label14.Caption = Sheets("Inicio").Cells(18, 4)

End Sub

Private Sub TextBox16_Change()
 Sheets("Inicio").Cells(9, 3) = TextBox16.Value
 Label14.Caption = Sheets("Inicio").Cells(18, 4)

End Sub

Private Sub TextBox17_Change()
 
 Sheets("Inicio").Cells(10, 3) = TextBox17.Value
 Label14.Caption = Sheets("Inicio").Cells(18, 4)

End Sub

Private Sub TextBox18_Change()
Sheets("Inicio").Cells(11, 3) = TextBox18.Value
 Label14.Caption = Sheets("Inicio").Cells(18, 4)

End Sub

Private Sub TextBox19_Change()
Sheets("Inicio").Cells(12, 3) = TextBox19.Value
 Label14.Caption = Sheets("Inicio").Cells(18, 4)

End Sub

Private Sub TextBox20_Change()
 Sheets("Inicio").Cells(13, 3) = TextBox20.Value
 Label14.Caption = Sheets("Inicio").Cells(18, 4)

End Sub

Private Sub TextBox21_Change()
 Sheets("Inicio").Cells(14, 3) = TextBox21.Value
 Label14.Caption = Sheets("Inicio").Cells(18, 4)

End Sub

Private Sub TextBox22_Change()
 Sheets("Inicio").Cells(15, 3) = TextBox22.Value
 Label14.Caption = Sheets("Inicio").Cells(18, 4)

End Sub

Private Sub TextBox23_Change()
Sheets("Inicio").Cells(16, 3) = TextBox23.Value
 Label14.Caption = Sheets("Inicio").Cells(18, 4)

End Sub

Private Sub TextBox24_Change()
Sheets("Inicio").Cells(17, 3) = TextBox24.Value
 Label14.Caption = Sheets("Inicio").Cells(18, 4)

End Sub

Private Sub TextBox37_Change()
 Sheets("Inicio").Cells(6, 4) = TextBox37.Value
 
  Label14.Caption = Sheets("Inicio").Cells(18, 4)
End Sub

Private Sub UserForm_Initialize()



TextBox2.Value = Sheets("Inicio").Cells(7, 2)
TextBox3.Value = Sheets("Inicio").Cells(8, 2)
TextBox4.Value = Sheets("Inicio").Cells(9, 2)
TextBox5.Value = Sheets("Inicio").Cells(10, 2)
TextBox6.Value = Sheets("Inicio").Cells(11, 2)
TextBox7.Value = Sheets("Inicio").Cells(12, 2)
TextBox8.Value = Sheets("Inicio").Cells(13, 2)
TextBox9.Value = Sheets("Inicio").Cells(14, 2)
TextBox10.Value = Sheets("Inicio").Cells(15, 2)
TextBox11.Value = Sheets("Inicio").Cells(16, 2)
TextBox12.Value = Sheets("Inicio").Cells(17, 2)




TextBox14.Value = Sheets("Inicio").Cells(7, 3)
TextBox15.Value = Sheets("Inicio").Cells(8, 3)
TextBox16.Value = Sheets("Inicio").Cells(9, 3)
TextBox17.Value = Sheets("Inicio").Cells(10, 3)
TextBox18.Value = Sheets("Inicio").Cells(11, 3)
TextBox19.Value = Sheets("Inicio").Cells(12, 3)
TextBox20.Value = Sheets("Inicio").Cells(13, 3)
TextBox21.Value = Sheets("Inicio").Cells(14, 3)
TextBox22.Value = Sheets("Inicio").Cells(15, 3)
TextBox23.Value = Sheets("Inicio").Cells(16, 3)
TextBox24.Value = Sheets("Inicio").Cells(17, 3)




TextBox26.Value = Sheets("Inicio").Cells(7, 4)
TextBox27.Value = Sheets("Inicio").Cells(8, 4)
TextBox28.Value = Sheets("Inicio").Cells(9, 4)
TextBox29.Value = Sheets("Inicio").Cells(10, 4)
TextBox30.Value = Sheets("Inicio").Cells(11, 4)
TextBox31.Value = Sheets("Inicio").Cells(12, 4)
TextBox32.Value = Sheets("Inicio").Cells(13, 4)
TextBox33.Value = Sheets("Inicio").Cells(14, 4)
TextBox34.Value = Sheets("Inicio").Cells(15, 4)
TextBox35.Value = Sheets("Inicio").Cells(16, 4)
TextBox36.Value = Sheets("Inicio").Cells(17, 4)

 Label14.Caption = Sheets("Inicio").Cells(18, 4)



End Sub

