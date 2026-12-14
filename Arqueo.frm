VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} Arqueo 
   Caption         =   "Arqueo General"
   ClientHeight    =   10010
   ClientLeft      =   126
   ClientTop       =   462
   ClientWidth     =   10752
   OleObjectBlob   =   "Arqueo.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "Arqueo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CommandButton1_Click()
MsgBox "Imprimiendo ....", vbExclamation

Worksheets("Resultado").PrintOut From:=1, To:=1, Copies:=1
End Sub

Private Sub Frame1_Click()

End Sub

Private Sub TextBox1_Change()

End Sub

Private Sub TextBox28_Change()

End Sub

Private Sub TextBox4_Change()

End Sub

Private Sub TextBox5_Change()

End Sub

Private Sub Label13_Click()

End Sub

Private Sub Label14_Click()

End Sub

Private Sub TextBox78_Change()

End Sub

Private Sub TextBox50_Change()

End Sub

Private Sub TextBox53_Change()

End Sub

Private Sub TextBox61_Change()

End Sub

Private Sub TextBox63_Change()

End Sub

Private Sub TextBox70_Change()





End Sub

Private Sub TextBox8_Change()

End Sub

Private Sub UserForm_Activate()


End Sub

Private Sub UserForm_Click()

End Sub

Private Sub UserForm_Initialize()
TextBox1.Value = Sheets("Ajuste").Cells(26, 7)
TextBox2.Value = Sheets("Ajuste").Cells(27, 7)
TextBox3.Value = Sheets("Ajuste").Cells(28, 7)
TextBox4.Value = Sheets("Ajuste").Cells(29, 7)
TextBox5.Value = Sheets("Ajuste").Cells(30, 7)
TextBox6.Value = Sheets("Ajuste").Cells(31, 7)
TextBox7.Value = Sheets("Ajuste").Cells(32, 7)
TextBox8.Value = Sheets("Ajuste").Cells(33, 7)
TextBox9.Value = Sheets("Ajuste").Cells(34, 7)
TextBox10.Value = Sheets("Ajuste").Cells(35, 7)
TextBox11.Value = Sheets("Ajuste").Cells(36, 7)
TextBox12.Value = Sheets("Ajuste").Cells(37, 7)








TextBox13.Value = Sheets("Ajuste").Cells(26, 8)
TextBox14.Value = Sheets("Ajuste").Cells(27, 8)
TextBox15.Value = Sheets("Ajuste").Cells(28, 8)
TextBox16.Value = Sheets("Ajuste").Cells(29, 8)
TextBox17.Value = Sheets("Ajuste").Cells(30, 8)
TextBox18.Value = Sheets("Ajuste").Cells(31, 8)
TextBox19.Value = Sheets("Ajuste").Cells(32, 8)
TextBox20.Value = Sheets("Ajuste").Cells(33, 8)
TextBox21.Value = Sheets("Ajuste").Cells(34, 8)
TextBox22.Value = Sheets("Ajuste").Cells(35, 8)
TextBox23.Value = Sheets("Ajuste").Cells(36, 8)
TextBox24.Value = Sheets("Ajuste").Cells(37, 8)




TextBox25.Value = Sheets("Ajuste").Cells(26, 9)
TextBox26.Value = Sheets("Ajuste").Cells(27, 9)
TextBox27.Value = Sheets("Ajuste").Cells(28, 9)
TextBox28.Value = Sheets("Ajuste").Cells(29, 9)
TextBox29.Value = Sheets("Ajuste").Cells(30, 9)
TextBox30.Value = Sheets("Ajuste").Cells(31, 9)
TextBox31.Value = Sheets("Ajuste").Cells(32, 9)
TextBox32.Value = Sheets("Ajuste").Cells(33, 9)
TextBox33.Value = Sheets("Ajuste").Cells(34, 9)
TextBox34.Value = Sheets("Ajuste").Cells(35, 9)
TextBox35.Value = Sheets("Ajuste").Cells(36, 9)
TextBox36.Value = Sheets("Ajuste").Cells(37, 9)





TextBox37.Value = Sheets("Ajuste").Cells(26, 10)
TextBox38.Value = Sheets("Ajuste").Cells(27, 10)
TextBox39.Value = Sheets("Ajuste").Cells(28, 10)
TextBox40.Value = Sheets("Ajuste").Cells(29, 10)
TextBox41.Value = Sheets("Ajuste").Cells(30, 10)
TextBox42.Value = Sheets("Ajuste").Cells(31, 10)
TextBox43.Value = Sheets("Ajuste").Cells(32, 10)
TextBox44.Value = Sheets("Ajuste").Cells(33, 10)
TextBox45.Value = Sheets("Ajuste").Cells(34, 10)
TextBox46.Value = Sheets("Ajuste").Cells(35, 10)
TextBox47.Value = Sheets("Ajuste").Cells(36, 10)
TextBox48.Value = Sheets("Ajuste").Cells(37, 10)

TextBox49.Value = Sheets("Ajuste").Cells(25, 19)
TextBox50.Value = Sheets("Ajuste").Cells(25, 22)
TextBox51.Value = Sheets("Ajuste").Cells(25, 24)



TextBox52.Value = Sheets("Ajuste").Cells(29, 19)
TextBox53.Value = Sheets("Ajuste").Cells(29, 22)
TextBox54.Value = Sheets("Ajuste").Cells(29, 24)


TextBox55.Value = Sheets("Ajuste").Cells(31, 19)
TextBox56.Value = Sheets("Ajuste").Cells(31, 22)
TextBox57.Value = Sheets("Ajuste").Cells(31, 24)





TextBox70.Value = Sheets("Inicio").Cells(7, 19)

TextBox71.Value = Sheets("Inicio").Cells(7, 21)

TextBox61.Value = Sheets("Inicio").Cells(13, 19)

TextBox62.Value = Sheets("Inicio").Cells(13, 21)


TextBox58.Value = Sheets("Ajuste").Cells(38, 20)
TextBox59.Value = Sheets("Ajuste").Cells(41, 20)
TextBox60.Value = Sheets("Ajuste").Cells(44, 20)



Sheets("Cajeros").Select


End Sub
