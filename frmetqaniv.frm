VERSION 5.00
Begin VB.Form frmetqaniv 
   ClientHeight    =   3900
   ClientLeft      =   4365
   ClientTop       =   4245
   ClientWidth     =   8400
   LinkTopic       =   "Form1"
   ScaleHeight     =   3900
   ScaleWidth      =   8400
   Begin VB.Frame Frame11 
      Caption         =   "Etq. coluna"
      Height          =   660
      Left            =   5820
      TabIndex        =   19
      Top             =   1050
      Width           =   1245
      Begin VB.ComboBox cmbetqcol 
         Height          =   315
         ItemData        =   "frmetqaniv.frx":0000
         Left            =   90
         List            =   "frmetqaniv.frx":0022
         TabIndex        =   20
         Top             =   240
         Width           =   1065
      End
   End
   Begin VB.Frame Frame9 
      Caption         =   "Mês de aniversário"
      ForeColor       =   &H00808080&
      Height          =   660
      Left            =   1200
      TabIndex        =   17
      Top             =   975
      Width           =   1680
      Begin VB.ComboBox cmbmesaniv 
         Height          =   315
         ItemData        =   "frmetqaniv.frx":0045
         Left            =   105
         List            =   "frmetqaniv.frx":006D
         TabIndex        =   0
         Top             =   270
         Width           =   1455
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Configuração para etiqueta"
      ForeColor       =   &H00808080&
      Height          =   2790
      Left            =   1095
      TabIndex        =   1
      Top             =   585
      Width           =   6195
      Begin VB.Frame Frame10 
         Caption         =   "Espaço entre etq"
         Height          =   660
         Left            =   3000
         TabIndex        =   18
         Top             =   1965
         Width           =   1500
         Begin VB.ComboBox cmbespetq 
            Height          =   315
            ItemData        =   "frmetqaniv.frx":00A1
            Left            =   90
            List            =   "frmetqaniv.frx":0144
            TabIndex        =   8
            Top             =   240
            Width           =   1260
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Linha por polegada"
         ForeColor       =   &H00404040&
         Height          =   660
         Left            =   105
         TabIndex        =   15
         Top             =   1200
         Width           =   1680
         Begin VB.ComboBox cmblinpol 
            Height          =   315
            ItemData        =   "frmetqaniv.frx":0213
            Left            =   105
            List            =   "frmetqaniv.frx":021D
            TabIndex        =   16
            Top             =   270
            Width           =   1455
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Coluna"
         ForeColor       =   &H00404040&
         Height          =   660
         Left            =   1935
         TabIndex        =   13
         Top             =   1200
         Width           =   1245
         Begin VB.ComboBox cmbcol 
            Height          =   315
            ItemData        =   "frmetqaniv.frx":0227
            Left            =   90
            List            =   "frmetqaniv.frx":023D
            TabIndex        =   14
            Top             =   240
            Width           =   1065
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "2ª linha"
         ForeColor       =   &H00404040&
         Height          =   660
         Left            =   4725
         TabIndex        =   11
         Top             =   1185
         Width           =   1245
         Begin VB.ComboBox cmb2linha 
            Height          =   315
            ItemData        =   "frmetqaniv.frx":0253
            Left            =   90
            List            =   "frmetqaniv.frx":0266
            TabIndex        =   12
            Top             =   240
            Width           =   1065
         End
      End
      Begin VB.Frame Frame6 
         Caption         =   "3ª linha"
         ForeColor       =   &H00404040&
         Height          =   660
         Left            =   165
         TabIndex        =   9
         Top             =   1965
         Width           =   1245
         Begin VB.ComboBox cmb3linha 
            Height          =   315
            ItemData        =   "frmetqaniv.frx":0279
            Left            =   90
            List            =   "frmetqaniv.frx":028C
            TabIndex        =   10
            Top             =   240
            Width           =   1065
         End
      End
      Begin VB.Frame Frame7 
         Caption         =   "4ª linha"
         ForeColor       =   &H00404040&
         Height          =   660
         Left            =   1575
         TabIndex        =   6
         Top             =   1965
         Width           =   1245
         Begin VB.ComboBox cmb4linha 
            Height          =   315
            ItemData        =   "frmetqaniv.frx":029F
            Left            =   90
            List            =   "frmetqaniv.frx":02B2
            TabIndex        =   7
            Top             =   240
            Width           =   1065
         End
      End
      Begin VB.Frame Frame8 
         Caption         =   "Próxima etq"
         ForeColor       =   &H00404040&
         Height          =   660
         Left            =   4665
         TabIndex        =   4
         Top             =   1950
         Width           =   1245
         Begin VB.ComboBox cmbproxetq 
            Height          =   315
            ItemData        =   "frmetqaniv.frx":02C5
            Left            =   90
            List            =   "frmetqaniv.frx":02D8
            TabIndex        =   5
            Top             =   240
            Width           =   1065
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "1ª linha"
         ForeColor       =   &H00404040&
         Height          =   660
         Left            =   3330
         TabIndex        =   2
         Top             =   1200
         Width           =   1245
         Begin VB.ComboBox cmb1linha 
            Height          =   315
            ItemData        =   "frmetqaniv.frx":02EB
            Left            =   90
            List            =   "frmetqaniv.frx":02FE
            TabIndex        =   3
            Top             =   240
            Width           =   1065
         End
      End
   End
   Begin VB.Image Image1 
      Height          =   3915
      Left            =   -15
      Picture         =   "frmetqaniv.frx":0311
      Stretch         =   -1  'True
      Top             =   0
      Width           =   8415
   End
End
Attribute VB_Name = "frmetqaniv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbsocios As New ADODB.Recordset
Dim tbdepend As New ADODB.Recordset
Dim tbrolsoc As New ADODB.Recordset
Dim i As Integer, j As Integer
Dim wcodsoc1, wcodsoc2, wnome1, wnome2, wend1, wend2, wcep1, wcep2, wcid1, wcid2, wuf1, wuf2

Private Sub cmbproxetq_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then impetqsoc
End Sub

Private Sub impetqsoc()
   BancoSQL.Execute "create table rolsoc" + Trim(wnome) _
               & "(codsoc numeric, dtnasc date, seqdep numeric)"
   fechasocios
   tbsocios.Open "select * from pesqsocmesaniv ('" & cmbmesaniv & "')", BancoSQL
   If Not tbsocios.EOF Then
      fecharolsoc
      tbrolsoc.Open "select * " _
                  & "from rolsoc" + Trim(wnome), BancoSQL
      Do
         BancoSQL.Execute "insert into rolsoc" + Trim(wnome) _
                        & " (codsoc, dtnasc, seqdep) " _
                        & "values ('" & tbsocios!codsoc & "', '" & Format(tbsocios!dtnasct, "yyyy/mm/dd") & "', 0)"
         tbsocios.MoveNext
      Loop Until tbsocios.EOF
   End If
   fecharolsoc
   tbrolsoc.Open "select * " _
               & "from rolsoc" + Trim(wnome) _
               & " order by codsoc", BancoSQL
   If Not tbrolsoc.EOF Then
      If MsgBox("Imprime na matricial", vbQuestion + vbYesNo, "Atenção") = vbYes Then
         Open "lpt1:" For Output As #1
         'Open "etqaniv.txt" For Output As #1
         If cmblinpol = "8" Then
            Print #1, Chr(27) + "0" + Chr(15)
         Else
            Print #1, Chr(27) + "2" + Chr(15)
         End If
         Do
            For i = 1 To val(cmb1linha) - 1
               Print #1,
            Next
            fechasocios
            tbsocios.Open "select * from pesqsoccod ('" & tbrolsoc!codsoc & "')", BancoSQL
            fechadepend
            tbdepend.Open "select * from pesqdepcodsoc ('" & tbrolsoc!codsoc & "')", BancoSQL
            If Not tbsocios.EOF Then
               If tbrolsoc!seqdep = 0 Then
                  Print #1, Tab(val(cmbcol)); Format(tbrolsoc!codsoc, "#-####") + " " + IIf(Not IsNull(tbsocios!nome), tbsocios!nome, "")
               Else
                  Print #1, Tab(val(cmbcol)); Format(tbrolsoc!codsoc, "#-####") + " " + IIf(Not IsNull(tbdepend!nome), tbdepend!nome, "")
               End If
               For i = 1 To val(cmb2linha) - 1
                  Print #1,
               Next
               Print #1, Tab(val(cmbcol)); IIf(Not IsNull(tbsocios!endereco), tbsocios!endereco, "")
               For i = 1 To val(cmb3linha) - 1
                  Print #1,
               Next
               Print #1, Tab(val(cmbcol)); Format(tbsocios!cep, "00000-000")
               For i = 1 To val(cmb4linha) - 1
                  Print #1,
               Next
               Print #1, Tab(val(cmbcol)); IIf(Not IsNull(tbsocios!cidade), tbsocios!cidade, "") + " - " + IIf(Not IsNull(tbsocios!uf), tbsocios!uf, "")
               For i = 1 To val(cmbproxetq)
                  Print #1,
               Next
            End If
            tbrolsoc.MoveNext
         Loop Until tbrolsoc.EOF
         Close #1
      Else
         Printer.FontName = "Courier New"
         Printer.FontSize = 9
         j = 0
         For i = 1 To val(cmb1linha) - 1
            Printer.Print
         Next
         Do
            fechasocios
            tbsocios.Open "select * from pesqsoccod ('" & tbrolsoc!codsoc & "')", BancoSQL
            fechadepend
            tbdepend.Open "select * from pesqdepcodsoc ('" & tbrolsoc!codsoc & "')", BancoSQL
            If Not tbsocios.EOF Then
               wcodsoc1 = tbsocios!codsoc
               If tbrolsoc!seqdep = 0 Then
                  wnome1 = IIf(Not IsNull(tbsocios!nome), tbsocios!nome, "")
               Else
                  wnome1 = IIf(Not IsNull(tbdepend!nome), tbdepend!nome, "")
               End If
               
               wend1 = IIf(Not IsNull(tbsocios!endereco), tbsocios!endereco, "")
               wcep1 = tbsocios!cep
               wcid1 = IIf(Not IsNull(tbsocios!cidade), tbsocios!cidade, "")
               wuf1 = IIf(Not IsNull(tbsocios!uf), tbsocios!uf, "")
               tbsocios.MoveNext
               If Not tbsocios.EOF Then
                  wcodsoc2 = tbsocios!codsoc
                  wnome2 = IIf(Not IsNull(tbsocios!nome), tbsocios!nome, "")
                  wend2 = IIf(Not IsNull(tbsocios!endereco), tbsocios!endereco, "")
                  wcep2 = tbsocios!cep
                  wcid2 = IIf(Not IsNull(tbsocios!cidade), tbsocios!cidade, "")
                  wuf2 = IIf(Not IsNull(tbsocios!uf), tbsocios!uf, "")
               End If
            Else
               Exit Do
            End If
            For i = 1 To val(cmb2linha) - 1
               Printer.Print
            Next
            If Not tbsocios.EOF Then
               Printer.Print Tab(val(cmbcol)); wend1; Tab(val(cmbespetq)); wend2
            Else
               Printer.Print Tab(val(cmbcol)); wend1
            End If
            For i = 1 To val(cmb3linha) - 1
               Printer.Print
            Next
            If Not tbsocios.EOF Then
               Printer.Print Tab(val(cmbcol)); Format(wcep1, "00000-000"); Tab(val(cmbespetq)); Format(wcep2, "00000-000")
            Else
               Printer.Print Tab(val(cmbcol)); Format(wcep1, "00000-000")
            End If
            For i = 1 To val(cmb4linha) - 1
               Printer.Print
            Next
            If Not tbsocios.EOF Then
               Printer.Print Tab(val(cmbcol)); wcid1 + " - " + wuf1; Tab(val(cmbespetq)); wcid2 + " - " + wuf2
            Else
               Printer.Print Tab(val(cmbcol)); wcid1 + " - " + wuf1
               Exit Do
            End If
            For i = 1 To val(cmbproxetq)
               Printer.Print
            Next
            tbsocios.MoveNext
            j = j + 1
            If j >= val(cmbetqcol) Then
               Printer.NewPage
               For i = 1 To val(cmb1linha) - 1
                  Printer.Print
               Next
               j = 0
            End If
            If j = 1 Or j = 5 Then Printer.Print
         Loop Until tbrolsoc.EOF
         Printer.EndDoc
      End If
   End If
   tbrolsoc.Close
   BancoSQL.Execute "drop table rolsoc" + Trim(wnome)
End Sub

Private Sub fechasocios()
   On Error GoTo sai
   tbsocios.Close
sai:
End Sub

Private Sub fecharolsoc()
   On Error GoTo sai
   tbrolsoc.Close
sai:
End Sub

Private Sub fechadepend()
   On Error GoTo sai
   tbdepend.Close
sai:
End Sub

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "IMPRESSÃO DE ETIQUETAS  - ANIVERSARIANTES"
   cmblinpol.Text = 8
   cmbcol.Text = 1
   cmb1linha.Text = 8
   cmb2linha.Text = 1
   cmb3linha.Text = 1
   cmb4linha.Text = 1
   cmbproxetq.Text = 6
   For i = 1 To 80
      cmbespetq.List(i) = i
   Next
   cmbespetq.Text = 61
End Sub
