VERSION 5.00
Begin VB.Form frmetqcad 
   ClientHeight    =   3930
   ClientLeft      =   1800
   ClientTop       =   2760
   ClientWidth     =   8400
   LinkTopic       =   "Form1"
   ScaleHeight     =   3930
   ScaleWidth      =   8400
   Begin VB.Frame Frame9 
      Caption         =   "Mês de cadastro"
      Height          =   660
      Left            =   1185
      TabIndex        =   0
      Top             =   1065
      Width           =   1680
      Begin VB.ComboBox cmbmesaniv 
         Height          =   315
         ItemData        =   "frmetqcad.frx":0000
         Left            =   105
         List            =   "frmetqcad.frx":0028
         TabIndex        =   5
         Top             =   270
         Width           =   1455
      End
   End
   Begin VB.Frame Frame11 
      Caption         =   "Etq. coluna"
      Height          =   660
      Left            =   5820
      TabIndex        =   19
      Top             =   1005
      Width           =   1245
      Begin VB.ComboBox cmbetqcol 
         Height          =   315
         ItemData        =   "frmetqcad.frx":005C
         Left            =   90
         List            =   "frmetqcad.frx":007E
         TabIndex        =   20
         Top             =   240
         Width           =   1065
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Configuração para etiqueta"
      Height          =   2685
      Left            =   1080
      TabIndex        =   6
      Top             =   675
      Width           =   6195
      Begin VB.Frame Frame10 
         Caption         =   "Espaço entre etq"
         Height          =   660
         Left            =   2955
         TabIndex        =   18
         Top             =   1935
         Width           =   1500
         Begin VB.ComboBox cmbespetq 
            Height          =   315
            ItemData        =   "frmetqcad.frx":00A1
            Left            =   90
            List            =   "frmetqcad.frx":0144
            TabIndex        =   10
            Top             =   240
            Width           =   1260
         End
      End
      Begin VB.Frame Frame8 
         Caption         =   "Próxima etq"
         ForeColor       =   &H00404040&
         Height          =   660
         Left            =   4620
         TabIndex        =   17
         Top             =   1920
         Width           =   1245
         Begin VB.ComboBox cmbproxetq 
            Height          =   315
            ItemData        =   "frmetqcad.frx":0213
            Left            =   90
            List            =   "frmetqcad.frx":0226
            TabIndex        =   11
            Top             =   240
            Width           =   1065
         End
      End
      Begin VB.Frame Frame7 
         Caption         =   "4ª linha"
         ForeColor       =   &H00404040&
         Height          =   660
         Left            =   1530
         TabIndex        =   16
         Top             =   1935
         Width           =   1245
         Begin VB.ComboBox cmb4linha 
            Height          =   315
            ItemData        =   "frmetqcad.frx":0239
            Left            =   90
            List            =   "frmetqcad.frx":024C
            TabIndex        =   9
            Top             =   240
            Width           =   1065
         End
      End
      Begin VB.Frame Frame6 
         Caption         =   "3ª linha"
         ForeColor       =   &H00404040&
         Height          =   660
         Left            =   120
         TabIndex        =   15
         Top             =   1935
         Width           =   1245
         Begin VB.ComboBox cmb3linha 
            Height          =   315
            ItemData        =   "frmetqcad.frx":025F
            Left            =   90
            List            =   "frmetqcad.frx":0272
            TabIndex        =   8
            Top             =   240
            Width           =   1065
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "1ª linha"
         Height          =   660
         Left            =   3330
         TabIndex        =   14
         Top             =   1125
         Width           =   1245
         Begin VB.ComboBox cmb1linha 
            Height          =   315
            ItemData        =   "frmetqcad.frx":0285
            Left            =   90
            List            =   "frmetqcad.frx":0298
            TabIndex        =   3
            Top             =   240
            Width           =   1065
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "2ª linha"
         Height          =   660
         Left            =   4725
         TabIndex        =   13
         Top             =   1110
         Width           =   1245
         Begin VB.ComboBox cmb2linha 
            Height          =   315
            ItemData        =   "frmetqcad.frx":02AB
            Left            =   90
            List            =   "frmetqcad.frx":02BE
            TabIndex        =   4
            Top             =   240
            Width           =   1065
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Coluna"
         Height          =   660
         Left            =   1935
         TabIndex        =   12
         Top             =   1125
         Width           =   1245
         Begin VB.ComboBox cmbcol 
            Height          =   315
            ItemData        =   "frmetqcad.frx":02D1
            Left            =   90
            List            =   "frmetqcad.frx":02E7
            TabIndex        =   2
            Top             =   240
            Width           =   1065
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Linha por polegada"
         Height          =   660
         Left            =   105
         TabIndex        =   7
         Top             =   1125
         Width           =   1680
         Begin VB.ComboBox cmblinpol 
            Height          =   315
            ItemData        =   "frmetqcad.frx":02FD
            Left            =   105
            List            =   "frmetqcad.frx":0307
            TabIndex        =   1
            Top             =   270
            Width           =   1455
         End
      End
   End
   Begin VB.Image Image1 
      Height          =   3915
      Left            =   0
      Picture         =   "frmetqcad.frx":0311
      Stretch         =   -1  'True
      Top             =   0
      Width           =   8415
   End
End
Attribute VB_Name = "frmetqcad"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbsocios As New ADODB.Recordset
Dim tbrolsoc As New ADODB.Recordset
Dim i As Integer, j As Integer
Dim wcodsoc1, wcodsoc2, wnome1, wnome2, wend1, wend2, wcep1, wcep2, wcid1, wcid2, wuf1, wuf2

Private Sub cmbproxetq_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then impetqsoc
End Sub

Private Sub impetqsoc()
   BancoSQL.Execute "create table rolsoc " _
               & "(codsoc numeric, dtcad date)"
   fechasocios
   tbsocios.Open "select * from pesqsocmescad ('" & cmbmesaniv & "')", BancoSQL
   If Not tbsocios.EOF Then
      Set tbrolsoc = BancoSQL.OpenRecordset("select * " _
                           & "from rolsoc" + Trim(wnome))
      Do
         BancoSQL.Execute "insert into rolsoc" + Trim(wnome) _
                     & " (codsoc, dtcad) values ('" & tbsocios!codsoc & "', '" & tbsocios!dtcad & "')"
         tbsocios.MoveNext
      Loop Until tbsocios.EOF
   End If
   Set tbrolsoc = BancoSQL.OpenRecordset("select * " _
                        & "from rolsoc" + Trim(wnome) _
                        & "order by codsoc")
   If Not tbrolsoc.EOF Then
      If MsgBox("Imprime na matricial", vbQuestion + vbYesNo, "Atenção") = vbYes Then
         Open "lpt1:" For Output As #1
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
            If Not tbsocios.EOF Then
               Print #1, Tab(val(cmbcol)); Format(tbrolsoc!codsoc, "#-####") + " " + IIf(Not IsNull(tbsocios!nome), tbsocios!nome, "")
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
            If Not tbsocios.EOF Then
               wcodsoc1 = tbsocios!codsoc
               wnome1 = IIf(Not IsNull(tbsocios!nome), tbsocios!nome, "")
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
            If Not tbsocios.EOF Then
               Printer.Print Tab(val(cmbcol)); Format(wcodsoc1, "#-####") + " " + wnome1; Tab(val(cmbespetq)); Format(wcodsoc2, "#-####") + " " + wnome2
            Else
               Printer.Print Tab(val(cmbcol)); Format(wcodsoc1, "#-####") + " " + wnome1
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

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "IMPRESSÃO DE ETIQUETAS - CADASTROS"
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

