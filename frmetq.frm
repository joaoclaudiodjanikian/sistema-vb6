VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmetq 
   ClientHeight    =   3915
   ClientLeft      =   4275
   ClientTop       =   3510
   ClientWidth     =   8415
   LinkTopic       =   "Form1"
   ScaleHeight     =   3915
   ScaleWidth      =   8415
   Begin VB.Frame Frame1 
      Caption         =   "Configuração para etiqueta"
      Height          =   2610
      Left            =   1080
      TabIndex        =   8
      Top             =   720
      Width           =   6195
      Begin VB.Frame Frame11 
         Caption         =   "Etq. coluna"
         Height          =   660
         Left            =   2415
         TabIndex        =   19
         Top             =   1800
         Width           =   1245
         Begin VB.ComboBox cmbetqcol 
            Height          =   315
            ItemData        =   "frmetq.frx":0000
            Left            =   90
            List            =   "frmetq.frx":0022
            TabIndex        =   20
            Top             =   240
            Width           =   1065
         End
      End
      Begin VB.Frame Frame10 
         Caption         =   "Espaço entre etq"
         Height          =   660
         Left            =   3060
         TabIndex        =   18
         Top             =   1080
         Width           =   1500
         Begin VB.ComboBox cmbespetq 
            Height          =   315
            ItemData        =   "frmetq.frx":0045
            Left            =   90
            List            =   "frmetq.frx":00E8
            TabIndex        =   6
            Top             =   240
            Width           =   1260
         End
      End
      Begin VB.Frame Frame3 
         Caption         =   "1ª linha"
         Height          =   660
         Left            =   3330
         TabIndex        =   15
         Top             =   315
         Width           =   1245
         Begin VB.ComboBox cmb1linha 
            Height          =   315
            ItemData        =   "frmetq.frx":01B7
            Left            =   90
            List            =   "frmetq.frx":01CA
            TabIndex        =   2
            Top             =   240
            Width           =   1065
         End
      End
      Begin VB.Frame Frame8 
         Caption         =   "Próxima etq"
         Height          =   660
         Left            =   4725
         TabIndex        =   14
         Top             =   1080
         Width           =   1245
         Begin VB.ComboBox cmbproxetq 
            Height          =   315
            ItemData        =   "frmetq.frx":01DD
            Left            =   90
            List            =   "frmetq.frx":01F0
            TabIndex        =   7
            Top             =   240
            Width           =   1065
         End
      End
      Begin VB.Frame Frame7 
         Caption         =   "4ª linha"
         Height          =   660
         Left            =   1665
         TabIndex        =   13
         Top             =   1080
         Width           =   1245
         Begin VB.ComboBox cmb4linha 
            Height          =   315
            ItemData        =   "frmetq.frx":0203
            Left            =   90
            List            =   "frmetq.frx":0216
            TabIndex        =   5
            Top             =   240
            Width           =   1065
         End
      End
      Begin VB.Frame Frame6 
         Caption         =   "3ª linha"
         Height          =   660
         Left            =   135
         TabIndex        =   12
         Top             =   1080
         Width           =   1245
         Begin VB.ComboBox cmb3linha 
            Height          =   315
            ItemData        =   "frmetq.frx":0229
            Left            =   90
            List            =   "frmetq.frx":023C
            TabIndex        =   4
            Top             =   240
            Width           =   1065
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "2ª linha"
         Height          =   660
         Left            =   4725
         TabIndex        =   11
         Top             =   300
         Width           =   1245
         Begin VB.ComboBox cmb2linha 
            Height          =   315
            ItemData        =   "frmetq.frx":024F
            Left            =   90
            List            =   "frmetq.frx":0262
            TabIndex        =   3
            Top             =   240
            Width           =   1065
         End
      End
      Begin VB.Frame Frame4 
         Caption         =   "Coluna"
         Height          =   660
         Left            =   1935
         TabIndex        =   10
         Top             =   315
         Width           =   1245
         Begin VB.ComboBox cmbcol 
            Height          =   315
            ItemData        =   "frmetq.frx":0275
            Left            =   90
            List            =   "frmetq.frx":028B
            TabIndex        =   1
            Top             =   240
            Width           =   1065
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Linha por polegada"
         Height          =   660
         Left            =   105
         TabIndex        =   9
         Top             =   315
         Width           =   1680
         Begin VB.ComboBox cmblinpol 
            Height          =   315
            ItemData        =   "frmetq.frx":02A1
            Left            =   105
            List            =   "frmetq.frx":02AB
            TabIndex        =   0
            Top             =   270
            Width           =   1455
         End
      End
   End
   Begin VB.Frame Frame9 
      Caption         =   "Data Referência"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   765
      Left            =   2880
      TabIndex        =   16
      Top             =   1800
      Width           =   1890
      Begin MSMask.MaskEdBox mskdtref 
         Height          =   360
         Left            =   120
         TabIndex        =   17
         Top             =   270
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   635
         _Version        =   393216
         BackColor       =   16382457
         ForeColor       =   10509827
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   " "
      End
   End
   Begin VB.Image Image1 
      Height          =   3915
      Left            =   0
      Picture         =   "frmetq.frx":02B5
      Stretch         =   -1  'True
      Top             =   0
      Width           =   8415
   End
End
Attribute VB_Name = "frmetq"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbsocios As New ADODB.Recordset
Dim tbmenscarn As New ADODB.Recordset
Dim tbdivida As New ADODB.Recordset
Dim tbmenstitu As New ADODB.Recordset
Dim tbrolsoc As New ADODB.Recordset
Dim tbrol As New ADODB.Recordset
Dim i As Integer, j As Integer, K As Integer
Dim wresp, wsoc
Dim wcodsoc1, wcodsoc2, wnome1, wnome2, wend1, wend2, wcep1, wcep2, wcid1, wcid2, wuf1, wuf2

Private Sub cmbproxetq_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If MsgBox("Imprime etiquetas para todos sócios", vbQuestion + vbYesNo, "Atenção") = vbYes Then
         impetqsoc
      Else
         Frame1.Visible = False
         Frame9.Visible = True
      End If
   End If
End Sub

Private Sub impetqsoc()
   If MsgBox("Todos sócios com 50%", vbQuestion + vbYesNo, "Atenção") = vbYes Then
      If MsgBox("Imprime em ordem alfabética", vbQuestion + vbYesNo, "Atenção") = vbYes Then
         fechasocios
         tbsocios.Open "select * from pesqsoc15n ('15')", BancoSQL
      Else
         fechasocios
         tbsocios.Open "select * from pesqsoc15c ('15')", BancoSQL
      End If
   Else
      If MsgBox("Imprime em ordem alfabética", vbQuestion + vbYesNo, "Atenção") = vbYes Then
         fechasocios
         tbsocios.Open "select * from pesqsocordn ()", BancoSQL
      Else
         fechasocios
         tbsocios.Open "select * from pesqsocordc ()", BancoSQL
      End If
   End If
   If Not tbsocios.EOF Then
      If MsgBox("Imprime na matricial", vbQuestion + vbYesNo, "Atenção") = vbYes Then
         Open "lpt1:" For Output As #1
         'Open "etiqueta.txt" For Output As #1
         If cmblinpol = "8" Then
            Print #1, Chr(27) + "0" + Chr(15)
         Else
            Print #1, Chr(27) + "2" + Chr(15)
         End If
         Do
            For i = 1 To val(cmb1linha) - 1
               Print #1,
            Next
            Print #1, Tab(val(cmbcol)); Format(tbsocios!codsoc, "#-####") + " " + IIf(Not IsNull(tbsocios!nome), tbsocios!nome, "")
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
            tbsocios.MoveNext
         Loop Until tbsocios.EOF
         Close #1
      Else
         Printer.FontName = "Courier New"
         Printer.FontSize = 9
         j = 0
         For i = 1 To val(cmb1linha) - 1
            Printer.Print
         Next
         Do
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
         Loop Until tbsocios.EOF
         Printer.EndDoc
      End If
   End If
End Sub

Private Sub impetqnot()
   BancoSQL.Execute "create table rolsoc" + Trim(wnome) _
               & " (codsoc numeric, dtvcto1 date, dtvcto2 date, dtvcto3 date, dtvcto4 date, dtvcto5 date, dtvcto6 date, dtvcto7 date, dtvcto8 date, dtvcto9 date, dtvcto10 date, dtvcto11 date, dtvcto12 date, tipo1 character(1), tipo2 character(1), tipo3 character(1), tipo4 character(1), tipo5 character(1), tipo6 character(1), tipo7 character(1), tipo8 character(1), tipo9 character(1), tipo10 character(1), tipo11 character(1), tipo12 character(1))"
   BancoSQL.Execute "create table rol" + Trim(wnome) _
               & " (codsoc numeric, dtvcto date, tipo character(1))"
   fechamenscarn
   tbmenscarn.Open "select * from pesqmenscarndtvcto ('" & Format(CDate(mskdtref) - 30, "yyyymm") + "15" & "')", BancoSQL
   fechadivida
   tbdivida.Open "select * from pesqdivdtvcto ('" & Format(CDate(mskdtref) - 30, "yyyymm") + "15" & "')", BancoSQL
   fechamenstitu
   tbmenstitu.Open "select * from pesqmenstitdtvcto ('" & Format(CDate(mskdtref) - 30, "yyyymm") + "15" & "')", BancoSQL
   tbrol.Open "select * from rol" + Trim(wnome), BancoSQL
   If wresp = vbYes Then
      If Not tbmenscarn.EOF Then
         wsoc = 0
         Do
            If wsoc <> tbmenscarn!codsoc Then
               wsoc = tbmenscarn!codsoc
               If DateDiff("m", tbmenscarn!dtvcto, CDate(mskdtref)) < 3 And _
                  DateDiff("m", tbmenscarn!dtvcto, CDate(mskdtref)) > 0 Then
                  Do While Not tbmenscarn.EOF
                     If wsoc = tbmenscarn!codsoc Then
                        BancoSQL.Execute "insert into rol" + Trim(wnome) _
                        & " (codsoc, dtvcto, tipo) values ('" & tbmenscarn!codsoc & "', " _
                        & "'" & Format(tbmenscarn!dtvcto, "yyyy/mm/dd") & "', 'C')"
                     Else
                        Exit Do
                     End If
                     tbmenscarn.MoveNext
                  Loop
               Else
                  tbmenscarn.MoveNext
               End If
            Else
               tbmenscarn.MoveNext
            End If
         Loop Until tbmenscarn.EOF
      End If
      If Not tbdivida.EOF Then
         wsoc = 0
         Do
            If wsoc <> tbdivida!codsoc Then
               wsoc = tbdivida!codsoc
               If DateDiff("m", tbdivida!dtvcto, CDate(mskdtref)) < 3 And _
                  DateDiff("m", tbdivida!dtvcto, CDate(mskdtref)) > 0 Then
                  Do While Not tbdivida.EOF
                     If wsoc = tbdivida!codsoc Then
                        BancoSQL.Execute "insert into rol" + Trim(wnome) _
                        & " (codsoc, dtvcto, tipo) values ('" & tbdivida!codsoc & "', " _
                        & "'" & Format(tbdivida!dtvcto, "yyyy/mm/dd") & "', 'C')"
                     Else
                        Exit Do
                     End If
                     tbdivida.MoveNext
                  Loop
               Else
                  tbdivida.MoveNext
               End If
            Else
               tbdivida.MoveNext
            End If
         Loop Until tbdivida.EOF
      End If
      If Not tbmenstitu.EOF Then
         wsoc = 0
         Do
            If wsoc <> tbmenstitu!codsoc Then
               wsoc = tbmenstitu!codsoc
               If DateDiff("m", tbmenstitu!dtvenc, CDate(mskdtref)) < 3 And _
                  DateDiff("m", tbmenstitu!dtvenc, CDate(mskdtref)) > 0 Then
                  Do While Not tbmenstitu.EOF
                     If wsoc = tbmenstitu!codsoc Then
                        BancoSQL.Execute "insert into rol" + Trim(wnome) _
                        & " (codsoc, dtvcto, tipo) values ('" & tbmenstitu!codsoc & "', " _
                        & "'" & Format(tbmenstitu!dtvenc, "yyyy/mm/dd") & "', 'T')"
                     Else
                        Exit Do
                     End If
                     tbmenstitu.MoveNext
                  Loop
               Else
                  tbmenstitu.MoveNext
               End If
            Else
               tbmenstitu.MoveNext
            End If
         Loop Until tbmenstitu.EOF
      End If
   Else
      If Not tbmenscarn.EOF Then
         Do
            BancoSQL.Execute "insert into rol" + Trim(wnome) _
            & " (codsoc, dtvcto, tipo) values ('" & tbmenscarn!codsoc & "', " _
            & "'" & Format(tbmenscarn!dtvcto, "yyyy/mm/dd") & "', 'C')"
            tbmenscarn.MoveNext
         Loop Until tbmenscarn.EOF
      End If
      If Not tbdivida.EOF Then
         Do
            BancoSQL.Execute "insert into rol" + Trim(wnome) _
            & " (codsoc, dtvcto, tipo) values ('" & tbdivida!codsoc & "', " _
            & "'" & Format(tbdivida!dtvcto, "yyyy/mm/dd") & "', 'C')"
            tbdivida.MoveNext
         Loop Until tbdivida.EOF
      End If
      If Not tbmenstitu.EOF Then
         Do
            BancoSQL.Execute "insert into rol" + Trim(wnome) _
            & " (codsoc, dtvcto, tipo) values ('" & tbmenstitu!codsoc & "', " _
            & "'" & Format(tbmenstitu!dtvenc, "yyyy/mm/dd") & "', 'T')"
            tbmenstitu.MoveNext
         Loop Until tbmenstitu.EOF
      End If
   End If
   fecharol
   tbrol.Open "select * " _
         & "from rol" + Trim(wnome) _
         & " order by codsoc, dtvcto", BancoSQL
   If Not tbrol.EOF Then
      Do
         fecharolsoc
         tbrolsoc.Open "select * " _
                  & "from rolsoc" + Trim(wnome) _
                  & " where codsoc = " & tbrol!codsoc & "", BancoSQL
         If tbrolsoc.EOF Then
            BancoSQL.Execute "insert into rolsoc" + Trim(wnome) _
                           & " (codsoc, dtvcto1, tipo1) values ('" & tbrol!codsoc & "', " _
                           & "'" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', '" & tbrol!Tipo & "')"
         Else
            With tbrolsoc
               If IsNull(!dtvcto2) Then
                  BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                           & " set dtvcto2 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                           & "tipo2 = '" & tbrol!Tipo & "' " _
                           & "where codsoc = " & tbrol!codsoc & ""
               ElseIf IsNull(!dtvcto3) Then
                  BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                           & " set dtvcto3 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                           & "tipo3 = '" & tbrol!Tipo & "' " _
                           & "where codsoc = " & tbrol!codsoc & ""
               ElseIf IsNull(!dtvcto4) Then
                  BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                           & " set dtvcto4 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                           & "tipo4 = '" & tbrol!Tipo & "' " _
                           & "where codsoc = " & tbrol!codsoc & ""
               ElseIf IsNull(!dtvcto5) Then
                  BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                           & " set dtvcto5 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                           & "tipo5 = '" & tbrol!Tipo & "' " _
                           & "where codsoc = " & tbrol!codsoc & ""
               ElseIf IsNull(!dtvcto6) Then
                  BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                           & " set dtvcto6 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                           & "tipo6 = '" & tbrol!Tipo & "' " _
                           & "where codsoc = " & tbrol!codsoc & ""
               ElseIf IsNull(!dtvcto7) Then
                  BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                           & " set dtvcto7 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                           & "tipo7 = '" & tbrol!Tipo & "' " _
                           & "where codsoc = " & tbrol!codsoc & ""
               ElseIf IsNull(!dtvcto8) Then
                  BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                           & " set dtvcto8 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                           & "tipo8 = '" & tbrol!Tipo & "' " _
                           & "where codsoc = " & tbrol!codsoc & ""
               ElseIf IsNull(!dtvcto9) Then
                  BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                           & " set dtvcto9 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                           & "tipo9 = '" & tbrol!Tipo & "' " _
                           & "where codsoc = " & tbrol!codsoc & ""
               ElseIf IsNull(!dtvcto10) Then
                  BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                           & " set dtvcto10 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                           & "tipo10 = '" & tbrol!Tipo & "' " _
                           & "where codsoc = " & tbrol!codsoc & ""
               ElseIf IsNull(!dtvcto11) Then
                  BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                           & " set dtvcto11 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                           & "tipo11 = '" & tbrol!Tipo & "' " _
                           & "where codsoc = " & tbrol!codsoc & ""
               ElseIf IsNull(!dtvcto12) Then
                  BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                           & " set dtvcto12 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                           & "tipo12 = '" & tbrol!Tipo & "' " _
                           & "where codsoc = " & tbrol!codsoc & ""
               End If
            End With
         End If
         tbrol.MoveNext
      Loop Until tbrol.EOF
   End If
   If wresp = vbYes Then
      fecharolsoc
      tbrolsoc.Open "select * " _
               & "from rolsoc" + Trim(wnome) _
               & " where dtvcto3 is null " _
               & "order by codsoc", BancoSQL
   Else
      fecharolsoc
      tbrolsoc.Open "select * " _
               & "from rolsoc" + Trim(wnome) _
               & " where dtvcto3 is not null " _
               & "order by codsoc", BancoSQL
   End If
   If Not tbrolsoc.EOF Then
      If MsgBox("Imprime na matricial", vbQuestion + vbYesNo, "Atenção") = vbYes Then
         Open "lpt1:" For Output As #1
         'Open "etiqueta.txt" For Output As #1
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
   tbrol.Close
   BancoSQL.Execute "drop table rol" + Trim(wnome)
   tbrolsoc.Close
   BancoSQL.Execute "drop table rolsoc" + Trim(wnome)
End Sub

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "IMPRESSÃO DE ETIQUETAS"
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

Private Sub mskdtref_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And IsDate(mskdtref) Then
      Frame9.Visible = False
      Frame1.Visible = True
      wresp = MsgBox("Imprime etiqueta para carta de cobrança", vbYesNo, "Atenção")
      impetqnot
   ElseIf KeyCode = vbKeyF2 Then
      On Error GoTo sai
      BancoSQL.Execute "drop table rol" + Trim(wnome)
      BancoSQL.Execute "drop table rolsoc" + Trim(wnome)
   End If
sai:
End Sub

Private Sub fechasocios()
   On Error GoTo sai
   tbsocios.Close
sai:
End Sub

Private Sub fechamenscarn()
   On Error GoTo sai
   tbmenscarn.Close
sai:
End Sub

Private Sub fechadivida()
   On Error GoTo sai
   tbdivida.Close
sai:
End Sub

Private Sub fechamenstitu()
   On Error GoTo sai
   tbmenstitu.Close
sai:
End Sub

Private Sub fecharol()
   On Error GoTo sai
   tbrol.Close
sai:
End Sub

Private Sub fecharolsoc()
   On Error GoTo sai
   tbrolsoc.Close
sai:
End Sub
