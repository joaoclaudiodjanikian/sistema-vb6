VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{D2618305-B2BB-11D2-925E-444553540000}#1.5#0"; "ReportX.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmrelpendport 
   ClientHeight    =   6885
   ClientLeft      =   1575
   ClientTop       =   2220
   ClientWidth     =   9585
   LinkTopic       =   "Form1"
   ScaleHeight     =   12.144
   ScaleMode       =   7  'Centimeter
   ScaleWidth      =   16.907
   Begin ReportX.ReportSection rptcabsocpend 
      Height          =   2025
      Left            =   3180
      Top             =   1710
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   3572
      Tipo            =   2
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ORDEM NUMÉRICA"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   8475
         TabIndex        =   11
         Top             =   1725
         Width           =   1680
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ORDEM ALFABÉTICA"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   1935
         TabIndex        =   8
         Top             =   1710
         Width           =   1920
      End
      Begin VB.Line Line1 
         BorderWidth     =   2
         X1              =   0
         X2              =   11900
         Y1              =   1995
         Y2              =   1995
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Relatório de sócios pendentes - Data ref:"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   0
         TabIndex        =   6
         Top             =   360
         Width           =   11900
      End
      Begin VB.Label lblhora 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   9210
         TabIndex        =   5
         Top             =   870
         Width           =   120
      End
      Begin VB.Label lbldata 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   675
         TabIndex        =   4
         Top             =   870
         Width           =   120
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "* * *  L I N S   C O U N T R Y   C L U B  * * *"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   0
         TabIndex        =   3
         Top             =   75
         Width           =   11900
      End
   End
   Begin MSComDlg.CommonDialog comdial 
      Left            =   1140
      Top             =   4995
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin ReportX.ReportSection rptdetsocpend 
      Height          =   330
      Left            =   3165
      Top             =   3720
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   582
      Begin ReportX.ReportField ReportField2 
         Height          =   240
         Left            =   1545
         TabIndex        =   1
         Top             =   30
         Width           =   4530
         _ExtentX        =   7990
         _ExtentY        =   423
         Campo           =   "nomesoc1"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField1 
         Height          =   240
         Left            =   585
         TabIndex        =   2
         Top             =   30
         Width           =   900
         _ExtentX        =   1588
         _ExtentY        =   423
         Campo           =   "codsoc1"
         Formato         =   "#-####"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField3 
         Height          =   240
         Left            =   7125
         TabIndex        =   9
         Top             =   30
         Width           =   4755
         _ExtentX        =   8387
         _ExtentY        =   423
         Campo           =   "nomesoc2"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField4 
         Height          =   240
         Left            =   6210
         TabIndex        =   10
         Top             =   30
         Width           =   870
         _ExtentX        =   1535
         _ExtentY        =   423
         Campo           =   "codsoc2"
         Formato         =   "#-####"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
   End
   Begin ReportX.ReportMain rptrespend 
      Height          =   480
      Left            =   240
      TabIndex        =   7
      Top             =   4995
      Visible         =   0   'False
      Width           =   480
      _ExtentX        =   847
      _ExtentY        =   847
      Pagina          =   9
      Divisao         =   1
      Regua           =   -1  'True
      Escala          =   7
      Titulo          =   ""
      PaginaReal      =   -1  'True
      Registrado      =   0   'False
   End
   Begin MSMask.MaskEdBox mskdtref 
      Height          =   300
      Left            =   3900
      TabIndex        =   0
      Top             =   3375
      Width           =   1635
      _ExtentX        =   2884
      _ExtentY        =   529
      _Version        =   393216
      Appearance      =   0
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
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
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
      Height          =   195
      Left            =   3900
      TabIndex        =   12
      Top             =   3165
      Width           =   1410
   End
   Begin VB.Image Image1 
      Height          =   6900
      Left            =   0
      Picture         =   "frmrelpendport.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   9600
   End
End
Attribute VB_Name = "frmrelpendport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbmenscarn As New ADODB.Recordset
Dim tbmenstit As New ADODB.Recordset
Dim tbdivida As New ADODB.Recordset
Dim tbsocio As New ADODB.Recordset
Dim tbrolsocalf As New ADODB.Recordset
Dim tbrolsocnum As New ADODB.Recordset
Dim wcodsoc, wtotal, wqt As Double
Dim j
Dim wnome, mudou As String * 1

Private Sub Form_Activate()
   If pendente = True Then
      mskdtref.SetFocus
   Else
      imprime
   End If
End Sub

Private Sub mskdtref_KeyDown(KeyCode As Integer, Shift As Integer)
   Dim pgi, pgf, nrocp, i, wnomesoc
   If KeyCode = vbKeyReturn And IsDate(mskdtref) Then
      mskdtref = Format(mskdtref, "dd/mm/yyyy")
      On Error GoTo erro
      BancoSQL.Execute "create table rolsocnum " _
                  & "(codsoc numeric, nome character(40))"
      GoTo continua
erro:
      BancoSQL.Execute "drop table rolsocnum"
      BancoSQL.Execute "create table rolsocnum " _
                     & "(codsoc numeric, nome character(40))"
continua:
      fechamenscarn
      tbmenscarn.Open "select * from pesqmenscarndtvcto ('" & Format(mskdtref, "yyyy/mm/dd") & "')", BancoSQL
      fechadivida
      tbdivida.Open "select * from pesqdivdtvcto ('" & Format(mskdtref, "yyyy/mm/dd") & "')", BancoSQL
      fechamenstit
      tbmenstit.Open "select * from pesqmenstitdtvcto ('" & Format(mskdtref, "yyyy/mm/dd") & "')", BancoSQL
      fecharolsocnum
      tbrolsocnum.Open "select * from rolsocnum", BancoSQL
      If Not tbmenscarn.EOF Then
         tbmenscarn.MoveFirst
         Do
            If wcodsoc <> tbmenscarn!codsoc Then
               wcodsoc = tbmenscarn!codsoc
               fechasocio
               tbsocio.Open "select * from pesqsoccod ('" & tbmenscarn!codsoc & "')", BancoSQL
               If Not tbsocio.EOF Then
                  wnomesoc = tbsocio!nome
               Else
                  wnomesoc = ""
               End If
               BancoSQL.Execute "insert into rolsocnum (codsoc, nome) values ('" & tbmenscarn!codsoc & "', '" & wnomesoc & "')"
            End If
            tbmenscarn.MoveNext
         Loop Until tbmenscarn.EOF
      End If
      If Not tbmenstit.EOF Then
         tbmenstit.MoveFirst
         Do
            If wcodsoc <> tbmenstit!codsoc Then
               wcodsoc = tbmenstit!codsoc
               fechasocio
               tbsocio.Open "select * from pesqsoccod ('" & tbmenstit!codsoc & "')", BancoSQL
               If Not tbsocio.EOF Then
                  wnomesoc = tbsocio!nome
               Else
                  wnomesoc = ""
               End If
               BancoSQL.Execute "insert into rolsocnum (codsoc, nome) values ('" & tbmenstit!codsoc & "', '" & wnomesoc & "')"
            End If
            tbmenstit.MoveNext
         Loop Until tbmenstit.EOF
      End If
      If Not tbdivida.EOF Then
         tbdivida.MoveFirst
         Do
            If wcodsoc <> tbdivida!codsoc Then
               wcodsoc = tbdivida!codsoc
               fechasocio
               tbsocio.Open "select * from pesqsoccod ('" & tbdivida!codsoc & "')", BancoSQL
               If Not tbsocio.EOF Then
                  wnomesoc = tbsocio!nome
               Else
                  wnomesoc = ""
               End If
               BancoSQL.Execute "insert into rolsocnum (codsoc, nome) values ('" & tbdivida!codsoc & "', '" & wnomesoc & "')"
            End If
            tbdivida.MoveNext
         Loop Until tbdivida.EOF
      End If
      fecharolsocalf
      tbrolsocalf.Open "select * from rolsocnum order by nome", BancoSQL
      fecharolsocnum
      tbrolsocnum.Open "select * from rolsocnum order by codsoc", BancoSQL
      If Not tbrolsocnum.EOF Then
         If MsgBox("Imprime em jato de tinta", vbQuestion + vbYesNo, "Impressão") = vbYes Then
            Set rptrespend.Recordset = tbrolsocnum
            lbldata = "Data: " + Format(Now, "dd/mm/yyyy")
            lblhora = "Hora: " + Format(Time, "hh:mm:ss")
            Label2 = Label2 + Format(mskdtref, "mm/yyyy")
            rptrespend.Ativar
            Unload Me
         Else
            comdial.CancelError = True
            On Error GoTo trataerro
            comdial.ShowPrinter
            pgi = comdial.FromPage
            pgf = comdial.ToPage
            nrocp = comdial.Copies
            j = 0
            For i = 1 To nrocp
               tbrolsocalf.MoveFirst
               tbrolsocnum.MoveFirst
               Open "lpt1:" For Output As #1
               Print #1, Chr(27) + "C" + Chr(66)
               Do
                  If j = 0 Or j >= 60 Then
                     If j >= 60 Then
                        Print #1, Chr(12)
                        j = 0
                     End If
                     cabecalho
                  End If
                  vtexconv = "": removeacentos (tbrolsocalf!nome)
                  vtexconv1 = "": removeacentos1 (tbrolsocnum!nome)
                  Print #1, Format(tbrolsocalf!codsoc, "#-####") + " " + Mid(vtexconv, 1, 30); Tab(41); Format(tbrolsocnum!codsoc, "#-####") + " " + Mid(vtexconv1, 1, 30)
                  j = j + 1
                  tbrolsocnum.MoveNext
                  tbrolsocalf.MoveNext
               Loop Until tbrolsocnum.EOF
               Print #1, "------------------------------------------------------------------------------"
               Close #1
            Next
         End If
      End If
trataerro:
      fecharolsocnum
      BancoSQL.Execute "drop table rolsocnum"
   ElseIf KeyCode = vbKeyF2 Then
      fecharolsocnum
      BancoSQL.Execute "drop table rolsocnum"
   End If
End Sub

Private Sub rptrespend_FormulaCampo(ByVal Campo As String, Valor As Variant)
   Select Case Campo
      Case "codsoc1"
         If Not tbrolsocalf.EOF Then Valor = tbrolsocalf!codsoc
      Case "nomesoc1"
         If Not tbrolsocalf.EOF Then Valor = tbrolsocalf!nome
         If Not tbrolsocalf.EOF Then tbrolsocalf.MoveNext
      Case "codsoc2"
         Valor = tbrolsocnum!codsoc
      Case "nomesoc2"
         Valor = tbrolsocnum!nome
   End Select
End Sub
Private Sub cabecalho()
             '123456789012345678901234567890123456789012345678901234567890123456789012345678"
   Print #1, "------------------------------------------------------------------------------"
   j = j + 1
   Print #1, "|                                                                            |"
   j = j + 1
   Print #1, "|                * * *  L I N S  C O U N T R Y  C L U B  * * *               |"
   j = j + 1
   Print #1, "|                                                                            |"
   j = j + 1
   Print #1, "------------------------------------------------------------------------------"
   j = j + 1
   Print #1, "|                                                                            |"
   j = j + 1
   Print #1, "|               Relatorio de socios pendentes - Data ref: " + Format(mskdtref, "dd/mm/yyyy"); Tab(78); "|"
   j = j + 1
   Print #1, "|"; Tab(78); "|"
   j = j + 1
   Print #1, "| " + "Data: " + Format(Now, "dd/mm/yyyy"); Tab(60); "Hora: " + Format(Time, "hh:mm:ss"); Tab(78); "|"
   j = j + 1
   Print #1, "|"; Tab(78); "|"
   j = j + 1
   Print #1, "|           ORDEM ALFABETICA                      ORDEM NUMERICA             |"
   j = j + 1
   Print #1, "------------------------------------------------------------------------------"
   j = j + 1
End Sub

Private Sub cabecalho1()
             '123456789012345678901234567890123456789012345678901234567890123456789012345678"
   Print #1, "------------------------------------------------------------------------------"
   j = j + 1
   Print #1, "|                                                                            |"
   j = j + 1
   Print #1, "|                * * *  L I N S  C O U N T R Y  C L U B  * * *               |"
   j = j + 1
   Print #1, "|                                                                            |"
   j = j + 1
   Print #1, "------------------------------------------------------------------------------"
   j = j + 1
   Print #1, "|                                                                            |"
   j = j + 1
   Print #1, "|                        Relatorio de socios ativos "; Tab(78); "|"
   j = j + 1
   Print #1, "|"; Tab(78); "|"
   j = j + 1
   Print #1, "| " + "Data: " + Format(Now, "dd/mm/yyyy"); Tab(60); "Hora: " + Format(Time, "hh:mm:ss"); Tab(78); "|"
   j = j + 1
   Print #1, "|"; Tab(78); "|"
   j = j + 1
   Print #1, "|           ORDEM ALFABETICA                      ORDEM NUMERICA             |"
   j = j + 1
   Print #1, "------------------------------------------------------------------------------"
   j = j + 1
End Sub

Private Sub imprime()
   Dim pgi, pgf, nrocp, i
   If MsgBox("Imprime todos os sócios", vbQuestion + vbYesNo, "Atenção") = vbYes Then
      fecharolsocalf
      tbrolsocalf.Open "select * from pesqsocordn()", BancoSQL
      fecharolsocnum
      tbrolsocnum.Open "select * from pesqsocordc ()", BancoSQL
   Else
      fecharolsocalf
      tbrolsocalf.Open "select * from pesqsoc15n ('15')", BancoSQL
      fecharolsocnum
      tbrolsocnum.Open "select * from pesqsoc15c ('15')", BancoSQL
   End If
   If Not tbrolsocnum.EOF Then
      If MsgBox("Imprime em jato de tinta", vbQuestion + vbYesNo, "Impressão") = vbYes Then
         Set rptrespend.Recordset = tbrolsocnum
         lbldata = "Data: " + Format(Now, "dd/mm/yyyy")
         lblhora = "Hora: " + Format(Time, "hh:mm:ss")
         Label2 = "Relatório de sócios ativos"
         rptrespend.Ativar
         Unload Me
      Else
         comdial.CancelError = True
         On Error GoTo trataerro1
         comdial.ShowPrinter
         pgi = comdial.FromPage
         pgf = comdial.ToPage
         nrocp = comdial.Copies
         j = 0
         For i = 1 To nrocp
            tbrolsocalf.MoveFirst
            tbrolsocnum.MoveFirst
            Open "lpt1:" For Output As #1
            Print #1, Chr(27) + "C" + Chr(66)
            Do
               If j = 0 Or j >= 60 Then
                  If j >= 60 Then
                     Print #1, Chr(12)
                     j = 0
                  End If
                  cabecalho1
               End If
               vtexconv = "": removeacentos (tbrolsocalf!nome)
               vtexconv1 = "": removeacentos1 (tbrolsocnum!nome)
               Print #1, Format(tbrolsocalf!codsoc, "#-####") + " " + Mid(vtexconv, 1, 30); Tab(41), Format(tbrolsocnum!codsoc, "#-####") + " " + Mid(vtexconv1, 1, 30)
               j = j + 1
               tbrolsocnum.MoveNext
               tbrolsocalf.MoveNext
            Loop Until tbrolsocnum.EOF
            Print #1, "------------------------------------------------------------------------------"
            Close #1
         Next
      End If
   End If
trataerro1:
   fecharolsocalf
   fecharolsocnum
End Sub

Private Sub fechamenscarn()
   On Error GoTo sai
   tbmenscarn.Close
sai:
End Sub

Private Sub fechamenstit()
   On Error GoTo sai
   tbmenstit.Close
sai:
End Sub

Private Sub fechadivida()
   On Error GoTo sai
   tbdivida.Close
sai:
End Sub

Private Sub fechasocio()
   On Error GoTo sai
   tbsocio.Close
sai:
End Sub

Private Sub fecharolsocalf()
   On Error GoTo sai
   tbrolsocalf.Close
sai:
End Sub

Private Sub fecharolsocnum()
   On Error GoTo sai
   tbrolsocnum.Close
sai:
End Sub

