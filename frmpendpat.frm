VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{D2618305-B2BB-11D2-925E-444553540000}#1.5#0"; "ReportX.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmpendpat 
   ClientHeight    =   3795
   ClientLeft      =   4470
   ClientTop       =   2910
   ClientWidth     =   4050
   LinkTopic       =   "Form1"
   ScaleHeight     =   6.694
   ScaleMode       =   7  'Centimeter
   ScaleWidth      =   7.144
   Begin MSComDlg.CommonDialog comdial 
      Left            =   1710
      Top             =   3270
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin ReportX.ReportSection rptcabsocpend 
      Height          =   2025
      Left            =   1935
      Top             =   555
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   3572
      Tipo            =   2
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Boleto"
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
         Left            =   10245
         TabIndex        =   19
         Top             =   1485
         Width           =   720
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Data vencto"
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
         Left            =   2340
         TabIndex        =   15
         Top             =   1710
         Width           =   1320
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cód movto"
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
         Left            =   10230
         TabIndex        =   13
         Top             =   1725
         Width           =   1080
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor a receber"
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
         Left            =   3885
         TabIndex        =   12
         Top             =   1710
         Width           =   1800
      End
      Begin VB.Line Line1 
         BorderWidth     =   2
         X1              =   0
         X2              =   11450
         Y1              =   1995
         Y2              =   1995
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Pendências de Patrocinadores - Período de"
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
         Left            =   60
         TabIndex        =   11
         Top             =   735
         Width           =   11450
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
         Left            =   8880
         TabIndex        =   10
         Top             =   1020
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
         TabIndex        =   9
         Top             =   1035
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
         Left            =   2235
         TabIndex        =   8
         Top             =   435
         Width           =   7785
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Data Emissão"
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
         Left            =   615
         TabIndex        =   7
         Top             =   1710
         Width           =   1440
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Patrocinador"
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
         Left            =   5865
         TabIndex        =   6
         Top             =   1710
         Width           =   1440
      End
   End
   Begin ReportX.ReportMain rptpendpat 
      Height          =   480
      Left            =   210
      TabIndex        =   14
      Top             =   4530
      Visible         =   0   'False
      Width           =   480
      _ExtentX        =   847
      _ExtentY        =   847
      Pagina          =   9
      Divisao         =   1
      Regua           =   -1  'True
      Escala          =   7
      Titulo          =   ""
      Registrado      =   0   'False
   End
   Begin ReportX.ReportSection rptdetsocpend 
      Height          =   300
      Left            =   1935
      Top             =   2595
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   529
      Begin ReportX.ReportField rptval 
         Height          =   240
         Left            =   3825
         TabIndex        =   2
         Top             =   15
         Width           =   1845
         _ExtentX        =   3254
         _ExtentY        =   423
         Campo           =   "valor"
         Formato         =   "#,##0.00"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   1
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
         TabIndex        =   3
         Top             =   15
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   423
         Campo           =   "dtemis"
         Formato         =   "dd/mm/yyyy"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   2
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
         Left            =   10200
         TabIndex        =   4
         Top             =   15
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   423
         Campo           =   "codmovto"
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
      Begin ReportX.ReportField rptpat 
         Height          =   240
         Left            =   5835
         TabIndex        =   5
         Top             =   15
         Width           =   4260
         _ExtentX        =   7514
         _ExtentY        =   423
         Campo           =   "patrocinador"
         Caption         =   ""
         TipoCampo       =   2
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
      Begin ReportX.ReportField ReportField5 
         Height          =   240
         Left            =   2250
         TabIndex        =   16
         Top             =   15
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   423
         Campo           =   "dtvcto"
         Formato         =   "dd/mm/yyyy"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   2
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
   Begin MSMask.MaskEdBox mskdtini 
      Height          =   300
      Left            =   1440
      TabIndex        =   0
      Top             =   1530
      Width           =   1305
      _ExtentX        =   2302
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
   Begin MSMask.MaskEdBox mskdtfim 
      Height          =   300
      Left            =   1440
      TabIndex        =   1
      Top             =   2205
      Width           =   1305
      _ExtentX        =   2302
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
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data final"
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
      Left            =   1440
      TabIndex        =   18
      Top             =   1995
      Width           =   840
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data início"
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
      Left            =   1440
      TabIndex        =   17
      Top             =   1320
      Width           =   960
   End
   Begin VB.Image Image1 
      Height          =   3795
      Left            =   0
      Picture         =   "frmpendpat.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   4050
   End
End
Attribute VB_Name = "frmpendpat"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbacrecb As New ADODB.Recordset
Dim tbempresa As New ADODB.Recordset
Dim tbrolpat As New ADODB.Recordset
Dim tbeventos As New ADODB.Recordset
Dim j
Dim wcodigo, wvlrecb, wtotal As Double
Dim wdata As Date
Dim wpat, wdoc

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "RELATÓRIO DE PATROCINADORES PENDENTES"
End Sub

Private Sub mskdtfim_KeyDown(KeyCode As Integer, Shift As Integer)
   Dim pgi, pgf, nrocp, i
   If KeyCode = vbKeyReturn And IsDate(mskdtfim) Then
      mskdtfim = Format(mskdtfim, "dd/mm/yyyy")
      On Error GoTo erro
      BancoSQL.Execute "create table rolpat" + Trim(wnome) _
                  & " (codcli numeric, dtemis date, dtvcto date, valor numeric, patrocinador character (40), codmovto numeric, docmto numeric)"
      GoTo continua
erro:
      BancoSQL.Execute "drop table rolpat" + Trim(wnome)
      BancoSQL.Execute "create table rolpat" + Trim(wnome) _
                  & " (codcli numeric, dtemis date, dtvcto date, valor numeric, patrocinador character (40),codmovto numeric, docmto numeric)"
continua:
      fechaacrecb
      tbacrecb.Open "select * from pesqacrecbdtv ('" & Format(mskdtini, "yyyy/mm/dd") & "', " _
                                 & "'" & Format(mskdtfim, "yyyy/mm/dd") & "')", BancoSQL
      If Not tbacrecb.EOF Then
         wcodigo = tbacrecb!codcli
         wvlrecb = 0
         wtotal = 0
         fecharolpat
         tbrolpat.Open "select * from rolpat" + Trim(wnome), BancoSQL
         Do
            If wcodigo <> tbacrecb!codcli Then
               wpat = "TOTAL ==> " + Format(wvlrecb, "#,##0.00")
               BancoSQL.Execute "insert into rolpat" + Trim(wnome) _
                        & " (codcli, patrocinador) values ('" & tbacrecb!codcli & "', " _
                        & "'" & wpat & "')"
               BancoSQL.Execute "insert into rolpat" + Trim(wnome) _
                         & " (codcli, patrocinador) values (0,'')"
               wcodigo = tbacrecb!codcli
               wtotal = wtotal + wvlrecb
               wvlrecb = 0
            Else
               If Trim(tbacrecb!docmto) = "" Or IsNull(tbacrecb!docmto) Then wdoc = 0 Else wdoc = val(tbacrecb!docmto)
               fechaeventos
               tbeventos.Open "select * from pesqeventocod ('" & tbacrecb!codeven & "')", BancoSQL
               If Not tbeventos.EOF Then
                  BancoSQL.Execute "insert into rolpat" + Trim(wnome) _
                           & " (codcli, patrocinador, docmto) values ('" & tbacrecb!codcli & "', " _
                           & "'" & Trim(tbeventos!Descr) & "', '" & wdoc & "')"
               End If
               fechaempresa
               tbempresa.Open "select * from pesqempcod ('" & tbacrecb!codcli & "')", BancoSQL
               BancoSQL.Execute "insert into rolpat" + Trim(wnome) _
                        & " (codcli, patrocinador, dtemis, dtvcto, valor, codmovto, docmto) " _
                        & "values ('" & tbacrecb!codcli & "', '" & Trim(tbempresa!rsocial) & "', " _
                        & "'" & Format(tbacrecb!dtemis, "yyyy/mm/dd") & "', " _
                        & "'" & Format(tbacrecb!dtvcto, "yyyy/mm/dd") & "', " _
                        & "'" & Replace(tbacrecb!vlrecb, ",", ".") & "', " _
                        & "'" & tbacrecb!codmov & "', '" & wdoc & "')"
               wvlrecb = wvlrecb + tbacrecb!vlrecb
               tbacrecb.MoveNext
            End If
         Loop Until tbacrecb.EOF
         wpat = "TOTAL ==> " + Format(wvlrecb, "#,##0.00")
         BancoSQL.Execute "insert into rolpat" + Trim(wnome) _
                  & " (codcli, patrocinador) values ('" & wcodigo & "', " _
                  & "'" & wpat & "')"
         wtotal = wtotal + wvlrecb
         wpat = "TOTAL GERAL==> " + Format(wtotal, "#,##0.00")
         BancoSQL.Execute "insert into rolpat" + Trim(wnome) _
                   & " (patrocinador) values ('" & wpat & "')"
      End If
      fecharolpat
      tbrolpat.Open "select * from rolpat" + Trim(wnome), BancoSQL
      If Not tbrolpat.EOF Then
         If MsgBox("Imprime na jato de tinta", vbQuestion + vbYesNo, "Impressão") = vbYes Then
            Set rptpendpat.Recordset = tbrolpat
            lbldata = "Data: " + Format(Now, "dd/mm/yyyy")
            lblhora = "Hora: " + Format(Time, "hh:mm:ss")
            Label2 = Label2 + Format(mskdtini, "dd/mm/yyyy") + " a " + Format(mskdtfim, "dd/mm/yyyy")
            rptpendpat.Ativar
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
               Open "lpt1:" For Output As #1
               Print #1, Chr(27) + "C" + Chr(66)
               Print #1, Chr(18)
               'Print #1, Chr(27) + Chr(15)
               Do
                  If j = 0 Or j >= 60 Then
                     If j >= 60 Then
                        Print #1, Chr(12)
                        j = 0
                     End If
                     cabecalho
                  End If
                  If Not IsNull(tbrolpat!patrocinador) Then vtexconv = "": removeacentos (tbrolpat!patrocinador)
                  Print #1, Tab(3); IIf(Not IsNull(tbrolpat!dtemis), Format(tbrolpat!dtemis, "dd/mm/yyyy"), ""); Tab(14); IIf(Not IsNull(tbrolpat!dtvcto), Format(tbrolpat!dtvcto, "dd/mm/yyyy"), ""); Tab(25); IIf(Not IsNull(tbrolpat!Valor), Format(Format(tbrolpat!Valor, "#,##0.00"), "@@@@@@@@"), ""); Tab(34); IIf(IsNull(tbrolpat!dtemis), vtexconv, Format(tbrolpat!codcli, "###") + "-" + Trim(vtexconv)); Tab(70); IIf(Not IsNull(tbrolpat!codmovto), tbrolpat!codmovto, "")
                  j = j + 1
                  tbrolpat.MoveNext
               Loop Until tbrolpat.EOF
               Print #1, "------------------------------------------------------------------------------"
               Close #1
            Next
trataerro:
         End If
      End If
      tbrolpat.Close
      BancoSQL.Execute "drop table rolpat" + Trim(wnome)
   End If
End Sub

Private Sub mskdtini_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And IsDate(mskdtini) Then
      mskdtini = Format(mskdtini, "dd/mm/yyyy")
      mskdtfim.SetFocus
   End If
End Sub

Private Sub rptpendpat_FormulaCampo(ByVal Campo As String, Valor As Variant)
   Select Case Campo
      Case "dtemis"
         Valor = tbrolpat!dtemis
      Case "dtvcto"
         Valor = tbrolpat!dtvcto
      Case "valor"
         Valor = tbrolpat!Valor
      Case "patrocinador"
         If IsNull(tbrolpat!dtemis) Then
            Valor = Trim(tbrolpat!patrocinador)
         Else
            Valor = Format(tbrolpat!codcli, "###") + "-" + Trim(tbrolpat!patrocinador)
         End If
      Case "codmovto"
         If IsNull(tbrolpat!dtemis) Then
            Valor = tbrolpat!docmto
         Else
            Valor = tbrolpat!codmovto
         End If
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
   Print #1, "|   Relatorio de patrocinadores pendentes - Periodo: " + Format(mskdtini, "dd/mm/yyyy") + " a " + Format(mskdtfim, "dd/mm/yyyy"); Tab(78);
   j = j + 1
   Print #1, "|"; Tab(78); "|"
   j = j + 1
   Print #1, "| " + "Data: " + Format(Now, "dd/mm/yyyy"); Tab(60); "Hora: " + Format(Time, "hh:mm:ss"); Tab(78); "|"
   j = j + 1
   Print #1, "|"; Tab(78); "|"
   j = j + 1
             '123456789012345678901234567890123456789012345678901234567890123456789012345678"
   Print #1, "|   Dt emis  Dt vencto     Valor Patrocinador                      Cod movto |"
             '  99/99/9999 99/99/9999 9,999.99 xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx
   j = j + 1
   Print #1, "------------------------------------------------------------------------------"
   j = j + 1
End Sub

Private Sub fecharolpat()
   On Error GoTo sai
   tbrolpat.Close
sai:
End Sub

Private Sub fechaacrecb()
   On Error GoTo sai
   tbacrecb.Close
sai:
End Sub

Private Sub fechaempresa()
   On Error GoTo sai
   tbempresa.Close
sai:
End Sub

Private Sub fechaeventos()
   On Error GoTo sai
   tbeventos.Close
sai:
End Sub
