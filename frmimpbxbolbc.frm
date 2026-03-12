VERSION 5.00
Object = "{D2618305-B2BB-11D2-925E-444553540000}#1.5#0"; "ReportX.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmimpbxbolbc 
   ClientHeight    =   3915
   ClientLeft      =   3195
   ClientTop       =   2955
   ClientWidth     =   6270
   LinkTopic       =   "Form1"
   ScaleHeight     =   6.906
   ScaleMode       =   7  'Centimeter
   ScaleWidth      =   11.06
   Begin VB.TextBox txtaviso 
      Appearance      =   0  'Flat
      BackColor       =   &H00F9F9F9&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00A05E03&
      Height          =   300
      Left            =   2400
      MaxLength       =   40
      TabIndex        =   12
      Top             =   1830
      Width           =   1530
   End
   Begin ReportX.ReportSection rptdetsocpend 
      Height          =   330
      Left            =   2625
      Top             =   7230
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   582
      Begin ReportX.ReportField ReportField4 
         Height          =   240
         Left            =   9780
         TabIndex        =   11
         Top             =   30
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   423
         Campo           =   "valor"
         Formato         =   "currency"
         Caption         =   ""
         TipoCampo       =   1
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
      Begin ReportX.ReportField ReportField3 
         Height          =   240
         Left            =   8340
         TabIndex        =   9
         Top             =   30
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   423
         Campo           =   "dtpgto"
         Formato         =   "dd/mm/yyyy"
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
      Begin ReportX.ReportField ReportField2 
         Height          =   240
         Left            =   1485
         TabIndex        =   0
         Top             =   30
         Width           =   4830
         _ExtentX        =   8520
         _ExtentY        =   423
         Campo           =   "nomesoc"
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
         Left            =   405
         TabIndex        =   1
         Top             =   30
         Width           =   1020
         _ExtentX        =   1799
         _ExtentY        =   423
         Campo           =   "codsoc"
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
      Begin ReportX.ReportField ReportField6 
         Height          =   240
         Left            =   6390
         TabIndex        =   17
         Top             =   30
         Width           =   1845
         _ExtentX        =   3254
         _ExtentY        =   423
         Campo           =   "boleto"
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
   Begin ReportX.ReportSection rptcabsocpend 
      Height          =   2565
      Left            =   2625
      Top             =   4650
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   4524
      Tipo            =   2
      Begin VB.Label Label7 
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
         Left            =   6450
         TabIndex        =   16
         Top             =   2295
         Width           =   720
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor"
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
         Left            =   10635
         TabIndex        =   10
         Top             =   2295
         Width           =   600
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Dt pgto"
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
         Left            =   8520
         TabIndex        =   8
         Top             =   2295
         Width           =   855
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sócio"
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
         Left            =   405
         TabIndex        =   7
         Top             =   2295
         Width           =   600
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
         TabIndex        =   5
         Top             =   435
         Width           =   7785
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
         Left            =   9465
         TabIndex        =   3
         Top             =   870
         Width           =   120
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Relatório de baixas pelo banco - Aviso:"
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
         Left            =   345
         TabIndex        =   2
         Top             =   720
         Width           =   11040
      End
      Begin VB.Line Line1 
         BorderWidth     =   2
         X1              =   0
         X2              =   11370
         Y1              =   2535
         Y2              =   2535
      End
   End
   Begin MSComDlg.CommonDialog comdial 
      Left            =   1140
      Top             =   4995
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin ReportX.ReportMain rptrespend 
      Height          =   480
      Left            =   240
      TabIndex        =   6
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
      Registrado      =   0   'False
   End
   Begin ReportX.ReportSection rptrdppagsocper 
      Height          =   555
      Left            =   2625
      Top             =   7560
      Visible         =   0   'False
      Width           =   12495
      _ExtentX        =   22040
      _ExtentY        =   979
      Tipo            =   7
      Begin ReportX.ReportField ReportField5 
         Height          =   240
         Left            =   9585
         TabIndex        =   14
         Top             =   0
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   423
         Campo           =   "total"
         Formato         =   "Standard"
         Caption         =   ""
         TipoCampo       =   1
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
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total do movimento:"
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
         Left            =   7065
         TabIndex        =   15
         Top             =   15
         Width           =   2280
      End
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Aviso"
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
      Left            =   2400
      TabIndex        =   13
      Top             =   1620
      Width           =   480
   End
   Begin VB.Image Image1 
      Height          =   3900
      Left            =   0
      Picture         =   "frmimpbxbolbc.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   6255
   End
End
Attribute VB_Name = "frmimpbxbolbc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbarqmov As New ADODB.Recordset
Dim tbsocio As New ADODB.Recordset
Dim tbtab1 As New ADODB.Recordset
Dim wcodsoc, wtotal, wqt As Double
Dim j

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "RELATÓRIO DE BAIXAS PELO BANCO"
End Sub

Private Sub rptrespend_IniciarRelatorio(ByVal Impressora As Boolean, Cancelar As Boolean)
   wtotal = 0
End Sub

Private Sub txtaviso_KeyDown(KeyCode As Integer, Shift As Integer)
   Dim pgi, pgf, nrocp, i
   If KeyCode = vbKeyReturn Then
      fechaarqmov
      tbarqmov.Open "select * from pesqarqmovaviso ('" & txtaviso & "')", BancoSQL
      If Not tbarqmov.EOF Then
         If MsgBox("Imprime em jato de tinta", vbQuestion + vbYesNo, "Impressão") = vbYes Then
            Set rptrespend.Recordset = tbarqmov
            lbldata = "Data: " + Format(Now, "dd/mm/yyyy")
            lblhora = "Hora: " + Format(Time, "hh:mm:ss")
            Label2 = Label2 + txtaviso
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
               tbarqmov.MoveFirst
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
                  fechasocio
                  tbsocio.Open "select * from pesqsoccod ('" & tbarqmov!codsoc & "')", BancoSQL
                  vtexconv = "": removeacentos (Trim(tbsocio!nome))
                  '12345678901234567890123456789012345678901234567890123456789012345678901234567890
                  '  9-9999 xxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxxx   99/99/9999      9.999,99
                  Print #1, Tab(3); Format(tbsocio!codsoc, "#-####") + " " + vtexconv; Tab(53); Format(tbarqmov!dtpgto, "dd/mm/yyyy"); Tab(69); Format(tbarqmov!vlpgto, "#,##0.00")
                  j = j + 1
                  tbarqmov.MoveNext
               Loop Until tbarqmov.EOF
               Print #1, "------------------------------------------------------------------------------"
               Close #1
            Next
trataerro:
         End If
      End If
   End If
End Sub

Private Sub rptrespend_FormulaCampo(ByVal Campo As String, Valor As Variant)
   Select Case Campo
      Case "codsoc"
         Valor = tbarqmov!codsoc
      Case "nomesoc"
         fechasocio
         tbsocio.Open "select * from pesqsoccod ('" & tbarqmov!codsoc & "')", BancoSQL
         If Not tbsocio.EOF Then Valor = Trim(tbsocio!nome)
      Case "boleto"
         fechatab1
         tbtab1.Open "select * from menscarn where codsoc = '" & tbarqmov!codsoc & "' and to_char(dtpgto, 'dd/mm/yyyy') = '" & Format(tbarqmov!dtpgto, "dd/mm/yyyy") & "'", BancoSQL
         'tbtab1.Open "select * from pesqmenscarncm ('" & tbarqmov!codmov & "')", BancoSQL
         If Not tbtab1.EOF Then
            Valor = tbtab1!boleto
         Else
            fechatab1
            tbtab1.Open "select * from menstitu where codsoc = '" & tbarqmov!codsoc & "' and to_char(dtpgto, 'dd/mm/yyyy') = '" & Format(tbarqmov!dtpgto, "dd/mm/yyyy") & "'", BancoSQL
'            tbtab1.Open "select * from pesqmenstitcdm ('" & tbarqmov!codmov & "')", BancoSQL
            If Not tbtab1.EOF Then
               Valor = tbtab1!boleto
            Else
               fechatab1
'               tbtab1.Open "select * from menstitu where codsoc = '" & tbarqmov!codsoc & "' and to_char(dtpgto, 'dd/mm/yyyy') = '" & Format(tbarqmov!dtpgto, "dd/mm/yyyy") & "'", bdgerencial
               tbtab1.Open "select * from pesqacrecbcodmov ('" & tbarqmov!codmov & "')", BancoSQL
               If Not tbtab1.EOF Then
                  Valor = tbtab1!docmto
               Else
                  Valor = ""
               End If
            End If
         End If
      Case "dtpgto"
         Valor = tbarqmov!dtpgto
      Case "valor"
         Valor = tbarqmov!vlpgto
         wtotal = wtotal + tbarqmov!vlpgto
      Case "total"
         Valor = wtotal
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
   Print #1, "|               Relatorio de baixas pelo banco - Aviso: " + txtaviso; Tab(78); "|"
   j = j + 1
   Print #1, "|"; Tab(78); "|"
   j = j + 1
   Print #1, "| " + "Data: " + Format(Now, "dd/mm/yyyy"); Tab(60); "Hora: " + Format(Time, "hh:mm:ss"); Tab(78); "|"
   j = j + 1
   Print #1, "|"; Tab(78); "|"
   j = j + 1
   Print #1, "| Socio                                             Data pagto         Valor |"
   j = j + 1
   Print #1, "------------------------------------------------------------------------------"
   j = j + 1
End Sub

Private Sub fechasocio()
   On Error GoTo sai
   tbsocio.Close
sai:
End Sub

Private Sub fechaarqmov()
   On Error GoTo sai
   tbarqmov.Close
sai:
End Sub

Private Sub fechatab1()
   On Error GoTo sai
   tbtab1.Close
sai:
End Sub
