VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{D2618305-B2BB-11D2-925E-444553540000}#1.5#0"; "ReportX.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmrelsocvot 
   ClientHeight    =   6945
   ClientLeft      =   630
   ClientTop       =   1980
   ClientWidth     =   9600
   LinkTopic       =   "Form1"
   ScaleHeight     =   12.25
   ScaleMode       =   7  'Centimeter
   ScaleWidth      =   16.933
   Begin ReportX.ReportSection rptcabsocpend 
      Height          =   2025
      Left            =   7230
      Top             =   5640
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   3572
      Tipo            =   2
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
         TabIndex        =   6
         Top             =   150
         Width           =   11895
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
         TabIndex        =   5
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
         Left            =   9345
         TabIndex        =   4
         Top             =   870
         Width           =   120
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Relatório de sócios - Data ref:"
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
         TabIndex        =   3
         Top             =   435
         Width           =   11895
      End
      Begin VB.Line Line1 
         BorderWidth     =   2
         X1              =   0
         X2              =   11900
         Y1              =   1995
         Y2              =   1995
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "NOME ASSOCIADO"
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
         TabIndex        =   2
         Top             =   1710
         Width           =   1680
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "ASSINATURA"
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
         Left            =   7680
         TabIndex        =   1
         Top             =   1725
         Width           =   1200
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
      Left            =   7230
      Top             =   7650
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   582
      Begin ReportX.ReportField ReportField3 
         Height          =   240
         Left            =   10140
         TabIndex        =   10
         Top             =   30
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   423
         Campo           =   "sit"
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
      Begin ReportX.ReportField ReportField2 
         Height          =   240
         Left            =   1365
         TabIndex        =   7
         Top             =   30
         Width           =   4800
         _ExtentX        =   8467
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
         Left            =   480
         TabIndex        =   8
         Top             =   30
         Width           =   810
         _ExtentX        =   1429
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
      Begin VB.Line Line2 
         X1              =   6630
         X2              =   10020
         Y1              =   270
         Y2              =   270
      End
   End
   Begin ReportX.ReportMain rptrespend 
      Height          =   480
      Left            =   255
      TabIndex        =   9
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
      UserPapelAtual  =   0   'False
      Registrado      =   0   'False
   End
   Begin MSMask.MaskEdBox mskdtref 
      Height          =   300
      Left            =   3885
      TabIndex        =   0
      Top             =   3345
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
      Left            =   3885
      TabIndex        =   11
      Top             =   3135
      Width           =   1410
   End
   Begin VB.Image Image1 
      Height          =   6900
      Left            =   0
      Picture         =   "frmrelsocvot.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   9600
   End
End
Attribute VB_Name = "frmrelsocvot"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbmenscarn As New ADODB.Recordset
Dim tbmenstit As New ADODB.Recordset
Dim tbdivida As New ADODB.Recordset
Dim tbsocio As New ADODB.Recordset
Dim j As Integer

Private Sub mskdtref_KeyDown(KeyCode As Integer, Shift As Integer)
   Dim pgi, pgf, nrocp, i
   If KeyCode = vbKeyReturn And IsDate(mskdtref) Then
      mskdtref = Format(mskdtref, "dd/mm/yyyy")
      fechasocio
      tbsocio.Open "select * from pesqsoctitular ()", BancoSQL
      If Not tbsocio.EOF Then
         tbsocio.MoveFirst
         If MsgBox("Imprime em jato de tinta", vbQuestion + vbYesNo, "Impressão") = vbYes Then
            Set rptrespend.Recordset = tbsocio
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
               tbsocio.MoveFirst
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
                  vtexconv = "": removeacentos (tbsocio!nome)
                  fechamenscarn
                  tbmenscarn.Open "select * from pesqmenscarncddtvmen ('" & tbsocio!codsoc & "', '" & Format(mskdtref, "yyyymmdd") & "')", BancoSQL
                  fechamenstit
                  tbmenstit.Open "select * from pesqmenstitcoddtvmmem ('" & tbsocio!codsoc & "', '" & Format(mskdtref, "yyyymmdd") & "')", BancoSQL
                  fechadivida
                  tbdivida.Open "select * from pesqdivcddtvmem ('" & tbsocio!codsoc & "', '" & Format(mskdtref, "yyyymmdd") & "')", BancoSQL
                  Print #1, Format(tbsocio!codsoc, "#-####") + " " + Mid(vtexconv, 1, 30); Tab(38); "_______________________" + " " + IIf(Not tbmenscarn.EOF Or Not tbmenstit.EOF Or Not tbdivida.EOF, "Em_atraso", "Em_dia")
                  j = j + 1
                  If j = 0 Or j >= 60 Then
                     If j >= 60 Then
                        Print #1, Chr(12)
                        j = 0
                     End If
                     cabecalho
                  End If
                  Print #1,
                  j = j + 1
                  tbsocio.MoveNext
               Loop Until tbsocio.EOF
               Print #1, "------------------------------------------------------------------------------"
               Close #1
            Next
         End If
trataerro:
      End If
   End If
End Sub

Private Sub rptrespend_FormulaCampo(ByVal Campo As String, Valor As Variant)
   Select Case Campo
      Case "codsoc1"
         Valor = tbsocio!codsoc
      Case "nomesoc1"
         Valor = tbsocio!nome
      Case "sit"
         fechamenscarn
         tbmenscarn.Open "select * from pesqmenscarncddtvmen ('" & tbsocio!codsoc & "', '" & Format(mskdtref, "yyyymmdd") & "')", BancoSQL
         fechamenstit
         tbmenstit.Open "select * from pesqmenstitcoddtvmmem ('" & tbsocio!codsoc & "', '" & Format(mskdtref, "yyyymmdd") & "')", BancoSQL
         fechadivida
         tbdivida.Open "select * from pesqdivcddtvmem ('" & tbsocio!codsoc & "', '" & Format(mskdtref, "yyyymmdd") & "')", BancoSQL
         If Not tbmenscarn.EOF Or Not tbmenstit.EOF Or Not tbdivida.EOF Then
            Valor = "Em_atraso"
         Else
            Valor = "Em_dia"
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
   Print #1, "|               Relatorio de socios - Data ref: " + Format(mskdtref, "dd/mm/yyyy"); Tab(78); "|"
   j = j + 1
   Print #1, "|"; Tab(78); "|"
   j = j + 1
   Print #1, "| " + "Data: " + Format(Now, "dd/mm/yyyy"); Tab(60); "Hora: " + Format(Time, "hh:mm:ss"); Tab(78); "|"
   j = j + 1
   Print #1, "|"; Tab(78); "|"
   j = j + 1
   Print #1, "|           NOME ASSOCIADO                ASSINATURA                         |"
   j = j + 1
   Print #1, "------------------------------------------------------------------------------"
   j = j + 1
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

