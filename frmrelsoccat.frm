VERSION 5.00
Object = "{D2618305-B2BB-11D2-925E-444553540000}#1.5#0"; "ReportX.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmrelsoccat 
   ClientHeight    =   6930
   ClientLeft      =   4395
   ClientTop       =   2115
   ClientWidth     =   9585
   LinkTopic       =   "Form1"
   ScaleHeight     =   12.224
   ScaleMode       =   7  'Centimeter
   ScaleWidth      =   16.907
   Begin VB.ComboBox cmbcondpag 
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
      Height          =   315
      ItemData        =   "frmrelsoccat.frx":0000
      Left            =   3900
      List            =   "frmrelsoccat.frx":000D
      TabIndex        =   11
      Top             =   3195
      Width           =   1755
   End
   Begin ReportX.ReportSection rptcabsocpend 
      Height          =   2670
      Left            =   3375
      Top             =   7200
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   4710
      Tipo            =   2
      Begin VB.Label lblcat 
         Alignment       =   2  'Center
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
         Height          =   255
         Left            =   0
         TabIndex        =   13
         Top             =   615
         Width           =   11895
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
         TabIndex        =   5
         Top             =   75
         Width           =   11900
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
         Top             =   1515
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
         Left            =   9210
         TabIndex        =   3
         Top             =   1515
         Width           =   120
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Relatório de sócios por categoria"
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
         TabIndex        =   2
         Top             =   360
         Width           =   11900
      End
      Begin VB.Line Line1 
         BorderWidth     =   2
         X1              =   0
         X2              =   11900
         Y1              =   2640
         Y2              =   2640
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
         TabIndex        =   1
         Top             =   2355
         Width           =   1920
      End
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
         TabIndex        =   0
         Top             =   2370
         Width           =   1680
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
      Left            =   3390
      Top             =   9870
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   582
      Begin ReportX.ReportField ReportField2 
         Height          =   240
         Left            =   1470
         TabIndex        =   6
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
         Left            =   585
         TabIndex        =   7
         Top             =   30
         Width           =   840
         _ExtentX        =   1482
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
         Left            =   7290
         TabIndex        =   8
         Top             =   30
         Width           =   4560
         _ExtentX        =   8043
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
         Left            =   6345
         TabIndex        =   9
         Top             =   30
         Width           =   885
         _ExtentX        =   1561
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
      TabIndex        =   10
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
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Categoria pgto"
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
      Top             =   2985
      Width           =   1260
   End
   Begin VB.Image Image1 
      Height          =   6900
      Left            =   0
      Picture         =   "frmrelsoccat.frx":002F
      Stretch         =   -1  'True
      Top             =   0
      Width           =   9600
   End
End
Attribute VB_Name = "frmrelsoccat"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbsocion As New ADODB.Recordset
Dim tbsocioc As New ADODB.Recordset
Dim wcodsoc, wtotal, wqt As Double
Dim j, wcategoria
Dim wnome, mudou As String * 1

Private Sub cmbcondpag_KeyDown(KeyCode As Integer, Shift As Integer)
   Dim pgi, pgf, nrocp, i, wnomesoc
   If KeyCode = vbKeyReturn Then
      If cmbcondpag = "Integral" Then
         wcategoria = "01"
      ElseIf cmbcondpag = "Isento" Then
         wcategoria = "10"
      ElseIf cmbcondpag = "50% isento" Then
         wcategoria = "15"
      End If
      fechasocion
      tbsocion.Open "select * from pesqsoc15n ('" & wcategoria & "')", BancoSQL
      fechasocioc
      tbsocioc.Open "select * from pesqsoc15c ('" & wcategoria & "')", BancoSQL
      If Not tbsocion.EOF Then
         If MsgBox("Imprime em jato de tinta", vbQuestion + vbYesNo, "Impressão") = vbYes Then
            Set rptrespend.Recordset = tbsocion
            lblcat = "Categoria: " + cmbcondpag
            lbldata = "Data: " + Format(Now, "dd/mm/yyyy")
            lblhora = "Hora: " + Format(Time, "hh:mm:ss")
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
               tbsocioc.MoveFirst
               tbsocion.MoveFirst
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
                  vtexconv = "": removeacentos (tbsocioc!nome)
                  vtexconv1 = "": removeacentos1 (tbsocion!nome)
                  Print #1, Format(tbsocioc!codsoc, "#-####") + " " + Mid(vtexconv, 1, 30); Tab(41); Format(tbsocion!codsoc, "#-####") + " " + Mid(vtexconv1, 1, 30)
                  j = j + 1
                  tbsocion.MoveNext
                  tbsocioc.MoveNext
               Loop Until tbsocion.EOF
               Print #1, "------------------------------------------------------------------------------"
               Close #1
            Next
         End If
      End If
trataerro:
   End If
End Sub

Private Sub rptrespend_FormulaCampo(ByVal Campo As String, Valor As Variant)
   Select Case Campo
      Case "codsoc1"
         If Not tbsocioc.EOF Then Valor = tbsocioc!codsoc
      Case "nomesoc1"
         If Not tbsocioc.EOF Then Valor = tbsocioc!nome
         If Not tbsocioc.EOF Then tbsocioc.MoveNext
      Case "codsoc2"
         Valor = tbsocion!codsoc
      Case "nomesoc2"
         Valor = tbsocion!nome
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
   Print #1, "|               Relatorio de socios por categoria"; Tab(78); "|"
   j = j + 1
   Print #1, "|               categoria: " + cmbcondpag; Tab(78); "|"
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

Private Sub fechasocion()
   On Error GoTo sai
   tbsocion.Close
sai:
End Sub
Private Sub fechasocioc()
   On Error GoTo sai
   tbsocioc.Close
sai:
End Sub

