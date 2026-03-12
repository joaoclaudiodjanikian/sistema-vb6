VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{D2618305-B2BB-11D2-925E-444553540000}#1.5#0"; "ReportX.ocx"
Begin VB.Form frmrsocinad 
   Caption         =   "RELATÓRIO DE ENTRADA DE SÓCIOS PENDENTES"
   ClientHeight    =   6960
   ClientLeft      =   1770
   ClientTop       =   2235
   ClientWidth     =   9585
   LinkTopic       =   "Form1"
   ScaleHeight     =   12.277
   ScaleMode       =   7  'Centimeter
   ScaleWidth      =   16.907
   Begin ReportX.ReportSection rptcabsocpend 
      Height          =   2025
      Left            =   6225
      Top             =   6780
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   3572
      Tipo            =   2
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Hora"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   7680
         TabIndex        =   15
         Top             =   1755
         Width           =   420
      End
      Begin VB.Label lblperiodo 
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
         Left            =   5550
         TabIndex        =   13
         Top             =   1095
         Width           =   120
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Data"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   6360
         TabIndex        =   8
         Top             =   1755
         Width           =   420
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nome do sócio"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   1215
         TabIndex        =   7
         Top             =   1755
         Width           =   1365
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Código"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   390
         TabIndex        =   6
         Top             =   1755
         Width           =   630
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
         Height          =   420
         Left            =   2235
         TabIndex        =   5
         Top             =   105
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
         Top             =   960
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
         Left            =   9420
         TabIndex        =   3
         Top             =   960
         Width           =   120
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Relatório de entrada de sócios pendentes"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   -15
         TabIndex        =   2
         Top             =   405
         Width           =   12195
      End
      Begin VB.Line Line1 
         BorderWidth     =   2
         X1              =   0
         X2              =   11900
         Y1              =   1995
         Y2              =   1995
      End
   End
   Begin ReportX.ReportSection rptdetsocpend 
      Height          =   255
      Left            =   6210
      Top             =   8790
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   450
      Begin ReportX.ReportField rptmes1 
         Height          =   210
         Left            =   6030
         TabIndex        =   10
         Top             =   30
         Width           =   1050
         _ExtentX        =   1852
         _ExtentY        =   370
         Campo           =   "dataent"
         Formato         =   "Short Date"
         Caption         =   ""
         TipoCampo       =   2
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField2 
         Height          =   210
         Left            =   1185
         TabIndex        =   11
         Top             =   30
         Width           =   4545
         _ExtentX        =   8017
         _ExtentY        =   370
         Campo           =   "nomesoc1"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField1 
         Height          =   210
         Left            =   375
         TabIndex        =   12
         Top             =   30
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   370
         Campo           =   "codsocinad"
         Formato         =   "#-####"
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField3 
         Height          =   210
         Left            =   7395
         TabIndex        =   14
         Top             =   30
         Width           =   1050
         _ExtentX        =   1852
         _ExtentY        =   370
         Campo           =   "horaent"
         Formato         =   "hh:mm:ss"
         Caption         =   ""
         TipoCampo       =   3
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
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
      TabIndex        =   9
      Top             =   4905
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
   Begin MSMask.MaskEdBox mskdtini 
      Height          =   360
      Left            =   3855
      TabIndex        =   0
      Top             =   2745
      Width           =   1635
      _ExtentX        =   2884
      _ExtentY        =   635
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
      Height          =   360
      Left            =   3855
      TabIndex        =   1
      Top             =   3615
      Width           =   1635
      _ExtentX        =   2884
      _ExtentY        =   635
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
      Caption         =   "Data 1"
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
      Left            =   3855
      TabIndex        =   17
      Top             =   2535
      Width           =   585
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data 2"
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
      Left            =   3855
      TabIndex        =   16
      Top             =   3405
      Width           =   585
   End
   Begin VB.Image Image1 
      Height          =   6900
      Left            =   0
      Picture         =   "frmrsocinad.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   9600
   End
End
Attribute VB_Name = "frmrsocinad"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbsocinad As New ADODB.Recordset
Dim tbsocios As New ADODB.Recordset

Private Sub mskdtini_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then If IsDate(mskdtini) Then mskdtfim.SetFocus
End Sub

Private Sub mskdtfim_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If IsDate(mskdtfim) Then
         fechasocinad
         tbsocinad.Open "select * from pesqsocinaddata ('" & Format(mskdtini, "yyyy/mm/dd") & "', '" & Format(mskdtfim, "yyyy/mm/dd") & "')", BancoSQL
         If Not tbsocinad.EOF Then
            Set rptrespend.Recordset = tbsocinad
            lbldata = Format(Now, "dd/mm/yyyy")
            lblhora = Format(Time, "hh:mm:ss")
            lblperiodo = Format(mskdtini, "dd/mm/yyyy") + " A " + Format(mskdtfim, "dd/mm/yyyy")
            rptrespend.Ativar
         End If
      End If
   End If
End Sub

Private Sub rptrespend_FormulaCampo(ByVal Campo As String, Valor As Variant)
   Select Case Campo
      Case "nomesoc1"
         If tbsocinad!coddepinad = 0 Then
            fechasocios
            tbsocios.Open "select * from pesqsoccod ('" & tbsocinad!codsocinad & "')", BancoSQL
            If Not tbsocios.EOF Then
               Valor = Trim(tbsocios!nome)
            End If
         Else
            fechasocios
            tbsocios.Open "select * from pesqdepcodseq ('" & tbsocinad!codsocinad & "', '" & tbsocinad!coddepinad & "')", BancoSQL
            If Not tbsocios.EOF Then
               Valor = Trim(tbsocios!nome)
            End If
         End If
   End Select
End Sub

Private Sub fechasocinad()
   On Error GoTo sai
   tbsocinad.Close
sai:
End Sub

Private Sub fechasocios()
   On Error GoTo sai
   tbsocios.Close
sai:
End Sub
