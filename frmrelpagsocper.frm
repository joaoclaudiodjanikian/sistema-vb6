VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{D2618305-B2BB-11D2-925E-444553540000}#1.5#0"; "ReportX.ocx"
Begin VB.Form frmrelpagsocper 
   Caption         =   "Pagamento de sócios - Por período"
   ClientHeight    =   6945
   ClientLeft      =   2505
   ClientTop       =   2175
   ClientWidth     =   9585
   LinkTopic       =   "Form1"
   ScaleHeight     =   12.25
   ScaleMode       =   7  'Centimeter
   ScaleWidth      =   16.907
   Begin ReportX.ReportSection rptrdppagsocper 
      Height          =   555
      Left            =   5895
      Top             =   7290
      Visible         =   0   'False
      Width           =   12000
      _ExtentX        =   21167
      _ExtentY        =   979
      Tipo            =   7
      Begin ReportX.ReportField ReportField5 
         Height          =   240
         Left            =   8865
         TabIndex        =   15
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
         Left            =   6540
         TabIndex        =   16
         Top             =   15
         Width           =   2280
      End
   End
   Begin ReportX.ReportSection rptdetpagsocper 
      Height          =   285
      Left            =   5115
      Top             =   6915
      Visible         =   0   'False
      Width           =   12000
      _ExtentX        =   21167
      _ExtentY        =   503
      Begin ReportX.ReportField ReportField2 
         Height          =   240
         Left            =   1395
         TabIndex        =   11
         Top             =   15
         Width           =   6060
         _ExtentX        =   10689
         _ExtentY        =   423
         Campo           =   "nome"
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
         TabIndex        =   12
         Top             =   15
         Width           =   960
         _ExtentX        =   1693
         _ExtentY        =   423
         Campo           =   "codsoc"
         Formato         =   "#-####"
         Caption         =   ""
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
         Left            =   7515
         TabIndex        =   13
         Top             =   15
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   423
         Campo           =   "dtpgto"
         Formato         =   "dd/mm/yyyy"
         Caption         =   ""
         TipoCampo       =   2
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
         Left            =   9045
         TabIndex        =   14
         Top             =   15
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   423
         Campo           =   "vlpgto"
         Formato         =   "Standard"
         Caption         =   ""
         TipoCampo       =   1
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
   End
   Begin ReportX.ReportSection rptcabpagsocper 
      Height          =   2520
      Left            =   10170
      Top             =   1935
      Visible         =   0   'False
      Width           =   12000
      _ExtentX        =   21167
      _ExtentY        =   4445
      Tipo            =   2
      Begin VB.Label Label4 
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
         Left            =   9735
         TabIndex        =   10
         Top             =   2295
         Width           =   600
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
         Left            =   1200
         TabIndex        =   9
         Top             =   2280
         Width           =   600
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Código"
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
         Left            =   390
         TabIndex        =   8
         Top             =   2280
         Width           =   720
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Data de pagto"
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
         Left            =   7395
         TabIndex        =   7
         Top             =   2280
         Width           =   1560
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
         Left            =   9900
         TabIndex        =   6
         Top             =   1155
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
         Left            =   405
         TabIndex        =   5
         Top             =   1155
         Width           =   120
      End
      Begin VB.Label Label2 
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
         TabIndex        =   4
         Top             =   390
         Width           =   12195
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
         Left            =   2175
         TabIndex        =   3
         Top             =   105
         Width           =   7785
      End
   End
   Begin ReportX.ReportMain rptpagsocper 
      Height          =   480
      Left            =   345
      TabIndex        =   2
      Top             =   7410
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
      TabIndex        =   18
      Top             =   3405
      Width           =   585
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
   Begin VB.Image Image1 
      Height          =   6900
      Left            =   0
      Picture         =   "frmrelpagsocper.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   9600
   End
End
Attribute VB_Name = "frmrelpagsocper"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbsocio As New ADODB.Recordset
Dim tbarqmov As New ADODB.Recordset
Dim tbmenscarn_soma As New ADODB.Recordset
Dim wsoma As Double

Private Sub mskdtfim_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If IsDate(mskdtfim) Then
         fechaarqmov
         tbarqmov.Open "select * from pesqarqmovdtpgtipo ('" & Format(mskdtini, "yyyy/mm/dd") & "', '" & Format(mskdtfim, "yyyy/mm/dd") & "' )", BancoSQL
         If Not tbarqmov.EOF Then
            Set rptpagsocper.Recordset = tbarqmov
            Label2 = "Relatório de pagamento de associado - Período: " + _
                     Format(mskdtini, "dd/mm/yyyy") + " a " + Format(mskdtfim, "dd/mm/yyyy")
            lbldata = Format(Now, "dd/mm/yyyy")
            lblhora = Format(Time, "hh:mm:ss")
            rptpagsocper.Ativar
         End If
      End If
   End If
End Sub

Private Sub mskdtini_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If IsDate(mskdtini) Then mskdtfim.SetFocus
   End If
End Sub

Private Sub rptpagsocper_FormulaCampo(ByVal Campo As String, Valor As Variant)
   Select Case Campo
      Case "total"
         Valor = wsoma
      Case "nome"
         fechasocio
         tbsocio.Open "select * from pesqsoccod ('" & tbarqmov!codsoc & "')", BancoSQL
         If Not tbsocio.EOF Then Valor = Trim(tbsocio!nome)
         wsoma = wsoma + tbarqmov!vlpgto
   End Select
End Sub

Private Sub rptpagsocper_IniciarRelatorio(ByVal Impressora As Boolean, Cancelar As Boolean)
   wsoma = 0
End Sub

Private Sub fechaarqmov()
   On Error GoTo sai
   tbarqmov.Close
sai:
End Sub

Private Sub fechasocio()
   On Error GoTo sai
   tbsocio.Close
sai:
End Sub
