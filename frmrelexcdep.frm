VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{D2618305-B2BB-11D2-925E-444553540000}#1.5#0"; "ReportX.ocx"
Begin VB.Form frmrelexcdep 
   ClientHeight    =   6915
   ClientLeft      =   255
   ClientTop       =   1560
   ClientWidth     =   9600
   LinkTopic       =   "Form1"
   ScaleHeight     =   12.197
   ScaleMode       =   7  'Centimeter
   ScaleWidth      =   16.933
   Begin ReportX.ReportSection rptdetsocpend 
      Height          =   300
      Left            =   4740
      Top             =   4320
      Visible         =   0   'False
      Width           =   14040
      _ExtentX        =   24765
      _ExtentY        =   529
      Begin ReportX.ReportField ReportField2 
         Height          =   240
         Left            =   1800
         TabIndex        =   0
         Top             =   15
         Width           =   6060
         _ExtentX        =   10689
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
         Left            =   585
         TabIndex        =   1
         Top             =   15
         Width           =   1140
         _ExtentX        =   2011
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
      Begin ReportX.ReportField ReportField3 
         Height          =   240
         Left            =   9600
         TabIndex        =   2
         Top             =   15
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   423
         Campo           =   "idade"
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
         Left            =   8160
         TabIndex        =   3
         Top             =   15
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   423
         Campo           =   "dtnasc"
         Formato         =   "dd/mm/yyyy"
         Caption         =   ""
         TipoCampo       =   2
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
   Begin ReportX.ReportSection rptcabsocpend 
      Height          =   2025
      Left            =   4740
      Top             =   2310
      Visible         =   0   'False
      Width           =   13995
      _ExtentX        =   24686
      _ExtentY        =   3572
      Tipo            =   2
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Data nasc."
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
         Left            =   8250
         TabIndex        =   12
         Top             =   1710
         Width           =   1200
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
         Left            =   615
         TabIndex        =   11
         Top             =   1710
         Width           =   720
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
         TabIndex        =   9
         Top             =   195
         Width           =   11445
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
         TabIndex        =   8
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
         Left            =   9480
         TabIndex        =   7
         Top             =   870
         Width           =   120
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Relação de dependentes maior que 25 anos de idade - Data ref:"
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
         TabIndex        =   6
         Top             =   480
         Width           =   11445
      End
      Begin VB.Line Line1 
         BorderWidth     =   2
         X1              =   0
         X2              =   11450
         Y1              =   1995
         Y2              =   1995
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Dependente"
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
         Left            =   1815
         TabIndex        =   5
         Top             =   1710
         Width           =   1200
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Idade"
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
         Left            =   9615
         TabIndex        =   4
         Top             =   1725
         Width           =   600
      End
   End
   Begin ReportX.ReportMain rptdep25 
      Height          =   480
      Left            =   210
      TabIndex        =   10
      Top             =   4515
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
      TabIndex        =   13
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
      TabIndex        =   14
      Top             =   3135
      Width           =   1410
   End
   Begin VB.Image Image1 
      Height          =   6900
      Left            =   0
      Picture         =   "frmrelexcdep.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   9600
   End
End
Attribute VB_Name = "frmrelexcdep"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbdepend As New ADODB.Recordset

Private Sub mskdtref_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And IsDate(mskdtref) Then
      mskdtref = Format(mskdtref, "dd/mm/yyyy")
      fechadepend
      tbdepend.Open "select * from pesqdepmaior25 ('" & Format(mskdtref, "yyyy/mm/dd") & "')", BancoSQL
      If Not tbdepend.EOF Then
         Set rptdep25.Recordset = tbdepend
         lbldata = "Data: " + Format(Now, "dd/mm/yyyy")
         lblhora = "Hora: " + Format(Time, "hh:mm:ss")
         Label2 = Label2 + Format(mskdtref, "dd/mm/yyyy")
         rptdep25.Ativar
         Unload Me
      End If
   End If
End Sub

Private Sub rptdep25_FormulaCampo(ByVal Campo As String, Valor As Variant)
   Select Case Campo
      Case "codsoc"
         Valor = tbdepend!codsoc
      Case "nomesoc"
         Valor = Trim(tbdepend!nome)
      Case "dtnasc"
         Valor = tbdepend!dtnasc
      Case "idade"
         If Month(tbdepend!dtnasc) < Month(mskdtref) Then
            Valor = Year(mskdtref) - Year(tbdepend!dtnasc)
         ElseIf Month(tbdepend!dtnasc) = Month(mskdtref) And Day(tbdepend!dtnasc) <= Day(mskdtref) Then
            Valor = Year(mskdtref) - Year(tbdepend!dtnasc)
         Else
            Valor = Year(mskdtref) - Year(tbdepend!dtnasc) - 1
         End If
   End Select
End Sub

Private Sub rptdep25_ValidarRegistro(Invalido As Boolean, Cancelar As Boolean)
   If Year(mskdtref) - Year(tbdepend!dtnasc) - 1 < 25 Then
      If Month(tbdepend!dtnasc) > Month(mskdtref) Then
         Invalido = True
      ElseIf Month(tbdepend!dtnasc) = Month(mskdtref) And Day(tbdepend!dtnasc) > Day(mskdtref) Then
         Invalido = True
      End If
   End If
End Sub

Private Sub fechadepend()
   On Error GoTo sai
   tbdepend.Close
sai:
End Sub
