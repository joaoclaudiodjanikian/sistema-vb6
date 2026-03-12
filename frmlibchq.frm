VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmlibchq 
   ClientHeight    =   3915
   ClientLeft      =   2850
   ClientTop       =   2835
   ClientWidth     =   6585
   LinkTopic       =   "Form1"
   ScaleHeight     =   3915
   ScaleWidth      =   6585
   Begin MSMask.MaskEdBox mskdtlibera 
      Height          =   300
      Left            =   2475
      TabIndex        =   0
      Top             =   930
      Width           =   1530
      _ExtentX        =   2699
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
   Begin MSMask.MaskEdBox mskdtini 
      Height          =   300
      Left            =   2475
      TabIndex        =   1
      Top             =   1650
      Width           =   1530
      _ExtentX        =   2699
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
      Left            =   2475
      TabIndex        =   2
      Top             =   2340
      Width           =   1530
      _ExtentX        =   2699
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
   Begin VB.Label Label3 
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
      Left            =   2475
      TabIndex        =   6
      Top             =   2130
      Width           =   840
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data inicial"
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
      Left            =   2475
      TabIndex        =   5
      Top             =   1440
      Width           =   975
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data da liberação"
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
      Left            =   2475
      TabIndex        =   4
      Top             =   720
      Width           =   1530
   End
   Begin VB.Image Image1 
      Height          =   3855
      Left            =   0
      Picture         =   "frmlibchq.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   6630
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   14.25
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   405
      Left            =   420
      TabIndex        =   3
      Top             =   2430
      Width           =   120
   End
End
Attribute VB_Name = "frmlibchq"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbcheques As New ADODB.Recordset

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "LIBERA CHEQUES"
End Sub

Private Sub mskdtfim_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And IsDate(mskdtfim) Then
      mskdtfim = Format(mskdtfim, "dd/mm/yyyy")
      libera
   End If
End Sub

Private Sub mskdtini_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And IsDate(mskdtini) Then
      mskdtini = Format(mskdtini, "dd/mm/yyyy")
      mskdtfim.SetFocus
   End If
End Sub

Private Sub mskdtlibera_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And IsDate(mskdtlibera) Then
      mskdtlibera = Format(mskdtlibera, "dd/mm/yyyy")
      mskdtini.SetFocus
   End If
End Sub

Private Sub libera()
   fechacheques
   tbcheques.Open "select alteradtbxchq ('" & Format(mskdtlibera, "yyyy/mm/dd") & "', " _
   & "'" & Format(mskdtini, "yyyy/mm/dd") & "', '" & Format(mskdtfim, "yyyy/mm/dd") & "')", BancoSQL
End Sub

Private Sub fechacheques()
   On Error GoTo sai
   tbcheques.Close
sai:
End Sub
