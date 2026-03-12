VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmlibcomis 
   ClientHeight    =   3915
   ClientLeft      =   2955
   ClientTop       =   2520
   ClientWidth     =   6585
   LinkTopic       =   "Form1"
   ScaleHeight     =   3915
   ScaleWidth      =   6585
   Begin MSMask.MaskEdBox mskdtlibera 
      Height          =   300
      Left            =   2655
      TabIndex        =   0
      Top             =   1935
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
      Left            =   2655
      TabIndex        =   2
      Top             =   1725
      Width           =   1530
   End
   Begin VB.Image Image1 
      Height          =   3900
      Left            =   0
      Picture         =   "frmlibcomis.frx":0000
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
      TabIndex        =   1
      Top             =   2430
      Width           =   120
   End
End
Attribute VB_Name = "frmlibcomis"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbcomissao As New ADODB.Recordset

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "LIBERA COMISSÃO DO(S) COBRADOR(ES)"
End Sub

Private Sub mskdtlibera_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And IsDate(mskdtlibera) Then
      mskdtlibera = Format(mskdtlibera, "dd/mm/yyyy")
      libera
   End If
End Sub

Private Sub libera()
   fechacomissao
   tbcomissao.Open "select alteracomisdtlib ('" & Format(mskdtlibera, "yyyy/mm/dd") & "')", BancoSQL
   Label1 = "FIM DO PROCESSO"
End Sub

Private Sub fechacomissao()
   On Error GoTo sai
   tbcomissao.Close
sai:
End Sub
