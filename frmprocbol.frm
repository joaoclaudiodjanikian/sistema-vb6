VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmprocbol 
   ClientHeight    =   3915
   ClientLeft      =   2835
   ClientTop       =   2820
   ClientWidth     =   6585
   LinkTopic       =   "Form1"
   ScaleHeight     =   3915
   ScaleWidth      =   6585
   Begin MSMask.MaskEdBox mskdtref 
      Height          =   300
      Left            =   2550
      TabIndex        =   0
      Top             =   1590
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
   Begin MSMask.MaskEdBox mskdtproc 
      Height          =   300
      Left            =   2550
      TabIndex        =   1
      Top             =   2265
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
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data referência"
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
      Left            =   2550
      TabIndex        =   3
      Top             =   1380
      Width           =   1335
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data processo"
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
      Left            =   2550
      TabIndex        =   2
      Top             =   2055
      Width           =   1245
   End
   Begin VB.Image Image1 
      Height          =   3930
      Left            =   0
      Picture         =   "frmprocbol.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   6570
   End
End
Attribute VB_Name = "frmprocbol"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbsocio As New ADODB.Recordset
Dim boleto, movimento, wcodmov As Double
Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "PROCESSA BOLETOS"
End Sub

Private Sub mskdtproc_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And IsDate(mskdtproc) Then
      mskdtproc = Format(mskdtproc, "dd/mm/yyyy")
      fechasocio
      tbsocio.Open "select * from pesqsoccatdif ('10', '" & Format(mskdtref, "yyyymm") & "', " _
                  & "'" & Format(mskdtproc, "yyyy/mm/dd") & "', '" & Format(mskdtref, "yyyy/mm/dd") & "')", BancoSQL
      mskdtref.Mask = "  /  /    "
      mskdtref.Mask = "##/##/####"
      mskdtproc.Mask = "  /  /    "
      mskdtproc.Mask = "##/##/####"
      On Error GoTo pula
      mskdtref.SetFocus
pula:
   End If
End Sub

Private Sub mskdtref_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And IsDate(mskdtref) Then
      mskdtref = Format(mskdtref, "dd/mm/yyyy")
      mskdtproc.SetFocus
   End If
End Sub

Private Sub fechasocio()
   On Error GoTo sai
   tbsocio.Close
sai:
End Sub
