VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Begin VB.Form frmmuraldeaviso 
   Caption         =   "MURAL DE AVISO"
   ClientHeight    =   7500
   ClientLeft      =   480
   ClientTop       =   1935
   ClientWidth     =   6585
   LinkTopic       =   "Form1"
   ScaleHeight     =   0
   ScaleWidth      =   0
   WindowState     =   2  'Maximized
   Begin VB.CommandButton cmdlimpar 
      Caption         =   "LIMPAR"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   150
      TabIndex        =   4
      Top             =   2610
      Width           =   1545
   End
   Begin VB.CommandButton cmdsalvar 
      Caption         =   "SALVAR"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   150
      TabIndex        =   3
      Top             =   1875
      Width           =   1545
   End
   Begin RichTextLib.RichTextBox rtbmuraldeaviso 
      Height          =   10860
      Left            =   1920
      TabIndex        =   1
      Top             =   90
      Width           =   18180
      _ExtentX        =   32068
      _ExtentY        =   19156
      _Version        =   393217
      ScrollBars      =   2
      DisableNoScroll =   -1  'True
      Appearance      =   0
      TextRTF         =   $"frmmuraldeaviso.frx":0000
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Courier New"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSMask.MaskEdBox mskdatamural 
      Height          =   390
      Left            =   150
      TabIndex        =   0
      Top             =   420
      Width           =   1530
      _ExtentX        =   2699
      _ExtentY        =   688
      _Version        =   393216
      Appearance      =   0
      MaxLength       =   10
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Mask            =   "##/##/####"
      PromptChar      =   " "
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      BackStyle       =   0  'Transparent
      Caption         =   "DATA"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   255
      Left            =   345
      TabIndex        =   2
      Top             =   180
      Width           =   675
   End
End
Attribute VB_Name = "frmmuraldeaviso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbmuralaviso As New ADODB.Recordset

Private Sub cmdlimpar_Click()
   mskdatamural.Mask = "  /  /    "
   mskdatamural.Mask = "##/##/####"
   rtbmuraldeaviso = ""
   mskdatamural.SetFocus
End Sub

Private Sub cmdsalvar_Click()
   fechamuralaviso
   tbmuralaviso.Open "select * from muraldeaviso where cast(dataavis as date) = cast('" & Format(mskdatamural, "yyyy/mm/dd") & "' as date)", BancoSQL
   If tbmuralaviso.EOF Then
      BancoSQL.Execute "insert into muraldeaviso (dataavis, muraldeaviso) values (cast('" & Format(mskdatamural, "yyyy/mm/dd") & "' as date), '" & rtbmuraldeaviso.Text & "')"
   Else
      BancoSQL.Execute "update muraldeaviso set muraldeaviso = '" & rtbmuraldeaviso & "' where cast(dataavis as date) = cast('" & Format(mskdatamural, "yyyy/mm/dd") & "' as date)"
   End If
End Sub

Private Sub mskdatamural_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If IsDate(mskdatamural) Or mskdatamural = "  /  /    " Then
         mskdatamural = Format(mskdatamural, "dd/mm/yyyy")
         fechamuralaviso
         tbmuralaviso.Open "select * from muraldeaviso where cast(dataavis as date) = cast('" & Format(mskdatamural, "yyyy/mm/dd") & "' as date)", BancoSQL
         If Not tbmuralaviso.EOF Then
            rtbmuraldeaviso.Text = tbmuralaviso!muraldeaviso
         End If
         rtbmuraldeaviso.SetFocus
      End If
   End If
End Sub

Private Sub fechamuralaviso()
   On Error GoTo sai
   tbmuralaviso.Close
sai:
End Sub

