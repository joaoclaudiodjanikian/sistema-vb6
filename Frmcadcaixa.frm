VERSION 5.00
Object = "{0C8DE9F2-EAFC-44DF-A13F-B5A9B36ED780}#2.0#0"; "lvButton.ocx"
Begin VB.Form frmcadcaixa 
   Caption         =   "Cadastra usuário do caixa"
   ClientHeight    =   2295
   ClientLeft      =   1335
   ClientTop       =   3315
   ClientWidth     =   9675
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2295
   ScaleWidth      =   9675
   Begin lvButton.lvButtons_H cmdlimpa 
      Height          =   690
      Left            =   6690
      TabIndex        =   8
      Top             =   1335
      Width           =   1170
      _ExtentX        =   2064
      _ExtentY        =   1217
      Caption         =   "&Limpa dados da tela"
      CapAlign        =   2
      BackStyle       =   2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Verdana"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      cFore           =   0
      cFHover         =   0
      cBhover         =   8454143
      LockHover       =   3
      cGradient       =   0
      Mode            =   0
      Value           =   0   'False
      Image           =   "Frmcadcaixa.frx":0000
      ImgSize         =   24
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdfinal 
      Height          =   690
      Left            =   5475
      TabIndex        =   4
      Top             =   1335
      Width           =   1170
      _ExtentX        =   2064
      _ExtentY        =   1217
      Caption         =   "&Finaliza"
      CapAlign        =   2
      BackStyle       =   2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      cFore           =   0
      cFHover         =   0
      cBhover         =   8454143
      LockHover       =   3
      cGradient       =   0
      Mode            =   0
      Value           =   0   'False
      ImgAlign        =   1
      Image           =   "Frmcadcaixa.frx":3052
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdexclui 
      Height          =   690
      Left            =   4260
      TabIndex        =   5
      Top             =   1335
      Width           =   1170
      _ExtentX        =   2064
      _ExtentY        =   1217
      Caption         =   "&Exclui"
      CapAlign        =   2
      BackStyle       =   2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      cFore           =   0
      cFHover         =   0
      cBhover         =   8454143
      LockHover       =   3
      cGradient       =   0
      Mode            =   0
      Value           =   0   'False
      ImgAlign        =   1
      Image           =   "Frmcadcaixa.frx":33A4
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdaltera 
      Height          =   690
      Left            =   3045
      TabIndex        =   6
      Top             =   1335
      Width           =   1170
      _ExtentX        =   2064
      _ExtentY        =   1217
      Caption         =   "&Altera"
      CapAlign        =   2
      BackStyle       =   2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      cFore           =   0
      cFHover         =   0
      cBhover         =   8454143
      LockHover       =   3
      cGradient       =   0
      Mode            =   0
      Value           =   0   'False
      ImgAlign        =   1
      Image           =   "Frmcadcaixa.frx":63F6
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdcadastra 
      Height          =   690
      Left            =   1830
      TabIndex        =   7
      Top             =   1335
      Width           =   1170
      _ExtentX        =   2064
      _ExtentY        =   1217
      Caption         =   "&Cadastra"
      CapAlign        =   2
      BackStyle       =   2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      cFore           =   0
      cFHover         =   0
      cBhover         =   8454143
      LockHover       =   3
      cGradient       =   0
      Mode            =   0
      Value           =   0   'False
      Image           =   "Frmcadcaixa.frx":9448
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin VB.TextBox txtnome 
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
      Left            =   2790
      TabIndex        =   1
      Top             =   540
      Width           =   4890
   End
   Begin VB.TextBox txtsenha 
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
      IMEMode         =   3  'DISABLE
      Left            =   1305
      MaxLength       =   6
      PasswordChar    =   "*"
      TabIndex        =   0
      Top             =   540
      Width           =   1335
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Nome"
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
      Left            =   2790
      TabIndex        =   3
      Top             =   330
      Width           =   495
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Senha"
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
      Left            =   1305
      TabIndex        =   2
      Top             =   330
      Width           =   555
   End
   Begin VB.Image Image1 
      Height          =   2295
      Left            =   0
      Picture         =   "Frmcadcaixa.frx":C49A
      Stretch         =   -1  'True
      Top             =   0
      Width           =   9675
   End
End
Attribute VB_Name = "frmcadcaixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbcaixa As New ADODB.Recordset

Private Sub cmdaltera_Click()
   fechacaixa
   tbcaixa.Open "select alteracaixa ('" & wsenha & "', '" & txtnome & "', '')", BancoSQL
   txtsenha = ""
   txtnome = ""
   wsenha = ""
   cmdcadastra.Enabled = False
   cmdaltera.Enabled = False
   cmdexclui.Enabled = False
   txtsenha.SetFocus
End Sub

Private Sub cmdcadastra_Click()
   fechacaixa
   tbcaixa.Open "select insericaixa ('" & wsenha & "', '" & txtnome & "', '')", BancoSQL
   txtsenha = ""
   txtnome = ""
   wsenha = ""
   cmdcadastra.Enabled = False
   cmdaltera.Enabled = False
   cmdexclui.Enabled = False
   txtsenha.SetFocus
End Sub

Private Sub cmdexclui_Click()
   If MsgBox("Confirma a exclusão desta senha", vbYesNo, "Atenção") = vbYes Then
      fechacaixa
      tbcaixa.Open "delete from caixa where caixa = '" & wsenha & "'", BancoSQL
      txtsenha = ""
      txtnome = ""
      wsenha = ""
      cmdcadastra.Enabled = False
      cmdaltera.Enabled = False
      cmdexclui.Enabled = False
      txtsenha.SetFocus
   End If
End Sub

Private Sub cmdfinal_Click()
   Me.Hide
   Unload Me
End Sub

Private Sub cmdlimpa_Click()
   txtsenha = ""
   wsenha = ""
   txtnome = ""
   txtsenha.SetFocus
End Sub

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "CADASTRO DE USUÁRIOS DO SISTEMA"
End Sub

Private Sub txtsenha_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If txtsenha <> "" Then
         wsenha = EncryptINI$(txtsenha, "SamplePassword")
         fechacaixa
         tbcaixa.Open "select * from pesqcaixa ('" & wsenha & "')", BancoSQL
         If Not tbcaixa.EOF Then
            txtnome = tbcaixa!nome
            cmdcadastra.Enabled = False
            cmdaltera.Enabled = True
            cmdexclui.Enabled = True
         Else
            cmdcadastra.Enabled = True
            cmdaltera.Enabled = False
            cmdexclui.Enabled = False
         End If
         txtnome.SetFocus
      Else
         txtsenha.SetFocus
      End If
   End If
End Sub

Private Sub txtsenha_KeyPress(KeyAscii As Integer)
   If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 8 Then KeyAscii = 0
End Sub

Private Sub fechacaixa()
   On Error GoTo sai
   tbcaixa.Close
sai:
End Sub
