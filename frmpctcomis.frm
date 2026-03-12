VERSION 5.00
Object = "{0C8DE9F2-EAFC-44DF-A13F-B5A9B36ED780}#2.0#0"; "lvButton.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmpctcomis 
   ClientHeight    =   4920
   ClientLeft      =   2415
   ClientTop       =   2205
   ClientWidth     =   7770
   LinkTopic       =   "Form1"
   ScaleHeight     =   4920
   ScaleWidth      =   7770
   Begin lvButton.lvButtons_H cmdlimpa 
      Height          =   690
      Left            =   5565
      TabIndex        =   2
      Top             =   3495
      Width           =   1080
      _ExtentX        =   1905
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
      Image           =   "frmpctcomis.frx":0000
      ImgSize         =   24
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdfim 
      Height          =   690
      Left            =   4455
      TabIndex        =   3
      Top             =   3495
      Width           =   1080
      _ExtentX        =   1905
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
      Image           =   "frmpctcomis.frx":3052
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdexc 
      Height          =   690
      Left            =   3345
      TabIndex        =   4
      Top             =   3495
      Width           =   1080
      _ExtentX        =   1905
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
      Image           =   "frmpctcomis.frx":33A4
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdalt 
      Height          =   690
      Left            =   2235
      TabIndex        =   5
      Top             =   3495
      Width           =   1080
      _ExtentX        =   1905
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
      Image           =   "frmpctcomis.frx":63F6
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdcad 
      Height          =   690
      Left            =   1125
      TabIndex        =   6
      Top             =   3495
      Width           =   1080
      _ExtentX        =   1905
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
      Image           =   "frmpctcomis.frx":9448
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin MSMask.MaskEdBox msk1comis 
      Height          =   300
      Left            =   2175
      TabIndex        =   0
      Top             =   1215
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   529
      _Version        =   393216
      Appearance      =   0
      BackColor       =   16382457
      ForeColor       =   10509827
      MaxLength       =   6
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "##0.00"
      PromptChar      =   " "
   End
   Begin MSMask.MaskEdBox msk2comis 
      Height          =   300
      Left            =   3945
      TabIndex        =   1
      Top             =   1215
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   529
      _Version        =   393216
      Appearance      =   0
      BackColor       =   16382457
      ForeColor       =   10509827
      MaxLength       =   6
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "##0.00"
      PromptChar      =   " "
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "% 2ª comissão"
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
      Left            =   3945
      TabIndex        =   8
      Top             =   1005
      Width           =   1230
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "% 1ª comissão"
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
      Left            =   2175
      TabIndex        =   7
      Top             =   1005
      Width           =   1230
   End
   Begin VB.Image Image1 
      Height          =   4905
      Left            =   -15
      Picture         =   "frmpctcomis.frx":C49A
      Stretch         =   -1  'True
      Top             =   -15
      Width           =   7770
   End
End
Attribute VB_Name = "frmpctcomis"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbpctcomis As New ADODB.Recordset

Private Sub cmdalt_Click()
   fechapctcomis
   tbpctcomis.Open "select alterapctcomis ('" & Replace(msk1comis, ",", ".") & "', '" & Replace(msk2comis, ",", ".") & "')", BancoSQL
End Sub

Private Sub cmdcad_Click()
   fechapctcomis
   tbpctcomis.Open "select inseripctcomis ('" & Replace(msk1comis, ",", ".") & "', '" & Replace(msk2comis, ",", ".") & "')", BancoSQL
   cmdcad.Enabled = False
   cmdalt.Enabled = True
   cmdexc.Enabled = True
End Sub

Private Sub cmdexc_Click()
   If MsgBox("Exclui o registro agora", vbQuestion + vbYesNo, "Atenção") = vbYes Then
      BancoSQL.Execute "delete from pctcomis"
      cmdcad.Enabled = True
      cmdalt.Enabled = False
      cmdexc.Enabled = False
      msk1comis.SetFocus
   End If
End Sub

Private Sub cmdfim_Click()
   Unload Me
End Sub

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "PERCENTUAL DE COMISSÕES"
   fechapctcomis
   tbpctcomis.Open "select * from pesqpctcomis ()", BancoSQL
   If Not tbpctcomis.EOF Then
      msk1comis = Trim(tbpctcomis!pctcomis1)
      msk2comis = Trim(tbpctcomis!pctcomis2)
      msk1comis.SetFocus
      cmdcad.Enabled = False
      cmdalt.Enabled = True
      cmdexc.Enabled = True
   Else
      cmdcad.Enabled = True
      cmdalt.Enabled = False
      cmdexc.Enabled = False
   End If
End Sub

Private Sub msk1comis_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then msk2comis.SetFocus
End Sub

Private Sub fechapctcomis()
   On Error GoTo sai
   tbpctcomis.Close
sai:
End Sub
