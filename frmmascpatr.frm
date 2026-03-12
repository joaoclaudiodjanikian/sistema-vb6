VERSION 5.00
Object = "{0C8DE9F2-EAFC-44DF-A13F-B5A9B36ED780}#2.0#0"; "lvButton.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmmascpatr 
   ClientHeight    =   6930
   ClientLeft      =   1305
   ClientTop       =   1245
   ClientWidth     =   9600
   LinkTopic       =   "Form1"
   ScaleHeight     =   6930
   ScaleWidth      =   9600
   Begin VB.TextBox txtlocal 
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
      Left            =   3225
      MaxLength       =   30
      TabIndex        =   1
      Top             =   1350
      Width           =   4845
   End
   Begin VB.TextBox txtdesc1 
      Appearance      =   0  'Flat
      BackColor       =   &H00F9F9F9&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00A05E03&
      Height          =   300
      Left            =   1395
      MaxLength       =   50
      TabIndex        =   2
      Top             =   2325
      Width           =   6705
   End
   Begin VB.TextBox txtdesc2 
      Appearance      =   0  'Flat
      BackColor       =   &H00F9F9F9&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00A05E03&
      Height          =   300
      Left            =   1395
      MaxLength       =   50
      TabIndex        =   3
      Top             =   2730
      Width           =   6705
   End
   Begin VB.TextBox txtdesc3 
      Appearance      =   0  'Flat
      BackColor       =   &H00F9F9F9&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00A05E03&
      Height          =   300
      Left            =   1395
      MaxLength       =   50
      TabIndex        =   4
      Top             =   3135
      Width           =   6705
   End
   Begin VB.TextBox txtdesc4 
      Appearance      =   0  'Flat
      BackColor       =   &H00F9F9F9&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00A05E03&
      Height          =   300
      Left            =   1395
      MaxLength       =   50
      TabIndex        =   5
      Top             =   3555
      Width           =   6690
   End
   Begin lvButton.lvButtons_H cmdlimpa 
      Height          =   690
      Left            =   6525
      TabIndex        =   6
      Top             =   5460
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
      Image           =   "frmmascpatr.frx":0000
      ImgSize         =   24
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdfim 
      Height          =   690
      Left            =   5310
      TabIndex        =   7
      Top             =   5460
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
      Image           =   "frmmascpatr.frx":3052
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdexc 
      Height          =   690
      Left            =   4095
      TabIndex        =   8
      Top             =   5460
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
      Image           =   "frmmascpatr.frx":33A4
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdalt 
      Height          =   690
      Left            =   2880
      TabIndex        =   9
      Top             =   5460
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
      Image           =   "frmmascpatr.frx":63F6
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdcad 
      Height          =   690
      Left            =   1665
      TabIndex        =   10
      Top             =   5460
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
      Image           =   "frmmascpatr.frx":9448
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin MSMask.MaskEdBox mskdtref 
      Height          =   300
      Left            =   1395
      TabIndex        =   0
      Top             =   1350
      Width           =   1770
      _ExtentX        =   3122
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
      Left            =   1395
      TabIndex        =   13
      Top             =   1140
      Width           =   1335
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Local de pagamento"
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
      Left            =   3225
      TabIndex        =   12
      Top             =   1140
      Width           =   1740
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Mensagens"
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
      Left            =   3825
      TabIndex        =   11
      Top             =   2115
      Width           =   975
   End
   Begin VB.Image Image1 
      Height          =   6915
      Left            =   0
      Picture         =   "frmmascpatr.frx":C49A
      Stretch         =   -1  'True
      Top             =   0
      Width           =   9600
   End
End
Attribute VB_Name = "frmmascpatr"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbmasccarn As New ADODB.Recordset

Private Sub cmdalt_Click()
   fechamasccarn
   tbmasccarn.Open "select alteramascara2 ('" & Format(mskdtref, "yyyy/mm/dd") & "', " _
   & "'" & txtlocal & "', '" & txtdesc1 & "', '" & txtdesc2 & "', " _
   & "'" & txtdesc3 & "', '" & txtdesc4 & "')", BancoSQL
   limpacampos
End Sub

Private Sub cmdcad_Click()
   fechamasccarn
   tbmasccarn.Open "select inserimascara2 ('" & Format(mskdtref, "yyyy/mm/dd") & "', " _
   & "'" & txtlocal & "', '" & txtdesc1 & "', '" & txtdesc2 & "', " _
   & "'" & txtdesc3 & "', '" & txtdesc4 & "')", BancoSQL
   limpacampos
End Sub

Private Sub cmdexc_Click()
   If MsgBox("Exclui o registro agora", vbQuestion + vbYesNo, "Atenção") = vbYes Then
      BancoSQL.Execute "delete from mascara2 where to_char(dtref, 'yyyy/mm/dd') = '" & Format(mskdtref, "yyyy/mm/dd") & "'"
      limpacampos
   End If
End Sub

Private Sub cmdfim_Click()
   Unload Me
End Sub

Private Sub cmdlimpa_Click()
   limpacampos
End Sub

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "MENSAGEM PARA CARNÊ - PATROCÍNIO"
End Sub

Private Sub mskdtref_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If IsDate(mskdtref) Then
         fechamasccarn
         tbmasccarn.Open "select * from pesqmasc2dtr ('" & Format(mskdtref, "yyyy/mm/dd") & "')", BancoSQL
         If Not tbmasccarn.EOF Then
            With tbmasccarn
               If Not IsNull(!Loc) Then txtlocal = Trim(!Loc)
               If Not IsNull(!mensa1) Then txtdesc1 = Trim(!mensa1)
               If Not IsNull(!mensa2) Then txtdesc2 = Trim(!mensa2)
               If Not IsNull(!mensa3) Then txtdesc3 = Trim(!mensa3)
               If Not IsNull(!mensa4) Then txtdesc4 = Trim(!mensa4)
            End With
            cmdcad.Enabled = False
            cmdalt.Enabled = True
            cmdexc.Enabled = True
         Else
            cmdcad.Enabled = True
            cmdalt.Enabled = False
            cmdexc.Enabled = False
         End If
         txtlocal.SetFocus
      End If
   End If
End Sub

Private Sub txtdesc1_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtdesc1 = Format(txtdesc1, ">")
      txtdesc2.SetFocus
   End If
End Sub

Private Sub txtdesc2_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtdesc2 = Format(txtdesc2, ">")
      txtdesc3.SetFocus
   End If
End Sub

Private Sub txtdesc3_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtdesc3 = Format(txtdesc3, ">")
      txtdesc4.SetFocus
   End If
End Sub

Private Sub txtdesc4_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtdesc4 = Format(txtdesc4, ">")
      If cmdcad.Enabled Then
         cmdcad.SetFocus
      Else
         cmdalt.SetFocus
      End If
   End If
End Sub

Private Sub txtlocal_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtlocal = Format(txtlocal, ">")
      txtdesc1.SetFocus
   End If
End Sub

Private Sub limpacampos()
   mskdtref.Mask = "  /  /    "
   mskdtref.Mask = "##/##/####"
   txtlocal = ""
   txtdesc1 = ""
   txtdesc2 = ""
   txtdesc3 = ""
   txtdesc4 = ""
   cmdcad.Enabled = False
   cmdalt.Enabled = False
   cmdexc.Enabled = False
   mskdtref.SetFocus
End Sub

Private Sub fechamasccarn()
   On Error GoTo sai
   tbmasccarn.Close
sai:
End Sub
