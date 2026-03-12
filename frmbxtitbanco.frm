VERSION 5.00
Object = "{0C8DE9F2-EAFC-44DF-A13F-B5A9B36ED780}#2.0#0"; "lvButton.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmbxtitbanco 
   ClientHeight    =   4200
   ClientLeft      =   555
   ClientTop       =   2655
   ClientWidth     =   11115
   LinkTopic       =   "Form1"
   ScaleHeight     =   4200
   ScaleWidth      =   11115
   Begin lvButton.lvButtons_H cmdfim 
      Height          =   690
      Left            =   5970
      TabIndex        =   24
      Top             =   2520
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
      Image           =   "frmbxtitbanco.frx":0000
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdlimpa 
      Height          =   690
      Left            =   4620
      TabIndex        =   23
      Top             =   2520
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
      Image           =   "frmbxtitbanco.frx":0352
      ImgSize         =   24
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdcad 
      Height          =   690
      Left            =   3270
      TabIndex        =   22
      Top             =   2520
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
      Image           =   "frmbxtitbanco.frx":33A4
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin VB.TextBox txthist 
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
      Left            =   4365
      MaxLength       =   40
      TabIndex        =   10
      Top             =   1905
      Width           =   3435
   End
   Begin VB.TextBox txtnumaviso 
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
      Left            =   2460
      MaxLength       =   10
      TabIndex        =   9
      Top             =   1905
      Width           =   1740
   End
   Begin VB.TextBox txtdescmult 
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
      Left            =   7725
      Locked          =   -1  'True
      MaxLength       =   12
      TabIndex        =   8
      Top             =   1215
      Width           =   1590
   End
   Begin VB.TextBox txtvapag 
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
      Left            =   4365
      Locked          =   -1  'True
      MaxLength       =   12
      TabIndex        =   6
      Top             =   1215
      Width           =   1380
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
      Left            =   5370
      Locked          =   -1  'True
      MaxLength       =   210
      TabIndex        =   3
      Top             =   630
      Width           =   3960
   End
   Begin VB.TextBox txtboleto 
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
      Left            =   2250
      TabIndex        =   1
      Top             =   630
      Width           =   1740
   End
   Begin MSMask.MaskEdBox mskdtcaixa 
      Height          =   300
      Left            =   585
      TabIndex        =   0
      Top             =   630
      Width           =   1515
      _ExtentX        =   2672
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
   Begin MSMask.MaskEdBox mskcodsocio 
      Height          =   300
      Left            =   4125
      TabIndex        =   2
      Top             =   630
      Width           =   1050
      _ExtentX        =   1852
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
      Mask            =   "#-####"
      PromptChar      =   " "
   End
   Begin MSMask.MaskEdBox mskdtvcto 
      Height          =   300
      Left            =   585
      TabIndex        =   4
      Top             =   1215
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
      Format          =   "dd/mm/yyyy"
      Mask            =   "##/##/####"
      PromptChar      =   " "
   End
   Begin MSMask.MaskEdBox mskdtpag 
      Height          =   300
      Left            =   2460
      TabIndex        =   5
      Top             =   1215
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
      Format          =   "dd/mm/yyyy"
      Mask            =   "##/##/####"
      PromptChar      =   " "
   End
   Begin MSMask.MaskEdBox mskvpag 
      Height          =   300
      Left            =   5940
      TabIndex        =   7
      Top             =   1215
      Width           =   1590
      _ExtentX        =   2805
      _ExtentY        =   529
      _Version        =   393216
      Appearance      =   0
      BackColor       =   16382457
      ForeColor       =   10509827
      MaxLength       =   7
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "$#,##0.00;($#,##0.00)"
      PromptChar      =   " "
   End
   Begin VB.Label Label11 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Histórico"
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
      Left            =   4365
      TabIndex        =   21
      Top             =   1695
      Width           =   765
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Num. aviso"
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
      Left            =   2460
      TabIndex        =   20
      Top             =   1695
      Width           =   960
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Desconto/Multa"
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
      Left            =   7725
      TabIndex        =   19
      Top             =   1005
      Width           =   1380
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Valor pago"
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
      Left            =   5940
      TabIndex        =   18
      Top             =   1005
      Width           =   930
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Valor a pagar"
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
      Left            =   4365
      TabIndex        =   17
      Top             =   1005
      Width           =   1155
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data do pagamento"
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
      Left            =   2460
      TabIndex        =   16
      Top             =   1005
      Width           =   1680
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data vencimento"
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
      Left            =   585
      TabIndex        =   15
      Top             =   1005
      Width           =   1455
   End
   Begin VB.Label Label4 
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
      Left            =   5370
      TabIndex        =   14
      Top             =   420
      Width           =   495
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cód. Sócio"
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
      Left            =   4125
      TabIndex        =   13
      Top             =   420
      Width           =   945
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Boleto"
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
      Left            =   2235
      TabIndex        =   12
      Top             =   420
      Width           =   555
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data do caixa"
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
      Left            =   585
      TabIndex        =   11
      Top             =   420
      Width           =   1200
   End
   Begin VB.Image Image1 
      Height          =   4395
      Left            =   -900
      Picture         =   "frmbxtitbanco.frx":63F6
      Stretch         =   -1  'True
      Top             =   -195
      Width           =   12030
   End
End
Attribute VB_Name = "frmbxtitbanco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbmovim As New ADODB.Recordset
Dim tbmenstit As New ADODB.Recordset
Dim tbsocios As New ADODB.Recordset

Private Sub cmdcad_Click()
   Dim wvldesc, wvljuro
   fechamenstit
   tbmenstit.Open "select * from pesqmenstitbol ('" & txtboleto & "')", BancoSQL
   If Not tbmenstit.EOF Then
      If CDbl(txtdescmult) < 0 Then
         wvldesc = Abs(CDbl(txtdescmult))
         wvljuro = 0
      ElseIf CDbl(txtdescmult) > 0 Then
         wvljuro = CDbl(txtdescmult)
         wvldesc = 0
      Else
         wvljuro = 0
         wvldesc = 0
      End If
      If txtnumaviso = "" Then txtnumaviso = 0
      mskcodsocio.PromptInclude = False
      fechamovim
      tbmovim.Open "select inseriarqmov ('" & tbmenstit!codmov & "', " _
      & "'C', 'S', '" & mskcodsocio & "', '" & Format(mskdtcaixa, "yyyy/mm/dd") & "', '" & Format(mskdtpag, "yyyy/mm/dd") & "', " _
      & "'" & Replace(CDbl(tbmenstit!vlparc), ",", ".") & "', '" & Replace(CDbl(mskvpag), ",", ".") & "', " _
      & "'" & Replace(CDbl(wvldesc), ",", ".") & "', 0, '" & Replace(CDbl(wvljuro), ",", ".") & "', " _
      & "0, '', 'D', '" & txthist & "', 0, 0, '" & txtnumaviso & "',0)", BancoSQL
      fechamenstit
      tbmenstit.Open "select alteramenstitbol ('" & txtboleto & "', '" & Format(mskdtpag, "yyyy/mm/dd") & "')", BancoSQL
   End If
   cmdcad.Enabled = False
End Sub

Private Sub cmdfim_Click()
   Unload Me
End Sub

Private Sub cmdlimpa_Click()
   limpacampos
End Sub

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "TÍTULO - BAIXA NO BANCO"
   mskdtcaixa = Format(Now, "dd/mm/yyyy")
   mskdtpag = Format(Now, "dd/mm/yyyy")
End Sub

Private Sub mskcodsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And mskcodsocio <> " -    " Then
      mskcodsocio.PromptInclude = False
      fechasocios
      tbsocios.Open "select * from pesqsoccod ('" & mskcodsocio & "')", BancoSQL
      mskcodsocio.PromptInclude = True
      If Not tbsocios.EOF Then If Not IsNull(tbsocios!nome) Then txtnome = tbsocios!nome
      mskdtpag.SetFocus
   End If
End Sub

Private Sub mskdtcaixa_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If mskdtcaixa = "  /  /    " Or IsDate(mskdtcaixa) Then
         mskdtcaixa = Format(mskdtcaixa, "dd/mm/yyyy")
         txtboleto.SetFocus
      End If
   End If
End Sub

Private Sub mskdtpag_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskdtpag = Format(mskdtpag, "dd/mm/yyyy")
      mskvpag.SetFocus
   End If
End Sub

Private Sub mskdtvcto_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If mskdtvcto = "  /  /    " Or IsDate(mskdtvcto) Then
         mskdtvcto = Format(mskdtvcto, "dd/mm/yyyy")
         mskdtpag.SetFocus
      End If
   End If
End Sub

Private Sub mskvpag_GotFocus()
   mskvpag.MaxLength = 7
End Sub

Private Sub mskvpag_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskvpag.MaxLength = 12
      txtdescmult = Format(mskvpag - txtvapag, "##0.00")
      txtnumaviso.SetFocus
   End If
End Sub

Private Sub txtboleto_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If txtboleto <> "" Then
         fechamenstit
         tbmenstit.Open "select * from pesqmenstitbol ('" & txtboleto & "')", BancoSQL
         If Not tbmenstit.EOF Then
            mskcodsocio.PromptInclude = False
            mskcodsocio = tbmenstit!codsoc
            fechasocios
            tbsocios.Open "select * from pesqsoccod ('" & mskcodsocio & "')", BancoSQL
            mskcodsocio.PromptInclude = True
            If Not tbsocios.EOF Then txtnome = Trim(tbsocios!nome)
            mskdtvcto.PromptInclude = False
            mskdtvcto = Format(tbmenstit!dtvenc, "dd/mm/yyyy")
            mskdtvcto.PromptInclude = True
            If CDate(mskdtcaixa) - tbmenstit!dtvenc > 0 Then
               txtvapag = Format(tbmenstit!vlparc + (tbmenstit!vlparc * (((CDate(mskdtcaixa) - tbmenstit!dtvenc) * tbmenstit!pctmult)) / 100), "##0.00")
            Else
               txtvapag = Format(tbmenstit!vlparc, "##0.00")
            End If
         End If
      End If
      mskcodsocio.SetFocus
   End If
End Sub

Private Sub txthist_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      cmdcad.Enabled = True
      cmdcad.SetFocus
   End If
End Sub

Private Sub limpacampos()
   mskdtcaixa.Mask = "  /  /    "
   mskdtcaixa.Mask = "##/##/####"
   mskdtvcto.Mask = "  /  /    "
   mskdtvcto.Mask = "##/##/####"
   mskcodsocio.Mask = " -    "
   mskcodsocio.Mask = "#-####"
   txtnome = ""
   mskdtpag.Mask = "  /  /    "
   mskdtpag.Mask = "##/##/####"
   txtvapag = ""
   mskvpag.MaxLength = 7
   mskvpag.Text = ""
   txtdescmult = ""
   txthist = ""
   txtnumaviso = ""
   txtboleto = ""
   mskdtcaixa.SetFocus
   mskdtcaixa = Format(Now, "dd/mm/yyyy")
   mskdtpag = Format(Now, "dd/mm/yyyy")
End Sub

Private Sub txtnumaviso_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then txthist.SetFocus
End Sub

Private Sub fechamenstit()
   On Error GoTo sai
   tbmenstit.Close
sai:
End Sub

Private Sub fechamovim()
   On Error GoTo sai
   tbmovim.Close
sai:
End Sub

Private Sub fechasocios()
   On Error GoTo sai
   tbsocios.Close
sai:
End Sub
