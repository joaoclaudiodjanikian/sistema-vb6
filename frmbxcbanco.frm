VERSION 5.00
Object = "{0C8DE9F2-EAFC-44DF-A13F-B5A9B36ED780}#2.0#0"; "lvButton.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmbxcbanco 
   ClientHeight    =   3915
   ClientLeft      =   210
   ClientTop       =   2670
   ClientWidth     =   11655
   LinkTopic       =   "Form1"
   ScaleHeight     =   3915
   ScaleWidth      =   11655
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
      Left            =   4500
      MaxLength       =   40
      TabIndex        =   9
      Top             =   2130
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
      Left            =   2625
      MaxLength       =   10
      TabIndex        =   8
      Top             =   2130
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
      Left            =   8160
      Locked          =   -1  'True
      MaxLength       =   12
      TabIndex        =   7
      Top             =   1440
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
      Left            =   4650
      Locked          =   -1  'True
      MaxLength       =   12
      TabIndex        =   5
      Top             =   1440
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
      Left            =   6030
      MaxLength       =   40
      TabIndex        =   2
      Top             =   750
      Width           =   3735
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
      Left            =   2520
      TabIndex        =   13
      Top             =   750
      Width           =   1740
   End
   Begin MSMask.MaskEdBox mskcodsocio 
      Height          =   300
      Left            =   4590
      TabIndex        =   1
      Top             =   750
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
   Begin MSMask.MaskEdBox mskdtcaixa 
      Height          =   300
      Left            =   765
      TabIndex        =   0
      Top             =   750
      Width           =   1380
      _ExtentX        =   2434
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
   Begin MSMask.MaskEdBox mskdtvcto 
      Height          =   300
      Left            =   765
      TabIndex        =   3
      Top             =   1440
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
      Left            =   2670
      TabIndex        =   4
      Top             =   1440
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
      Left            =   6285
      TabIndex        =   6
      Top             =   1440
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
   Begin lvButton.lvButtons_H cmdcad 
      Height          =   690
      Left            =   3435
      TabIndex        =   22
      Top             =   2685
      Width           =   1110
      _ExtentX        =   1958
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
      Image           =   "frmbxcbanco.frx":0000
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdlimpa 
      Height          =   690
      Left            =   4620
      TabIndex        =   23
      Top             =   2685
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
      Image           =   "frmbxcbanco.frx":3052
      ImgSize         =   24
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdfim 
      Height          =   690
      Left            =   5865
      TabIndex        =   24
      Top             =   2685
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
      Image           =   "frmbxcbanco.frx":60A4
      cBack           =   16777215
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
      Left            =   4500
      TabIndex        =   21
      Top             =   1920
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
      Left            =   2625
      TabIndex        =   20
      Top             =   1920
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
      Left            =   8160
      TabIndex        =   19
      Top             =   1230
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
      Left            =   6285
      TabIndex        =   18
      Top             =   1230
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
      Left            =   4665
      TabIndex        =   17
      Top             =   1230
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
      Left            =   2670
      TabIndex        =   16
      Top             =   1230
      Width           =   1680
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data de vencimento"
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
      Left            =   765
      TabIndex        =   15
      Top             =   1230
      Width           =   1725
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
      Left            =   6030
      TabIndex        =   14
      Top             =   540
      Width           =   495
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cód sócio"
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
      Left            =   4590
      TabIndex        =   12
      Top             =   540
      Width           =   855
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
      Left            =   2520
      TabIndex        =   11
      Top             =   540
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
      Left            =   765
      TabIndex        =   10
      Top             =   540
      Width           =   1200
   End
   Begin VB.Image Image1 
      Height          =   4140
      Left            =   -885
      Picture         =   "frmbxcbanco.frx":63F6
      Stretch         =   -1  'True
      Top             =   -105
      Width           =   12570
   End
End
Attribute VB_Name = "frmbxcbanco"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbmenscarn As New ADODB.Recordset
Dim tbmenscarn_1 As New ADODB.Recordset
Dim tbdivida As New ADODB.Recordset
Dim tbdivida_1 As New ADODB.Recordset
Dim tbsocios As New ADODB.Recordset
Dim tbmensal As New ADODB.Recordset
Dim i, j, m, n, wnumero, n1, n2, n3 As Integer
Dim K As Double
Dim wcodmov, wjur, wjur1, wdesc, wvalor, wrec, wmult As Double

Private Sub cmdcad_Click()
   Dim wdescmult, wjuro
   mskcodsocio.PromptInclude = False
   wjuro = 0
   wdescmult = 0
   If txtnumaviso = "" Then txtnumaviso = 0
   If CDbl(txtdescmult) < 0 Then
      wdescmult = Abs(CDbl(txtdescmult))
   ElseIf CDbl(txtdescmult) > 0 Then
      wjuro = CDbl(txtdescmult)
   End If
   fechamenscarn
   tbmenscarn.Open "select * from pesqmenscarnbol ('" & txtboleto & "')", BancoSQL
   If Not tbmenscarn.EOF Then
      fechamenscarn_1
      tbmenscarn_1.Open "select inseriarqmovmens ('" & txtboleto & "', '" & tbmenscarn!codmov & "', '" & mskcodsocio & "', " _
                    & "'" & Format(mskdtcaixa, "yyyy/mm/dd") & "', '" & Format(mskdtpag, "yyyy/mm/dd") & "', " _
                    & "'" & Replace(tbmenscarn!Vlmensal, ",", ".") & "', '" & Replace(mskvpag, ",", ".") & "', " _
                    & "'" & Replace(wdescmult, ",", ".") & "', '" & Replace(wjuro, ",", ".") & "', '" & txthist & "', " _
                    & "'" & txtnumaviso & "')", BancoSQL
   End If
   fechadivida
   tbdivida.Open "select * from pesqdividabol ('" & txtboleto & "')", BancoSQL
   If Not tbdivida.EOF Then
      fechadivida_1
      tbdivida_1.Open "select inseriarqmovdiv ('" & txtboleto & "', '" & tbdivida!codmov & "', '" & mskcodsocio & "', " _
                    & "'" & Format(mskdtcaixa, "yyyy/mm/dd") & "', '" & Format(mskdtpag, "yyyy/mm/dd") & "', " _
                    & "'" & tbdivida!Valor & "', '" & Replace(mskvpag, ",", ".") & "', " _
                    & "'" & Replace(wdescmult, ",", ".") & "', '" & Replace(wjuro, ",", ".") & "', '" & txthist & "', " _
                    & "'" & txtnumaviso & "')", BancoSQL
   End If
   mskcodsocio.PromptInclude = True
   cmdcad.Enabled = False
End Sub

Private Sub cmdfim_Click()
   Unload Me
End Sub

Private Sub cmdlimpa_Click()
   limpacampos
End Sub

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "BOLETO - BAIXA NO BANCO"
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
         fechamenscarn
         tbmenscarn.Open "select * from pesqmenscarnbol ('" & txtboleto & "')", BancoSQL
         txtvapag = 0
         If Not tbmenscarn.EOF Then
            mskcodsocio.PromptInclude = False
            mskcodsocio = tbmenscarn!codsoc
            fechasocios
            tbsocios.Open "select * from pesqsoccod ('" & mskcodsocio & "')", BancoSQL
            mskcodsocio.PromptInclude = True
            If Not tbsocios.EOF Then txtnome = tbsocios!nome
            mskdtvcto.PromptInclude = False
            mskdtvcto = Format(tbmenscarn!dtvcto, "dd/mm/yyyy")
            mskdtvcto.PromptInclude = True
            fechamensal
            tbmensal.Open "select * from pesqmenscarnmensdtref ('" & txtboleto & "', '" & Format(mskdtvcto, "yyyy/mm/dd") & "')", BancoSQL
            If Not tbmensal.EOF Then
               If tbmensal!wvalor1 > 0 Then txtvapag = tbmensal!wvalor1
               If tbmensal!wvalor2 > 0 Then txtvapag = val(txtvapag) + tbmensal!wvalor2
               If tbmensal!wvalor3 > 0 Then txtvapag = val(txtvapag) + tbmensal!wvalor3
            End If
         Else
            fechamenscarn
            tbmenscarn.Open "select * from pesqmenscarnboldtp ('" & txtboleto & "')", BancoSQL
            If Not tbmenscarn.EOF Then
               MsgBox "Boleto já está com baixa", vbInformation, "Atenção"
            End If
         End If
         fechadivida
         tbdivida.Open "select * from pesqdividaboldtvc ('" & txtboleto & "', '" & Format(mskdtvcto, "yyyy/mm/dd") & "')", BancoSQL
         If Not tbdivida.EOF Then
            txtvapag = val(txtvapag) + tbdivida!wvalor
         Else
            fechadivida
            tbdivida.Open "select * from pesqdividaboldtp ('" & txtboleto & "')", BancoSQL
            If Not tbdivida.EOF Then
               MsgBox "Boleto já está com baixa", vbInformation, "Atenção"
            End If
         End If
      End If
      mskcodsocio.SetFocus
   End If
End Sub

Private Sub txthist_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then cmdcad.Enabled = True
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

Private Sub fechamenscarn()
   On Error GoTo sai
   tbmenscarn.Close
sai:
End Sub

Private Sub fechamenscarn_1()
   On Error GoTo sai
   tbmenscarn_1.Close
sai:
End Sub

Private Sub fechamensal()
   On Error GoTo sai
   tbmensal.Close
sai:
End Sub

Private Sub fechadivida()
   On Error GoTo sai
   tbdivida.Close
sai:
End Sub

Private Sub fechadivida_1()
   On Error GoTo sai
   tbdivida_1.Close
sai:
End Sub

Private Sub fechasocios()
   On Error GoTo sai
   tbsocios.Close
sai:
End Sub
