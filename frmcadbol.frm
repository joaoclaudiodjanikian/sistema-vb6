VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0C8DE9F2-EAFC-44DF-A13F-B5A9B36ED780}#2.0#0"; "lvButton.ocx"
Begin VB.Form frmcadbol 
   ClientHeight    =   5805
   ClientLeft      =   1305
   ClientTop       =   1860
   ClientWidth     =   9600
   LinkTopic       =   "Form1"
   ScaleHeight     =   5805
   ScaleWidth      =   9600
   Begin MSDataGridLib.DataGrid dbgridsocio 
      Height          =   3795
      Left            =   1155
      TabIndex        =   7
      Top             =   1410
      Visible         =   0   'False
      Width           =   7170
      _ExtentX        =   12647
      _ExtentY        =   6694
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      Appearance      =   0
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   2
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Caption         =   "TABELA DE SÓCIOS"
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "codsoc"
         Caption         =   "Nº SÓCIO"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "nome"
         Caption         =   "NOME"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   2
         AllowFocus      =   0   'False
         AllowRowSizing  =   0   'False
         AllowSizing     =   0   'False
         BeginProperty Column00 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   1409,953
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   5279,812
         EndProperty
      EndProperty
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
      Left            =   2880
      MaxLength       =   12
      TabIndex        =   4
      Top             =   1800
      Width           =   2340
   End
   Begin VB.TextBox mskvalor 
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
      Left            =   1185
      MaxLength       =   12
      TabIndex        =   3
      Top             =   1800
      Width           =   1590
   End
   Begin MSMask.MaskEdBox mskdtvcto 
      Height          =   300
      Left            =   1185
      TabIndex        =   0
      Top             =   1065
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
      Left            =   4275
      MaxLength       =   210
      TabIndex        =   2
      Top             =   1065
      Width           =   3960
   End
   Begin MSMask.MaskEdBox mskcodsocio 
      Height          =   300
      Left            =   3075
      TabIndex        =   1
      Top             =   1065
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
   Begin MSMask.MaskEdBox mskdtemis 
      Height          =   300
      Left            =   5325
      TabIndex        =   5
      Top             =   1800
      Width           =   1410
      _ExtentX        =   2487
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
      Left            =   6840
      TabIndex        =   6
      Top             =   1800
      Width           =   1410
      _ExtentX        =   2487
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
   Begin lvButton.lvButtons_H cmdlimpa 
      Height          =   690
      Left            =   6645
      TabIndex        =   15
      Top             =   4335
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
      Image           =   "frmcadbol.frx":0000
      ImgSize         =   24
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdfim 
      Height          =   690
      Left            =   5430
      TabIndex        =   16
      Top             =   4335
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
      Image           =   "frmcadbol.frx":3052
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdexc 
      Height          =   690
      Left            =   4215
      TabIndex        =   17
      Top             =   4335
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
      Image           =   "frmcadbol.frx":33A4
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdalt 
      Height          =   690
      Left            =   3000
      TabIndex        =   18
      Top             =   4335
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
      Image           =   "frmcadbol.frx":63F6
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdcad 
      Height          =   690
      Left            =   1785
      TabIndex        =   19
      Top             =   4335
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
      Image           =   "frmcadbol.frx":9448
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data pagamento"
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
      Left            =   6840
      TabIndex        =   14
      Top             =   1590
      Width           =   1410
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data emissão"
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
      Left            =   5325
      TabIndex        =   13
      Top             =   1590
      Width           =   1155
   End
   Begin VB.Label Label3 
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
      Left            =   2880
      TabIndex        =   12
      Top             =   1590
      Width           =   555
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Valor mensal"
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
      Left            =   1185
      TabIndex        =   11
      Top             =   1590
      Width           =   1095
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data do vencimento"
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
      Left            =   1185
      TabIndex        =   10
      Top             =   855
      Width           =   1725
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cód Sócio"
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
      Left            =   3075
      TabIndex        =   9
      Top             =   855
      Width           =   885
   End
   Begin VB.Label Label5 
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
      Left            =   4275
      TabIndex        =   8
      Top             =   855
      Width           =   495
   End
   Begin VB.Image Image1 
      Height          =   5820
      Left            =   0
      Picture         =   "frmcadbol.frx":C49A
      Stretch         =   -1  'True
      Top             =   0
      Width           =   9600
   End
End
Attribute VB_Name = "frmcadbol"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbboleto As New ADODB.Recordset
Dim tbsocios As New ADODB.Recordset
Dim tbmensal As New ADODB.Recordset
Dim tbrecibo As New ADODB.Recordset
Dim wcmcrecb As Double

Private Sub cmdalt_Click()
   Dim wmskdtpag
   If IsDate(mskdtpag) Then wmskdtpag = mskdtpag Else wmskdtpag = "1111/11/11"
   mskcodsocio.PromptInclude = False
   fechaboleto
   tbboleto.Open "select alteramenscarncoddtv ('" & Format(mskdtvcto, "yyyy/mm/dd") & "', " _
   & "'" & mskcodsocio & "', '" & txtboleto & "', '" & Format(mskdtemis, "yyyy/mm/dd") & "', " _
   & "'" & Format(mskdtvcto, "yyyy/mm/dd") & "', '" & Format(wmskdtpag, "yyyy/mm/dd") & "', " _
   & "'" & Replace(mskvalor, ",", ".") & "')", BancoSQL
   limpacampos
   mskcodsocio.PromptInclude = True
End Sub

Private Sub cmdcad_Click()
   Dim wmskdtpag
   fecharecibo
   tbrecibo.Open "select * from pesqrecibo ()", BancoSQL
   If Not tbrecibo.EOF Then
      wcmcrecb = tbrecibo!codmov + 1
   Else
      wcmcrecb = 1
   End If
   If IsDate(mskdtpag) Then wmskdtpag = mskdtpag Else wmskdtpag = "1111/11/11"
   mskcodsocio.PromptInclude = False
   fechaboleto
   tbboleto.Open "select inserimenscarnbol ('" & wcmcrecb & "', '" & mskcodsocio & "', " _
   & "'" & txtboleto & "', '" & Format(mskdtemis, "yyyy/mm/dd") & "', " _
   & "'" & Format(mskdtvcto, "yyyy/mm/dd") & "', '" & Format(wmskdtpag, "yyyy/mm/dd") & "', " _
   & "'" & Replace(mskvalor, ",", ".") & "')", BancoSQL
   limpacampos
   mskcodsocio.PromptInclude = True
End Sub

Private Sub cmdexc_Click()
   If MsgBox("Exclui o registro agora", vbQuestion + vbYesNo, "Atenção") = vbYes Then
      mskcodsocio.PromptInclude = False
      fechaboleto
      tbboleto.Open "delete from menscarn " _
                  & "where to_char(dtvcto, 'yyyy/mm/dd') = '" & Format(mskdtvcto, "yyyy/mm/dd") & "' and " _
                  & "codsoc = " & mskcodsocio & "", BancoSQL
      mskcodsocio.PromptInclude = True
      limpacampos
   End If
End Sub

Private Sub cmdfim_Click()
   Unload Me
End Sub

Private Sub cmdlimpa_Click()
   limpacampos
End Sub

Private Sub dbgridsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskcodsocio.PromptInclude = False
      mskcodsocio = tbsocios!codsoc
      mskcodsocio.PromptInclude = True
      If Not IsNull(tbsocios!nome) Then txtnome = tbsocios!nome
      mskcodsocio.SetFocus
      dbgridsocio.Visible = False
   End If
End Sub

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "CADASTRO DE BOLETO"
End Sub

Private Sub mskcodsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And mskcodsocio <> " -    " Then
      mskcodsocio.PromptInclude = False
      fechasocios
      tbsocios.Open "select * from pesqsoccod ('" & mskcodsocio & "')", BancoSQL
      mskcodsocio.PromptInclude = True
      If Not tbsocios.EOF Then
         If Not IsNull(tbsocios!nome) Then txtnome = tbsocios!nome
         mskcodsocio.PromptInclude = False
         fechaboleto
         tbboleto.Open "select * from pesqmenscarncoddtv ('" & mskcodsocio & "', '" & mskcodsocio & "', " _
         & "'" & Format(mskdtvcto, "yyyy/mm/dd") & "', '" & Format(mskdtvcto, "yyyy/mm/dd") & "')", BancoSQL
         mskcodsocio.PromptInclude = True
         If Not tbboleto.EOF Then
            If tbboleto!Vlmensal <> 0 Then mskvalor = Format(tbboleto!Vlmensal, "###,##0.00")
            If Not IsNull(tbboleto!boleto) Then txtboleto = tbboleto!boleto
            mskdtemis.PromptInclude = False
            If tbboleto!dtemis <> "11/11/1111" Then mskdtemis = Format(tbboleto!dtemis, "dd/mm/yyyy")
            mskdtemis.PromptInclude = True
            mskdtpag.PromptInclude = False
            If tbboleto!dtpgto <> "11/11/1111" Then mskdtpag = Format(tbboleto!dtpgto, "dd/mm/yyyy")
            mskdtpag.PromptInclude = True
            cmdcad.Enabled = False
            cmdalt.Enabled = True
            cmdexc.Enabled = True
         Else
            fechamensal
            tbmensal.Open "select * from pesqmenscoddtr ('" & Mid(tbsocios!codsoc, 1, 1) & "', " _
            & "'" & Format(mskdtvcto, "yyyy/mm/dd") & "')", BancoSQL
            If Not tbmensal.EOF Then If tbmensal!vlr_norm <> 0 Then mskvalor = Format(tbmensal!vlr_norm, "###,##0.00")
            cmdcad.Enabled = True
            cmdalt.Enabled = False
            cmdexc.Enabled = False
         End If
         mskvalor.SetFocus
      End If
   ElseIf KeyCode = vbKeyF1 Then
      mskcodsocio.Mask = "      "
      mskcodsocio.Mask = "#-####"
      txtnome = ""
      txtnome.SetFocus
   End If
End Sub

Private Sub mskdtemis_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If mskdtemis = "  /  /    " Or IsDate(mskdtemis) Then
         mskdtemis = Format(mskdtemis, "dd/mm/yyyy")
         mskdtpag.SetFocus
      End If
   End If
End Sub

Private Sub mskdtpag_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If mskdtpag = "  /  /    " Or IsDate(mskdtpag) Then
         mskdtpag = Format(mskdtpag, "dd/mm/yyyy")
         If cmdcad.Enabled Then
            cmdcad.SetFocus
         Else
            cmdalt.SetFocus
         End If
      End If
   End If
End Sub

Private Sub mskdtvcto_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskdtvcto = Format(mskdtvcto, "dd/mm/yyyy")
      mskcodsocio.SetFocus
   End If
End Sub

Private Sub mskvalor_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then txtboleto.SetFocus
End Sub

Private Sub txtboleto_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskdtemis.SetFocus
End Sub

Private Sub txtnome_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If mskcodsocio = " -    " Then
         fechasocios
         tbsocios.Open "select * from pesqsocnome ('" & txtnome & "')", BancoSQL
         If Not tbsocios.EOF Then
            Set dbgridsocio.DataSource = tbsocios
            dbgridsocio.Visible = True
            dbgridsocio.SetFocus
         End If
      End If
   End If
End Sub

Private Sub limpacampos()
   mskcodsocio.PromptInclude = True
   mskcodsocio.Mask = " -    "
   mskcodsocio.Mask = "#-####"
   txtnome = ""
   txtboleto = ""
   mskvalor = ""
   mskdtvcto.Mask = "  /  /    "
   mskdtvcto.Mask = "##/##/####"
   mskdtemis.Mask = "  /  /    "
   mskdtemis.Mask = "##/##/####"
   mskdtpag.Mask = "  /  /    "
   mskdtpag.Mask = "##/##/####"
   cmdcad.Enabled = False
   cmdalt.Enabled = False
   cmdexc.Enabled = False
   mskdtvcto.SetFocus
End Sub

Private Sub fechasocios()
   On Error GoTo sai
   tbsocios.Close
sai:
End Sub

Private Sub fechaboleto()
   On Error GoTo sai
   tbboleto.Close
sai:
End Sub

Private Sub fecharecibo()
   On Error GoTo sai
   tbrecibo.Close
sai:
End Sub

Private Sub fechamensal()
   On Error GoTo sai
   tbmensal.Close
sai:
End Sub
