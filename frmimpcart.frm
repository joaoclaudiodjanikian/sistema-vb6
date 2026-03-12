VERSION 5.00
Object = "{0C8DE9F2-EAFC-44DF-A13F-B5A9B36ED780}#2.0#0"; "lvButton.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmimpcart 
   Caption         =   "Impressão de Cartão"
   ClientHeight    =   7305
   ClientLeft      =   795
   ClientTop       =   1215
   ClientWidth     =   10560
   LinkTopic       =   "Form1"
   ScaleHeight     =   7305
   ScaleWidth      =   10560
   Begin MSDataGridLib.DataGrid griddepend 
      Height          =   3765
      Left            =   6075
      TabIndex        =   12
      Top             =   2610
      Width           =   2985
      _ExtentX        =   5265
      _ExtentY        =   6641
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      Appearance      =   0
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   2
      WrapCellPointer =   -1  'True
      RowDividerStyle =   6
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
      Caption         =   "DEPENDENTES"
      ColumnCount     =   1
      BeginProperty Column00 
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
            ColumnWidth     =   4004,788
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dbgridsocio 
      Height          =   3915
      Left            =   1425
      TabIndex        =   11
      Top             =   2460
      Width           =   4620
      _ExtentX        =   8149
      _ExtentY        =   6906
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      Appearance      =   0
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   2
      WrapCellPointer =   -1  'True
      RowDividerStyle =   6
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
         Caption         =   "CÓDIGO"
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
            DividerStyle    =   6
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   1094,74
         EndProperty
         BeginProperty Column01 
            DividerStyle    =   6
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   4004,788
         EndProperty
      EndProperty
   End
   Begin VB.TextBox txtdepend 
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
      Left            =   2535
      MaxLength       =   30
      TabIndex        =   3
      Top             =   2010
      Width           =   4305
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
      Left            =   2565
      MaxLength       =   40
      TabIndex        =   1
      Top             =   1410
      Width           =   4290
   End
   Begin MSMask.MaskEdBox mskcodsocio 
      Height          =   300
      Left            =   1440
      TabIndex        =   0
      Top             =   1410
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
   Begin MSMask.MaskEdBox mskdep 
      Height          =   300
      Left            =   1440
      TabIndex        =   2
      Top             =   2010
      Width           =   1050
      _ExtentX        =   1852
      _ExtentY        =   529
      _Version        =   393216
      Appearance      =   0
      BackColor       =   16382457
      ForeColor       =   10509827
      MaxLength       =   2
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Mask            =   "##"
      PromptChar      =   " "
   End
   Begin lvButton.lvButtons_H cmdlimpar 
      Height          =   675
      Left            =   8010
      TabIndex        =   8
      Top             =   1170
      Width           =   1005
      _ExtentX        =   1773
      _ExtentY        =   1191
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
      Image           =   "frmimpcart.frx":0000
      ImgSize         =   24
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdfim 
      Height          =   675
      Left            =   6915
      TabIndex        =   9
      Top             =   1170
      Width           =   1035
      _ExtentX        =   1826
      _ExtentY        =   1191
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
      Image           =   "frmimpcart.frx":3052
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdimprimir 
      Height          =   675
      Left            =   7440
      TabIndex        =   10
      Top             =   1890
      Width           =   1095
      _ExtentX        =   1931
      _ExtentY        =   1191
      Caption         =   "&Imprime"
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
      Image           =   "frmimpcart.frx":33A4
      ImgSize         =   24
      cBack           =   16777215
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
      Left            =   2550
      TabIndex        =   7
      Top             =   1800
      Width           =   495
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cód dep"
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
      Left            =   1440
      TabIndex        =   6
      Top             =   1800
      Width           =   720
   End
   Begin VB.Label Label1 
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
      Left            =   1440
      TabIndex        =   5
      Top             =   1200
      Width           =   855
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
      Left            =   2565
      TabIndex        =   4
      Top             =   1200
      Width           =   495
   End
   Begin VB.Image Image1 
      Height          =   7290
      Left            =   0
      Picture         =   "frmimpcart.frx":3840
      Stretch         =   -1  'True
      Top             =   0
      Width           =   10515
   End
End
Attribute VB_Name = "frmimpcart"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbsocios As New ADODB.Recordset
Dim tbdepend As New ADODB.Recordset
Dim wwidth, wheight

Private Sub cmdfim_Click()
   Unload Me
End Sub

Private Sub cmdimprimir_Click()
   Dim wcodsocio
   If mskcodsocio <> " -    " Then
      wcodsocio = mskcodsocio
      If mskdep = "" Then
         mskcodsocio.PromptInclude = False
         fechasocios
         tbsocios.Open "select * from pesqsoccod ('" & mskcodsocio & "')", BancoSQL
         If Not tbsocios.EOF Then
            frmcartao.lblcodbar = "*" + mskcodsocio + "*"
            On Error GoTo erro
            frmcartao.imgsocio = LoadPicture(mskcodsocio + ".jpg")
erro:
            mskcodsocio.PromptInclude = True
            frmcartao.Show
            frmcartao.lblsocio = "TITULAR"
            frmcartao.lblcodsoc = mskcodsocio
            frmcartao.lblnome = Trim(tbsocios!nome)
         End If
      Else
         mskcodsocio.PromptInclude = False
         fechadepend
         tbdepend.Open "select * from pesqdepcodseq ('" & mskcodsocio & "', '" & mskdep & "')", BancoSQL
         If Not tbdepend.EOF Then
            frmcartao.lblcodbar = "*" + mskcodsocio + mskdep + "*"
            On Error GoTo erro1
            frmcartao.imgsocio = LoadPicture(mskcodsocio + mskdep + ".jpg")
erro1:
            mskcodsocio.PromptInclude = True
            frmcartao.Show
            frmcartao.lblsocio = "DEPENDENTE"
            frmcartao.lblcodsoc = mskcodsocio
            frmcartao.lblnome = Trim(tbdepend!nome)
         End If
      End If
      If MsgBox("Confirma a impressão deste cartão", vbQuestion + vbYesNo, "Atenção") = vbYes Then
         Printer.Orientation = 2
         Printer.PaintPicture frmcartao.Image4, 0, 0
         Printer.PaintPicture frmcartao.imgsocio, 3515, 170, 1185, 1590
         Printer.FontName = "Arial"
         Printer.FontSize = 14
         Printer.CurrentX = 195
         Printer.CurrentY = 189
         Printer.Print "LINS COUNTRY CLUB"
         Printer.FontSize = 10
         Printer.CurrentX = 1474
         Printer.CurrentY = 651
         Printer.Print "SÓCIO"
         If frmcartao.lblsocio = "TITULAR" Then
            Printer.CurrentX = 1417
            Printer.CurrentY = 861
            Printer.Print "TITULAR"
         Else
            Printer.CurrentX = 1350
            Printer.CurrentY = 861
            Printer.Print "DEPENDENTE"
         End If
         Printer.FontName = "Arial"
         Printer.FontSize = 12
         Printer.CurrentX = 1474
         Printer.CurrentY = 1531
         Printer.Print frmcartao.lblcodsoc
         Printer.FontSize = 9
         Printer.CurrentX = 225
         Printer.CurrentY = 2665
         Printer.Print frmcartao.lblnome
         Printer.FontSize = 36
         Printer.FontName = "3 of 9 Barcode"
         Printer.CurrentX = 340
         Printer.CurrentY = 1928
         Printer.Print frmcartao.lblcodbar
         Printer.EndDoc
         If frmcartao.lblsocio = "TITULAR" Then
            BancoSQL.Execute "update semcart set semcart = 'C' where codsoc = " & mskcodsocio & " and coddep = 0"
         Else
            BancoSQL.Execute "update semcart set semcart = 'C' where codsoc = " & mskcodsocio & " and coddep = " & mskdep & ""
         End If
      End If
      Unload frmcartao
      limpacampos
   End If
End Sub

Private Sub cmdlimpar_Click()
   limpacampos
End Sub

Private Sub dbgridsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskcodsocio.PromptInclude = False
      mskcodsocio = tbsocios!codsoc
      mskcodsocio.PromptInclude = True
      txtnome = Trim(tbsocios!nome)
      mskcodsocio.SetFocus
   ElseIf KeyCode = vbKeyEscape Then
      txtnome.SetFocus
   End If
End Sub

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "IMPRIME CARTÃO DE SÓCIO"
End Sub

Private Sub Form_Load()
'   fechasocios
'   tbsocios.Open "select * from pesqsocordn ()", BancoSQL
'   Set dbgridsocio.DataSource = tbsocios
'   dbgridsocio.Refresh
'   fechadepend
'   tbdepend.Open "select * from pesqdepcodsoc ('0')", BancoSQL
'   Set griddepend.DataSource = tbdepend
'   griddepend.Refresh
End Sub

Private Sub griddepend_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskdep.PromptInclude = False
      mskdep = ""
      mskdep = tbdepend!seqdep
      txtdepend = Trim(tbdepend!nome)
   ElseIf KeyCode = vbKeyEscape Then
      mskdep.PromptInclude = False
      mskdep = ""
      txtdepend = ""
   End If
End Sub

Private Sub mskcodsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And mskcodsocio <> " -    " Then
      mskcodsocio.PromptInclude = False
      fechasocios
      tbsocios.Open "select * from pesqsoccod ('" & mskcodsocio & "')", BancoSQL
      If Not tbsocios.EOF Then If Not IsNull(tbsocios!nome) Then txtnome = Trim(tbsocios!nome)
      fechadepend
      tbdepend.Open "select * from pesqdepcodsoc ('" & mskcodsocio & "')", BancoSQL
      mskcodsocio.PromptInclude = True
      If Not tbdepend.EOF Then
         Set griddepend.DataSource = tbdepend
         griddepend.Refresh
      End If
      mskdep.PromptInclude = False
      mskdep = ""
      txtdepend = ""
   End If
End Sub

Private Sub txtnome_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskcodsocio.PromptInclude = True
      If mskcodsocio = " -    " Then
         fechasocios
         tbsocios.Open "select * from pesqsocnome ('" & txtnome & "')", BancoSQL
         If Not tbsocios.EOF Then
            Set dbgridsocio.DataSource = tbsocios
            dbgridsocio.SetFocus
         End If
      End If
   End If
End Sub

Private Sub fechasocios()
   On Error GoTo sai
   tbsocios.Close
sai:
End Sub

Private Sub fechadepend()
   On Error GoTo sai
   tbdepend.Close
sai:
End Sub

Private Sub limpacampos()
   mskcodsocio.PromptInclude = True
   mskcodsocio.Mask = " -    "
   mskcodsocio.Mask = "#-####"
   txtnome = ""
   mskdep.PromptInclude = False
   mskdep = ""
   txtdepend = ""
   fechasocios
   tbsocios.Open "select * from pesqsoccod (0)", BancoSQL
   Set dbgridsocio.DataSource = tbsocios
   dbgridsocio.Refresh
   fechadepend
   tbdepend.Open "select * from pesqdepcodsoc ('0')", BancoSQL
   Set griddepend.DataSource = tbdepend
   griddepend.Refresh
   mskcodsocio.SetFocus
End Sub
