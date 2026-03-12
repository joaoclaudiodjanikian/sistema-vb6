VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmsocfotos 
   ClientHeight    =   5475
   ClientLeft      =   405
   ClientTop       =   2160
   ClientWidth     =   6990
   LinkTopic       =   "Form1"
   ScaleHeight     =   5475
   ScaleWidth      =   6990
   WindowState     =   2  'Maximized
   Begin MSDataGridLib.DataGrid dbgridsocio 
      Height          =   6015
      Left            =   2850
      TabIndex        =   11
      Top             =   945
      Visible         =   0   'False
      Width           =   7200
      _ExtentX        =   12700
      _ExtentY        =   10610
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      Appearance      =   0
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   2
      WrapCellPointer =   -1  'True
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
            ColumnWidth     =   1395,213
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   5295,118
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid griddatas 
      Height          =   1950
      Left            =   30
      TabIndex        =   12
      Top             =   5700
      Visible         =   0   'False
      Width           =   2010
      _ExtentX        =   3545
      _ExtentY        =   3440
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      Appearance      =   0
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   2
      WrapCellPointer =   -1  'True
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
      Caption         =   "DATAS"
      ColumnCount     =   1
      BeginProperty Column00 
         DataField       =   "data"
         Caption         =   "DATA"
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
            ColumnWidth     =   1604,976
         EndProperty
      EndProperty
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
      Height          =   285
      Left            =   2880
      MaxLength       =   210
      TabIndex        =   2
      ToolTipText     =   "ENTER pesquisa sócio titular, F1 pesquisa dependentes"
      Top             =   555
      Width           =   4770
   End
   Begin VB.CommandButton cmdfotos9a16 
      Caption         =   "    Fotos      9 a 16"
      Enabled         =   0   'False
      Height          =   540
      Left            =   2100
      TabIndex        =   6
      Top             =   6330
      Width           =   855
   End
   Begin VB.CommandButton cmdfotos1a8 
      Caption         =   "    Fotos     1 a 8"
      Enabled         =   0   'False
      Height          =   540
      Left            =   2100
      TabIndex        =   5
      Top             =   5715
      Width           =   855
   End
   Begin MSMask.MaskEdBox mskcartsocio 
      Height          =   300
      Left            =   15
      TabIndex        =   0
      Top             =   555
      Width           =   1365
      _ExtentX        =   2408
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
      Mask            =   "#-#####"
      PromptChar      =   " "
   End
   Begin MSMask.MaskEdBox mskcodsocio 
      Height          =   285
      Left            =   1605
      TabIndex        =   1
      Top             =   555
      Width           =   1050
      _ExtentX        =   1852
      _ExtentY        =   503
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
      Height          =   285
      Left            =   7770
      TabIndex        =   3
      Top             =   555
      Width           =   1050
      _ExtentX        =   1852
      _ExtentY        =   503
      _Version        =   393216
      Appearance      =   0
      BackColor       =   16382457
      ForeColor       =   10509827
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      PromptChar      =   " "
   End
   Begin MSMask.MaskEdBox mskdata 
      Height          =   375
      Left            =   9000
      TabIndex        =   13
      Top             =   480
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      Appearance      =   0
      BackColor       =   16382457
      ForeColor       =   10509827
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
      Format          =   "dd/mm/yyyy"
      Mask            =   "##/##/####"
      PromptChar      =   " "
   End
   Begin MSMask.MaskEdBox mskhoras 
      Height          =   375
      Left            =   10500
      TabIndex        =   14
      Top             =   480
      Width           =   1155
      _ExtentX        =   2037
      _ExtentY        =   661
      _Version        =   393216
      Appearance      =   0
      BackColor       =   16382457
      ForeColor       =   10509827
      MaxLength       =   8
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "hh:mm:ss"
      Mask            =   "##:##:##"
      PromptChar      =   " "
   End
   Begin VB.Image imgtitular 
      Height          =   4050
      Left            =   15
      Picture         =   "frmsocfotos.frx":0000
      Stretch         =   -1  'True
      Top             =   990
      Width           =   2865
   End
   Begin VB.Image imgdep1 
      Height          =   2670
      Left            =   3030
      Picture         =   "frmsocfotos.frx":565D
      Stretch         =   -1  'True
      Top             =   990
      Width           =   2085
   End
   Begin VB.Image imgdep2 
      Height          =   2670
      Left            =   5235
      Picture         =   "frmsocfotos.frx":ACBA
      Stretch         =   -1  'True
      Top             =   990
      Width           =   2085
   End
   Begin VB.Image imgdep3 
      Height          =   2670
      Left            =   7440
      Picture         =   "frmsocfotos.frx":10317
      Stretch         =   -1  'True
      Top             =   1005
      Width           =   2085
   End
   Begin VB.Image imgdep4 
      Height          =   2670
      Left            =   9630
      Picture         =   "frmsocfotos.frx":15974
      Stretch         =   -1  'True
      Top             =   990
      Width           =   2085
   End
   Begin VB.Image imgdep5 
      Height          =   2670
      Left            =   3030
      Picture         =   "frmsocfotos.frx":1AFD1
      Stretch         =   -1  'True
      Top             =   4275
      Width           =   2085
   End
   Begin VB.Image imgdep6 
      Height          =   2670
      Left            =   5235
      Picture         =   "frmsocfotos.frx":2062E
      Stretch         =   -1  'True
      Top             =   4275
      Width           =   2085
   End
   Begin VB.Image imgdep7 
      Height          =   2670
      Left            =   7440
      Picture         =   "frmsocfotos.frx":25C8B
      Stretch         =   -1  'True
      Top             =   4275
      Width           =   2085
   End
   Begin VB.Image imgdep8 
      Height          =   2670
      Left            =   9630
      Picture         =   "frmsocfotos.frx":2B2E8
      Stretch         =   -1  'True
      Top             =   4275
      Width           =   2085
   End
   Begin VB.Label lbldep1 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   3015
      TabIndex        =   24
      Top             =   3705
      Width           =   2130
      WordWrap        =   -1  'True
   End
   Begin VB.Label lbldep2 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   5220
      TabIndex        =   23
      Top             =   3690
      Width           =   2130
      WordWrap        =   -1  'True
   End
   Begin VB.Label lbldep3 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   7395
      TabIndex        =   22
      Top             =   3720
      Width           =   2130
      WordWrap        =   -1  'True
   End
   Begin VB.Label lbldep4 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   9600
      TabIndex        =   21
      Top             =   3705
      Width           =   2130
      WordWrap        =   -1  'True
   End
   Begin VB.Label lbldep5 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   3000
      TabIndex        =   20
      Top             =   6975
      Width           =   2130
      WordWrap        =   -1  'True
   End
   Begin VB.Label lbldep6 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   5205
      TabIndex        =   19
      Top             =   6960
      Width           =   2130
      WordWrap        =   -1  'True
   End
   Begin VB.Label lbldep7 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   7380
      TabIndex        =   18
      Top             =   6990
      Width           =   2130
      WordWrap        =   -1  'True
   End
   Begin VB.Label lbldep8 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   9585
      TabIndex        =   17
      Top             =   6960
      Width           =   2130
      WordWrap        =   -1  'True
   End
   Begin VB.Label lbltitular 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   75
      TabIndex        =   16
      Top             =   5100
      Width           =   2805
      WordWrap        =   -1  'True
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Entrada no clube"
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
      Left            =   9750
      TabIndex        =   15
      Top             =   270
      Width           =   1470
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Seq. dep"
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
      Left            =   7770
      TabIndex        =   10
      Top             =   360
      Width           =   780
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
      Left            =   2880
      TabIndex        =   9
      Top             =   345
      Width           =   495
   End
   Begin VB.Label Label1 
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
      Left            =   1590
      TabIndex        =   8
      Top             =   345
      Width           =   945
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cartão do sócio"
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
      Left            =   15
      TabIndex        =   7
      Top             =   345
      Width           =   1350
   End
   Begin VB.Label lblpend 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   67.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2085
      TabIndex        =   4
      Top             =   7635
      Visible         =   0   'False
      Width           =   9645
   End
   Begin VB.Image Image1 
      Height          =   9420
      Left            =   -45
      Picture         =   "frmsocfotos.frx":30945
      Stretch         =   -1  'True
      Top             =   -15
      Width           =   14280
   End
End
Attribute VB_Name = "frmsocfotos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbsocios As New ADODB.Recordset
Dim tbmenscarn As New ADODB.Recordset
Dim tbdivida As New ADODB.Recordset
Dim tbmenstit As New ADODB.Recordset
Dim tbmensal As New ADODB.Recordset
Dim tbdepend As New ADODB.Recordset
Dim tbsemcart As New ADODB.Recordset
Dim tbsocinad As New ADODB.Recordset
Dim tbsuspensao As New ADODB.Recordset
Dim tbsuspensao_quiosque As New ADODB.Recordset
Dim tbsuspensao_matesport As New ADODB.Recordset
Dim i As Integer
Dim wapertou1 As Boolean, wnenhum As Boolean, wdep As Boolean

Private Sub cmdfotos1a8_Click()
   wapertou1 = True
   limpaimagens
   mostradep
End Sub

Private Sub cmdfotos9a16_Click()
   wapertou1 = False
   limpaimagens
   mostradep
End Sub

Private Sub dbgridsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If wdep = False Then
         mskcartsocio.PromptInclude = False
         mskcartsocio = tbsocios!codsoc
         mskcartsocio.PromptInclude = True
         mskcodsocio.PromptInclude = False
         mskcodsocio = tbsocios!codsoc
         mskcodsocio.PromptInclude = True
         dbgridsocio.Visible = False
         verifsocio
      Else
         fechasocios
         tbsocios.Open "select * from pesqsoccod('" & tbdepend!codsoc & "')", BancoSQL
         If Not tbsocios.EOF Then
            mskcartsocio.PromptInclude = False
            mskcartsocio = tbsocios!codsoc
            mskcartsocio.PromptInclude = True
            mskcodsocio.PromptInclude = False
            mskcodsocio = tbsocios!codsoc
            mskcodsocio.PromptInclude = True
            dbgridsocio.Visible = False
            verifsocio
         End If
      End If
      If lblpend.BackColor <> 16777215 Then
         gravaent
      Else
         mskcodsocio.Mask = "      "
         mskcodsocio.Mask = "#-####"
         mskcartsocio.Mask = "      "
         mskcartsocio.Mask = "#-####"
         txtnome = ""
      End If
      mskcartsocio.SetFocus
   End If
End Sub

Private Sub Form_Load()
   mskdata = Format(Now, "dd/mm/yyyy")
   mskhoras = Format(Time, "hh:mm:ss")
End Sub

Private Sub imgdep1_Click()
   mskcodsocio.PromptInclude = False
   If mskcodsocio <> "" And lbldep1 <> "" Then
      fechadepend
      tbdepend.Open "select * from pesqdepnomecod ('" & lbldep1 & "', '" & mskcodsocio & "')", BancoSQL
      mostrasoc
   End If
End Sub

Private Sub imgdep2_Click()
   mskcodsocio.PromptInclude = False
   If mskcodsocio <> "" And lbldep2 <> "" Then
      fechadepend
      tbdepend.Open "select * from pesqdepnomecod ('" & lbldep2 & "', '" & mskcodsocio & "')", BancoSQL
      mostrasoc
   End If
End Sub

Private Sub imgdep3_Click()
   mskcodsocio.PromptInclude = False
   If mskcodsocio <> "" And lbldep3 <> "" Then
      fechadepend
      tbdepend.Open "select * from pesqdepnomecod ('" & lbldep3 & "', '" & mskcodsocio & "')", BancoSQL
      mostrasoc
   End If
End Sub

Private Sub imgdep4_Click()
   mskcodsocio.PromptInclude = False
   If mskcodsocio <> "" And lbldep4 <> "" Then
      fechadepend
      tbdepend.Open "select * from pesqdepnomecod ('" & lbldep4 & "', '" & mskcodsocio & "')", BancoSQL
      mostrasoc
   End If
End Sub

Private Sub imgdep5_Click()
   mskcodsocio.PromptInclude = False
   If mskcodsocio <> "" And lbldep5 <> "" Then
      fechadepend
      tbdepend.Open "select * from pesqdepnomecod ('" & lbldep5 & "', '" & mskcodsocio & "')", BancoSQL
      mostrasoc
   End If
End Sub

Private Sub imgdep6_Click()
   mskcodsocio.PromptInclude = False
   If mskcodsocio <> "" And lbldep6 <> "" Then
      fechadepend
      tbdepend.Open "select * from pesqdepnomecod ('" & lbldep6 & "', '" & mskcodsocio & "')", BancoSQL
      mostrasoc
   End If
End Sub

Private Sub imgdep7_Click()
   mskcodsocio.PromptInclude = False
   If mskcodsocio <> "" And lbldep7 <> "" Then
      fechadepend
      tbdepend.Open "select * from pesqdepnomecod ('" & lbldep7 & "', '" & mskcodsocio & "')", BancoSQL
      mostrasoc
   End If
End Sub

Private Sub imgdep8_Click()
   mskcodsocio.PromptInclude = False
   If mskcodsocio <> "" And lbldep8 <> "" Then
      fechadepend
      tbdepend.Open "select * from pesqdepnomecod ('" & lbldep8 & "', '" & mskcodsocio & "')", BancoSQL
      mostrasoc
   End If
End Sub

Private Sub imgtitular_Click()
   mskcodsocio.PromptInclude = False
   If mskcodsocio <> "" Then
      mskdep = ""
      mskdata.PromptInclude = True
      If wsemcart = True Then
         fechasemcart
         tbsemcart.Open "select * from pesqsemcartcoddepcs ('" & mskcodsocio & "', 0, 'S')", BancoSQL
      Else
         fechasemcart
         tbsemcart.Open "select * from pesqsemcartcoddepcs ('" & mskcodsocio & "', 0, 'N')", BancoSQL
      End If
      If Not tbsemcart.EOF Then
         Set griddatas.DataSource = tbsemcart
         griddatas.Visible = True
         griddatas.Refresh
      Else
         griddatas.Visible = False
      End If
      mskdata.SetFocus
   End If
End Sub

Private Sub mskcartsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And mskcartsocio <> " -     " Then
      mskcartsocio.PromptInclude = False
      mskcodsocio.PromptInclude = False
      mskcodsocio = Mid(mskcartsocio, 1, 5)
      mskcodsocio.PromptInclude = True
      mskcartsocio.PromptInclude = True
      verifsocio
      If lblpend.BackColor <> 16777215 Then
         gravaent
      Else
         mskcodsocio.Mask = "      "
         mskcodsocio.Mask = "#-####"
         mskcartsocio.Mask = "      "
         mskcartsocio.Mask = "#-####"
         txtnome = ""
      End If
   ElseIf KeyCode = vbKeyF1 Then
      mskcodsocio.Mask = "      "
      mskcodsocio.Mask = "#-####"
      txtnome = ""
      txtnome.SetFocus
   ElseIf KeyCode = vbKeyF2 Then
      If lblpend.BackColor = &HFF& Then
         mskcodsocio.PromptInclude = False
         If mskdep = "" Then
            fechasocinad
            tbsocinad.Open "select * from pesqsocinadcoddata ('" & mskcodsocio & "', '" & Format(mskdata, "yyyymm") & "')", BancoSQL
            If Not tbsocinad.EOF Then
               MsgBox "SOLICITAR PRESENÇA NA SECRETARIA", , "COUNTRY"
            Else
               fechasocinad
               tbsocinad.Open "select inserisocinad ('" & mskcodsocio & "', '" & Format(Now, "yyyy/mm/dd") & "', '" & Format(Time, "hh:mm:ss") & "', 0)", BancoSQL
            End If
         Else
            fechasocinad
            tbsocinad.Open "select * from pesqsocinadcoddepdata ('" & mskcodsocio & "', '" & mskdep & "', '" & Format(mskdata, "yyyymm") & "')", BancoSQL
            If Not tbsocinad.EOF Then
               MsgBox "SOLICITAR PRESENÇA NA SECRETARIA", , "COUNTRY"
            Else
               fechasocinad
               tbsocinad.Open "select inserisocinad ('" & mskcodsocio & "', '" & Format(Now, "yyyy/mm/dd") & "', '" & Format(Time, "hh:mm:ss") & "', '" & mskdep & "')", BancoSQL
            End If
         End If
      End If
   ElseIf KeyCode = vbKeyEscape Then
      mskcodsocio.Mask = "      "
      mskcodsocio.Mask = "#-####"
      txtnome = ""
      cmdfotos1a8.Enabled = False
      cmdfotos9a16.Enabled = False
      mskdata.PromptInclude = False
      mskdata = Format(Now, "dd/mm/yyyy")
      mskdata.PromptInclude = True
      mskhoras.PromptInclude = False
      mskhoras = Time
      mskhoras.PromptInclude = True
      lblpend.Visible = False
      imgtitular.Visible = True
      imgdep1.Visible = True
      imgdep2.Visible = True
      imgdep3.Visible = True
      imgdep4.Visible = True
      imgdep5.Visible = True
      imgdep6.Visible = True
      imgdep7.Visible = True
      imgdep8.Visible = True
      imgtitular = LoadPicture("aguia.jpg")
      lbltitular = ""
      lbltitular.BackStyle = 0
      limpaimagens
      mskdep = ""
      fechasemcart
      tbsemcart.Open "select * from pesqsemcartcod (0)", BancoSQL
      Set griddatas.DataSource = tbsemcart
      griddatas.Refresh
      griddatas.Visible = False
   End If
End Sub

Private Sub mskdata_GotFocus()
   mskdata.PromptInclude = False
   If mskdata = "" Then
      fechasemcart
      tbsemcart.Open "select * from pesqsemcartcod (0)", BancoSQL
      Set griddatas.DataSource = tbsemcart
      griddatas.Refresh
      griddatas.Visible = False
   End If
   mskdata.PromptInclude = True
End Sub

Private Sub mskdata_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskdata.PromptInclude = False
      If mskdata = "" Then
         mskdata.PromptInclude = True
         mskcodsocio.PromptInclude = False
         If mskdep = "" Then
            If wsemcart = True Then
               fechasemcart
               tbsemcart.Open "select * from pesqsemcartcoddepsc ('" & mskcodsocio & "', 0, 'S')", BancoSQL
            Else
               fechasemcart
               tbsemcart.Open "select * from pesqsemcartcoddepsc ('" & mskcodsocio & "', 0, 'N')", BancoSQL
            End If
         Else
            If wsemcart = True Then
               fechasemcart
               tbsemcart.Open "select * from pesqsemcartcoddepsc ('" & mskcodsocio & "', '" & mskdep & "', 'S')", BancoSQL
            Else
               fechasemcart
               tbsemcart.Open "select * from pesqsemcartcoddepsc ('" & mskcodsocio & "', '" & mskdep & "', 'N')", BancoSQL
            End If
         End If
         If Not tbsemcart.EOF Then
            Set griddatas.DataSource = tbsemcart
            griddatas.Refresh
            griddatas.Visible = True
         End If
      Else
         mskcodsocio.PromptInclude = False
         mskdata.PromptInclude = True
         If mskdep = "" Then
            If wsemcart = True Then
               fechasemcart
               tbsemcart.Open "select * from pesqsemcartcodscdata ('" & mskcodsocio & "', 'S', '" & Format(mskdata, "yyyy/mm/dd") & "')", BancoSQL
            Else
               fechasemcart
               tbsemcart.Open "select * from pesqsemcartcodscdata ('" & mskcodsocio & "', 'N', '" & Format(mskdata, "yyyy/mm/dd") & "')", BancoSQL
            End If
         Else
            If wsemcart = True Then
               fechasemcart
               tbsemcart.Open "select * from pesqsemcartcoddepscdata ('" & mskcodsocio & "', '" & mskdep & "', 'S', '" & Format(mskdata, "yyyy/mm/dd") & "')", BancoSQL
            Else
               fechasemcart
               tbsemcart.Open "select * from pesqsemcartcoddepscdata ('" & mskcodsocio & "', '" & mskdep & "', 'N', '" & Format(mskdata, "yyyy/mm/dd") & "')", BancoSQL
            End If
         End If
         mskhoras.SetFocus
      End If
   End If
End Sub

Private Sub mskhoras_KeyDown(KeyCode As Integer, Shift As Integer)
   Dim wsemcart
   If KeyCode = vbKeyReturn Then
      If mskhoras <> "  :  :  " Then
         If wsemcart = False Then
            wsemcart = "N"
         Else
            wsemcart = "S"
         End If
         If mskdep = "" Then mskdep = 0
         mskcodsocio.PromptInclude = False
         fechasemcart
         tbsemcart.Open "select inserisemcart ('" & mskcodsocio & "', '" & mskdep & "', '" & Format(mskdata, "yyyy/mm/dd") & "', '" & Format(mskhoras, "hh:mm:ss") & "', '" & wsemcart & "')", BancoSQL
         If mskdep = 0 Then
            If wsemcart = True Then
               fechasemcart
               tbsemcart.Open "select * from pesqsemcartcoddepcs ('" & mskcodsocio & "', 0, 'S')", BancoSQL
            Else
               fechasemcart
               tbsemcart.Open "select * from pesqsemcartcoddepcs ('" & mskcodsocio & "', 0, 'N')", BancoSQL
            End If
         Else
            If wsemcart = True Then
               fechasemcart
               tbsemcart.Open "select * from pesqsemcartcoddepcs ('" & mskcodsocio & "', '" & mskdep & "', 'S')", BancoSQL
            Else
               fechasemcart
               tbsemcart.Open "select * from pesqsemcartcoddepcs ('" & mskcodsocio & "', '" & mskdep & "', 'N')", BancoSQL
            End If
         End If
         mskcodsocio.PromptInclude = True
         If Not tbsemcart.EOF Then
            Set griddatas.DataSource = tbsemcart
            griddatas.Refresh
            griddatas.Visible = True
         End If
         mskcodsocio.PromptInclude = True
      End If
      mskcartsocio.SetFocus
   End If
End Sub

Private Sub txtnome_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If mskcodsocio = " -    " Or mskcodsocio = "" Then
         wdep = False
         fechasocios
         tbsocios.Open "select * from pesqsocnome ('" & txtnome & "')", BancoSQL
         If Not tbsocios.EOF Then
            Set dbgridsocio.DataSource = tbsocios
            dbgridsocio.Visible = True
            dbgridsocio.SetFocus
         End If
      End If
   ElseIf KeyCode = vbKeyF1 Then
      wdep = True
      fechadepend
      tbdepend.Open "select * from pesqdepnome ('" & txtnome & "')", BancoSQL
      If Not tbdepend.EOF Then
         Set dbgridsocio.DataSource = tbdepend
         dbgridsocio.Visible = True
         dbgridsocio.SetFocus
      End If
   End If
End Sub

Private Sub mostrasoc()
   mskdep = ""
   mskdep = tbdepend!seqdep
   mskdata.PromptInclude = True
   mskcodsocio.PromptInclude = False
   If wsemcart = True Then
      fechasemcart
      tbsemcart.Open "select * from pesqsemcartcoddepcs ('" & mskcodsocio & "', '" & mskdep & "', 'S')", BancoSQL
   Else
      fechasemcart
      tbsemcart.Open "select * from pesqsemcartcoddepcs ('" & mskcodsocio & "', '" & mskdep & "', 'N')", BancoSQL
   End If
   If Not tbsemcart.EOF Then
      Set griddatas.DataSource = tbsemcart
      griddatas.Visible = True
      griddatas.Refresh
   Else
      griddatas.Visible = False
   End If
   mskdata.SetFocus
End Sub

Private Sub mostratit()
   On Error GoTo errotit
   mskcodsocio.PromptInclude = False
   imgtitular.Picture = LoadPicture(mskcodsocio + ".jpg")
errotit:
   fechasuspensao
   tbsuspensao.Open "select * from suspensao where codsoc = '" & mskcodsocio & "' and coddep = 0 and " _
                  & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                  & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
   If Not tbsuspensao.EOF Then
      lbltitular.BackStyle = 1
      lbltitular.BackColor = &HFF&
   Else
      fechasuspensao_quiosque
      tbsuspensao_quiosque.Open "select * from suspensao_quiosque where codsoc = '" & mskcodsocio & "' and coddep = 0 and " _
                     & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                     & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
      If Not tbsuspensao_quiosque.EOF Then
         lbltitular.BackStyle = 1
         lbltitular.BackColor = &H3ABCDC
      Else
         fechasuspensao_matesport
         tbsuspensao_matesport.Open "select * from suspensao_matesport where codsoc = '" & mskcodsocio & "' and coddep = 0 and " _
                        & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                        & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
         If Not tbsuspensao_matesport.EOF Then
            lbltitular.BackStyle = 1
            lbltitular.BackColor = &HC00000
         End If
      End If
   End If
End Sub

Private Sub mostradep()
   mskcodsocio.PromptInclude = False
   fechadepend
   tbdepend.Open "select * from pesqdepfotoscodsoc ('" & mskcodsocio & "')", BancoSQL
   If Not tbdepend.EOF Then
      If wapertou1 = True And wnenhum = False Then
         mostrade1a8
      ElseIf wapertou1 = False And wnenhum = False Then
         mostrade9a16
      Else
         wapertou1 = True
         mostrade1a8
      End If
   End If
   mskcodsocio.PromptInclude = True
End Sub

Private Sub mostradep1()
   On Error GoTo errodep1
   mskcodsocio.PromptInclude = False
   If wapertou1 = True Then
      imgdep1 = LoadPicture(mskcodsocio + Trim(tbdepend!wfoto1) + ".jpg")
      lbldep1 = Trim(tbdepend!wnome1)
      suspensao1
   Else
      imgdep1 = LoadPicture(mskcodsocio + Trim(tbdepend!wfoto9) + ".jpg")
      lbldep1 = Trim(tbdepend!wnome9)
      suspensao9
   End If
   Exit Sub
errodep1:
   If wapertou1 = True Then
      If Not IsNull(tbdepend!wnome1) Then lbldep1 = Trim(tbdepend!wnome1)
      suspensao1
   Else
      If Not IsNull(tbdepend!wnome9) Then lbldep1 = Trim(tbdepend!wnome9)
      suspensao9
   End If
End Sub

Private Sub mostradep2()
   On Error GoTo errodep2
   mskcodsocio.PromptInclude = False
   If wapertou1 = True Then
      imgdep2 = LoadPicture(mskcodsocio + Trim(tbdepend!wfoto2) + ".jpg")
      lbldep2 = Trim(tbdepend!wnome2)
      suspensao2
   Else
      imgdep2 = LoadPicture(mskcodsocio + Trim(tbdepend!wfoto10) + ".jpg")
      lbldep2 = Trim(tbdepend!wnome10)
      suspensao10
   End If
   Exit Sub
errodep2:
   If wapertou1 = True Then
      If Not IsNull(tbdepend!wnome2) Then lbldep2 = Trim(tbdepend!wnome2)
      suspensao2
   Else
      If Not IsNull(tbdepend!wnome10) Then lbldep2 = Trim(tbdepend!wnome10)
      suspensao10
   End If
End Sub
Private Sub mostradep3()
   On Error GoTo errodep3
   mskcodsocio.PromptInclude = False
   If wapertou1 = True Then
      imgdep3 = LoadPicture(mskcodsocio + Trim(tbdepend!wfoto3) + ".jpg")
      lbldep3 = Trim(tbdepend!wnome3)
      suspensao3
   Else
      imgdep3 = LoadPicture(mskcodsocio + Trim(tbdepend!wfoto11) + ".jpg")
      lbldep3 = Trim(tbdepend!wnome11)
      suspensao11
   End If
   Exit Sub
errodep3:
   If wapertou1 = True Then
      If Not IsNull(tbdepend!wnome3) Then lbldep3 = Trim(tbdepend!wnome3)
      suspensao3
   Else
      If Not IsNull(tbdepend!wnome11) Then lbldep3 = Trim(tbdepend!wnome11)
      suspensao11
   End If
End Sub
Private Sub mostradep4()
   On Error GoTo errodep4
   mskcodsocio.PromptInclude = False
   If wapertou1 = True Then
      imgdep4 = LoadPicture(mskcodsocio + Trim(tbdepend!wfoto4) + ".jpg")
      lbldep4 = Trim(tbdepend!wnome4)
      suspensao4
   Else
      imgdep4 = LoadPicture(mskcodsocio + Trim(tbdepend!wfoto12) + ".jpg")
      lbldep4 = Trim(tbdepend!wnome12)
      suspensao12
   End If
   Exit Sub
errodep4:
   If wapertou1 = True Then
      If Not IsNull(tbdepend!wnome4) Then lbldep4 = Trim(tbdepend!wnome4)
      suspensao4
   Else
      If Not IsNull(tbdepend!wnome12) Then lbldep4 = Trim(tbdepend!wnome12)
      suspensao12
   End If
End Sub
Private Sub mostradep5()
   On Error GoTo errodep5
   mskcodsocio.PromptInclude = False
   If wapertou1 = True Then
      imgdep5 = LoadPicture(mskcodsocio + Trim(tbdepend!wfoto5) + ".jpg")
      lbldep5 = Trim(tbdepend!wnome5)
      suspensao5
   Else
      imgdep5 = LoadPicture(mskcodsocio + Trim(tbdepend!wfoto13) + ".jpg")
      lbldep5 = Trim(tbdepend!wnome13)
      suspensao13
   End If
   Exit Sub
errodep5:
   If wapertou1 = True Then
      If Not IsNull(tbdepend!wnome5) Then lbldep5 = Trim(tbdepend!wnome5)
      suspensao5
   Else
      If Not IsNull(tbdepend!wnome13) Then lbldep5 = Trim(tbdepend!wnome13)
      suspensao3
   End If
End Sub
Private Sub mostradep6()
   On Error GoTo errodep6
   mskcodsocio.PromptInclude = False
   If wapertou1 = True Then
      imgdep6 = LoadPicture(mskcodsocio + Trim(tbdepend!wfoto6) + ".jpg")
      lbldep6 = Trim(tbdepend!wnome6)
      suspensao6
   Else
      imgdep6 = LoadPicture(mskcodsocio + Trim(tbdepend!wfoto14) + ".jpg")
      lbldep6 = Trim(tbdepend!wnome14)
      suspensao14
   End If
   Exit Sub
errodep6:
   If wapertou1 = True Then
      If Not IsNull(tbdepend!wnome6) Then lbldep6 = Trim(tbdepend!wnome6)
      suspensao6
   Else
      If Not IsNull(tbdepend!wnome14) Then lbldep6 = Trim(tbdepend!wnome14)
      suspensao14
   End If
End Sub
Private Sub mostradep7()
   On Error GoTo errodep7
   mskcodsocio.PromptInclude = False
   If wapertou1 = True Then
      imgdep7 = LoadPicture(mskcodsocio + Trim(tbdepend!wfoto7) + ".jpg")
      lbldep7 = Trim(tbdepend!wnome7)
      suspensao7
   Else
      imgdep7 = LoadPicture(mskcodsocio + Trim(tbdepend!wfoto15) + ".jpg")
      lbldep7 = Trim(tbdepend!wnome15)
      suspensao15
   End If
   Exit Sub
errodep7:
   If wapertou1 = True Then
      If Not IsNull(tbdepend!wnome7) Then lbldep7 = Trim(tbdepend!wnome7)
      suspensao7
   Else
      If Not IsNull(tbdepend!wnome15) Then lbldep7 = Trim(tbdepend!wnome15)
      suspensao15
   End If
End Sub
Private Sub mostradep8()
   On Error GoTo errodep8
   mskcodsocio.PromptInclude = False
   If wapertou1 = True Then
      imgdep8 = LoadPicture(mskcodsocio + Trim(tbdepend!wfoto8) + ".jpg")
      lbldep8 = Trim(tbdepend!wnome8)
      suspensao8
   Else
      imgdep8 = LoadPicture(mskcodsocio + Trim(tbdepend!wfoto16) + ".jpg")
      lbldep8 = Trim(tbdepend!wnome16)
      suspensao16
   End If
   Exit Sub
errodep8:
   If wapertou1 = True Then
      If Not IsNull(tbdepend!wnome8) Then lbldep8 = Trim(tbdepend!wnome8)
      suspensao8
   Else
      If Not IsNull(tbdepend!wnome16) Then lbldep8 = Trim(tbdepend!wnome16)
      suspensao16
   End If
End Sub

Private Sub verificasocio()
   mskcodsocio.PromptInclude = False
   mskcodsocio = tbsocios!codsoc
   If Not IsNull(tbsocios!nome) Then txtnome = Trim(tbsocios!nome)
   fechamenscarn
   tbmenscarn.Open "select * from pesqmenscarncddtvdt ('" & mskcodsocio & "', '" & Format(Date, "yyyymm") & "')", BancoSQL
   fechadivida
   tbdivida.Open "select * from pesqdivcddtvdt ('" & mskcodsocio & "', '" & Format(Date, "yyyymm") & "')", BancoSQL
   fechamenstit
   tbmenstit.Open "select * from pesqmenstitcoddtvmdt ('" & mskcodsocio & "', '" & Format(Date, "yyyymm") & "')", BancoSQL
   If Not tbmenscarn.EOF Or Not tbdivida.EOF Or Not tbmenstit.EOF Then
      If Not tbmenscarn.EOF Then
         tbmenscarn.MoveLast
         If tbmenscarn.RecordCount > 1 Then
            lblpend.Visible = True
            lblpend.BackColor = &HFF&
            mostratit
            lbltitular = Trim(tbsocios!nome)
            Exit Sub
         Else
            lblpend.Visible = True
            lblpend.BackColor = &HFFFF&
         End If
      End If
      If Not tbdivida.EOF Then
         tbdivida.MoveLast
         If tbdivida.RecordCount > 1 Then
            lblpend.Visible = True
            lblpend.BackColor = &HFF&
            mostratit
            lbltitular = Trim(tbsocios!nome)
            Exit Sub
         Else
            lblpend.Visible = True
            lblpend.BackColor = &HFFFF&
         End If
      End If
      If Not tbmenstit.EOF Then
         tbmenstit.MoveLast
         If tbmenstit.RecordCount > 1 Then
            lblpend.Visible = True
            lblpend.BackColor = &HFF&
            mostratit
            lbltitular = Trim(tbsocios!nome)
            Exit Sub
         Else
            lblpend.Visible = True
            lblpend.BackColor = &HFFFF&
         End If
      End If
   Else
      lblpend.Visible = True
      lblpend.BackColor = &HC000&
   End If
   mostratit
   lbltitular = Trim(tbsocios!nome)
End Sub

Private Sub verifsocio()
   limpacampos
   fechasemcart
   tbsemcart.Open "select * from pesqsemcartcod (0)", BancoSQL
   Set griddatas.DataSource = tbsemcart
   griddatas.Refresh
   griddatas.Visible = False
   If txtnome = "" Then
      mskcartsocio.PromptInclude = False
      fechasocios
      tbsocios.Open "select * from pesqsoccod ('" & Mid(mskcartsocio, 1, 5) & "')", BancoSQL
      mskcartsocio.PromptInclude = True
      If Not tbsocios.EOF Then
         cmdfotos1a8.Enabled = True
         cmdfotos9a16.Enabled = True
         wnenhum = True
         mostradep
         verificasocio
         mskcodsocio.PromptInclude = True
         mskdata = Format(Now, "dd/mm/yyyy")
         mskdep = ""
         mskdata.PromptInclude = True
         mskcartsocio.Mask = " -     "
         mskcartsocio.Mask = "#-#####"
         mskhoras.PromptInclude = False
         mskhoras = Format(Time, "hh:mm:ss")
         mskhoras.PromptInclude = True
      End If
   End If
End Sub

Private Sub mostrade1a8()
   mostradep1
   mostradep2
   mostradep3
   mostradep4
   mostradep5
   mostradep6
   mostradep7
   mostradep8
End Sub

Private Sub mostrade9a16()
   mostradep1
   mostradep2
   mostradep3
   mostradep4
   mostradep5
   mostradep6
   mostradep7
   mostradep8
End Sub

Private Sub fechamenscarn()
   On Error GoTo sai
   tbmenscarn.Close
sai:
End Sub

Private Sub fechamenstit()
   On Error GoTo sai
   tbmenstit.Close
sai:
End Sub

Private Sub fechadivida()
   On Error GoTo sai
   tbdivida.Close
sai:
End Sub

Private Sub fechasocios()
   On Error GoTo sai
   tbsocios.Close
sai:
End Sub

Private Sub fechamensal()
   On Error GoTo sai
   tbmensal.Close
sai:
End Sub

Private Sub fechasemcart()
   On Error GoTo sai
   tbsemcart.Close
sai:
End Sub

Private Sub fechadepend()
   On Error GoTo sai
   tbdepend.Close
sai:
End Sub

Private Sub fechasocinad()
   On Error GoTo sai
   tbsocinad.Close
sai:
End Sub

Private Sub limpacampos()
   lblpend.Visible = False
   imgtitular.Visible = True
   imgdep1.Visible = True
   imgdep2.Visible = True
   imgdep3.Visible = True
   imgdep4.Visible = True
   imgdep5.Visible = True
   imgdep6.Visible = True
   imgdep7.Visible = True
   imgdep8.Visible = True
   imgtitular = LoadPicture("aguia.jpg")
   lbltitular = ""
   lbltitular.BackStyle = 0
   limpaimagens
   txtnome = ""
   mskdep = ""
   mskdata.Mask = "  /  /    "
   mskdata.Mask = "##/##/####"
   mskhoras.Mask = "  :  :  "
   mskhoras.Mask = "##:##:##"
End Sub

Private Sub gravaent()
   Dim wsemcart
   If wsemcart = False Then
      wsemcart = "N"
   Else
      wsemcart = "S"
   End If
   If mskdep = "" Then mskdep = 0
   mskcodsocio.PromptInclude = False
   fechasemcart
   tbsemcart.Open "select inserisemcart ('" & mskcodsocio & "', '" & mskdep & "', '" & Format(mskdata, "yyyy/mm/dd") & "', '" & Format(mskhoras, "hh:mm:ss") & "', '" & wsemcart & "')", BancoSQL
   If mskdep = 0 Then
      If wsemcart = True Then
         fechasemcart
         tbsemcart.Open "select * from pesqsemcartcoddepcs ('" & mskcodsocio & "', 0, 'S')", BancoSQL
      Else
         fechasemcart
         tbsemcart.Open "select * from pesqsemcartcoddepcs ('" & mskcodsocio & "', 0, 'N')", BancoSQL
      End If
   Else
      If wsemcart = True Then
         fechasemcart
         tbsemcart.Open "select * from pesqsemcartcoddepcs ('" & mskcodsocio & "', '" & mskdep & "', 'S')", BancoSQL
      Else
         fechasemcart
         tbsemcart.Open "select * from pesqsemcartcoddepcs ('" & mskcodsocio & "', '" & mskdep & "', 'N')", BancoSQL
      End If
   End If
   mskcodsocio.PromptInclude = True
   If Not tbsemcart.EOF Then
      Set griddatas.DataSource = tbsemcart
      griddatas.Refresh
      griddatas.Visible = True
   End If
   mskcodsocio.PromptInclude = True
End Sub

Private Sub suspensao1()
   If Not IsNull(tbdepend!wfoto1) Then
      fechasuspensao
      tbsuspensao.Open "select * from suspensao where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto1 & "' and " _
                     & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                     & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
      If Not tbsuspensao.EOF Then
         lbldep1.BackStyle = 1
         lbldep1.BackColor = &HFF&
      Else
         fechasuspensao_quiosque
         tbsuspensao_quiosque.Open "select * from suspensao_quiosque where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto1 & "' and " _
                        & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                        & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
         If Not tbsuspensao_quiosque.EOF Then
            lbldep1.BackStyle = 1
            lbldep1.BackColor = &H3ABCDC
         Else
            fechasuspensao_matesport
            tbsuspensao_matesport.Open "select * from suspensao_matesport where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto1 & "' and " _
                           & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                           & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
            If Not tbsuspensao_matesport.EOF Then
               lbldep1.BackStyle = 1
               lbldep1.BackColor = &HC00000
            End If
         End If
      End If
   End If
End Sub

Private Sub suspensao2()
   If Not IsNull(tbdepend!wfoto2) Then
      fechasuspensao
      tbsuspensao.Open "select * from suspensao where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto2 & "' and " _
                     & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                     & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
      If Not tbsuspensao.EOF Then
         lbldep2.BackStyle = 1
         lbldep2.BackColor = &HFF&
      Else
         fechasuspensao_quiosque
         tbsuspensao_quiosque.Open "select * from suspensao_quiosque where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto2 & "' and " _
                        & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                        & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
         If Not tbsuspensao_quiosque.EOF Then
            lbldep2.BackStyle = 1
            lbldep2.BackColor = &H3ABCDC
         Else
            fechasuspensao_matesport
            tbsuspensao_matesport.Open "select * from suspensao_matesport where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto2 & "' and " _
                           & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                           & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
            If Not tbsuspensao_matesport.EOF Then
               lbldep2.BackStyle = 1
               lbldep2.BackColor = &HC00000
            End If
         End If
      End If
   End If
End Sub

Private Sub suspensao3()
   If Not IsNull(tbdepend!wfoto3) Then
      fechasuspensao
      tbsuspensao.Open "select * from suspensao where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto3 & "' and " _
                     & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                     & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
      If Not tbsuspensao.EOF Then
         lbldep3.BackStyle = 1
         lbldep3.BackColor = &HFF&
      Else
         fechasuspensao_quiosque
         tbsuspensao_quiosque.Open "select * from suspensao_quiosque where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto3 & "' and " _
                        & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                        & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
         If Not tbsuspensao_quiosque.EOF Then
            lbldep3.BackStyle = 1
            lbldep3.BackColor = &H3ABCDC
         Else
            fechasuspensao_matesport
            tbsuspensao_matesport.Open "select * from suspensao_matesport where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto3 & "' and " _
                           & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                           & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
            If Not tbsuspensao_matesport.EOF Then
               lbldep3.BackStyle = 1
               lbldep3.BackColor = &HC00000
            End If
         End If
      End If
   End If
End Sub

Private Sub suspensao4()
   If Not IsNull(tbdepend!wfoto4) Then
      fechasuspensao
      tbsuspensao.Open "select * from suspensao where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto4 & "' and " _
                     & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                     & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
      If Not tbsuspensao.EOF Then
         lbldep4.BackStyle = 1
         lbldep4.BackColor = &HFF&
      Else
         fechasuspensao_quiosque
         tbsuspensao_quiosque.Open "select * from suspensao_quiosque where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto4 & "' and " _
                        & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                        & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
         If Not tbsuspensao_quiosque.EOF Then
            lbldep4.BackStyle = 1
            lbldep4.BackColor = &H3ABCDC
         Else
            fechasuspensao_matesport
            tbsuspensao_matesport.Open "select * from suspensao_matesport where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto4 & "' and " _
                           & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                           & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
            If Not tbsuspensao_matesport.EOF Then
               lbldep4.BackStyle = 1
               lbldep4.BackColor = &HC00000
            End If
         End If
      End If
   End If
End Sub

Private Sub suspensao5()
   If Not IsNull(tbdepend!wfoto5) Then
      fechasuspensao
      tbsuspensao.Open "select * from suspensao where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto5 & "' and " _
                     & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                     & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
      If Not tbsuspensao.EOF Then
         lbldep5.BackStyle = 1
         lbldep5.BackColor = &HFF&
      Else
         fechasuspensao_quiosque
         tbsuspensao_quiosque.Open "select * from suspensao_quiosque where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto5 & "' and " _
                        & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                        & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
         If Not tbsuspensao_quiosque.EOF Then
            lbldep5.BackStyle = 1
            lbldep5.BackColor = &H3ABCDC
         Else
            fechasuspensao_matesport
            tbsuspensao_matesport.Open "select * from suspensao_matesport where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto5 & "' and " _
                           & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                           & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
            If Not tbsuspensao_matesport.EOF Then
               lbldep5.BackStyle = 1
               lbldep5.BackColor = &HC00000
            End If
         End If
      End If
   End If
End Sub

Private Sub suspensao6()
   If Not IsNull(tbdepend!wfoto6) Then
      fechasuspensao
      tbsuspensao.Open "select * from suspensao where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto6 & "' and " _
                     & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                     & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
      If Not tbsuspensao.EOF Then
         lbldep6.BackStyle = 1
         lbldep6.BackColor = &HFF&
      Else
         fechasuspensao_quiosque
         tbsuspensao_quiosque.Open "select * from suspensao_quiosque where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto6 & "' and " _
                        & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                        & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
         If Not tbsuspensao_quiosque.EOF Then
            lbldep6.BackStyle = 1
            lbldep6.BackColor = &H3ABCDC

         Else
            fechasuspensao_matesport
            tbsuspensao_matesport.Open "select * from suspensao_matesport where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto6 & "' and " _
                           & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                           & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
            If Not tbsuspensao_matesport.EOF Then
               lbldep6.BackStyle = 1
               lbldep6.BackColor = &HC00000
            End If
         End If
      End If
   End If
End Sub

Private Sub suspensao7()
   If Not IsNull(tbdepend!wfoto7) Then
      fechasuspensao
      tbsuspensao.Open "select * from suspensao where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto7 & "' and " _
                     & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                     & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
      If Not tbsuspensao.EOF Then
         lbldep7.BackStyle = 1
         lbldep7.BackColor = &HFF&
      Else
         fechasuspensao_quiosque
         tbsuspensao_quiosque.Open "select * from suspensao_quiosque where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto7 & "' and " _
                        & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                        & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
         If Not tbsuspensao_quiosque.EOF Then
            lbldep7.BackStyle = 1
            lbldep7.BackColor = &H3ABCDC
         Else
            fechasuspensao_matesport
            tbsuspensao_matesport.Open "select * from suspensao_matesport where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto7 & "' and " _
                           & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                           & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
            If Not tbsuspensao_matesport.EOF Then
               lbldep7.BackStyle = 1
               lbldep7.BackColor = &HC00000
            End If
         End If
      End If
   End If
End Sub

Private Sub suspensao8()
   If Not IsNull(tbdepend!wfoto8) Then
      fechasuspensao
      tbsuspensao.Open "select * from suspensao where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto8 & "' and " _
                     & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                     & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
      If Not tbsuspensao.EOF Then
         lbldep8.BackStyle = 1
         lbldep8.BackColor = &HFF&
      Else
         fechasuspensao_quiosque
         tbsuspensao_quiosque.Open "select * from suspensao_quiosque where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto8 & "' and " _
                        & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                        & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
         If Not tbsuspensao_quiosque.EOF Then
            lbldep8.BackStyle = 1
            lbldep8.BackColor = &H3ABCDC
         Else
            fechasuspensao_matesport
            tbsuspensao_matesport.Open "select * from suspensao_matesport where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto8 & "' and " _
                           & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                           & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
            If Not tbsuspensao_matesport.EOF Then
               lbldep8.BackStyle = 1
               lbldep8.BackColor = &HC00000
            End If
         End If
      End If
   End If
End Sub

Private Sub suspensao9()
   If Not IsNull(tbdepend!wfoto9) Then
      fechasuspensao
      tbsuspensao.Open "select * from suspensao where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto9 & "' and " _
                     & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                     & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
      If Not tbsuspensao.EOF Then
         lbldep1.BackStyle = 1
         lbldep1.BackColor = &HFF&
      Else
         fechasuspensao_quiosque
         tbsuspensao_quiosque.Open "select * from suspensao_quiosque where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto9 & "' and " _
                        & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                        & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
         If Not tbsuspensao_quiosque.EOF Then
            lbldep1.BackStyle = 1
            lbldep1.BackColor = &H3ABCDC
         Else
            fechasuspensao_matesport
            tbsuspensao_matesport.Open "select * from suspensao_matesport where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto9 & "' and " _
                           & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                           & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
            If Not tbsuspensao_matesport.EOF Then
               lbldep1.BackStyle = 1
               lbldep1.BackColor = &HC00000
            End If
         End If
      End If
   End If
End Sub

Private Sub suspensao10()
   If Not IsNull(tbdepend!wfoto10) Then
      fechasuspensao
      tbsuspensao.Open "select * from suspensao where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto10 & "' and " _
                     & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                     & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
      If Not tbsuspensao.EOF Then
         lbldep2.BackStyle = 1
         lbldep2.BackColor = &HFF&
      Else
         fechasuspensao_quiosque
         tbsuspensao_quiosque.Open "select * from suspensao_quiosque where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto10 & "' and " _
                        & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                        & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
         If Not tbsuspensao_quiosque.EOF Then
            lbldep2.BackStyle = 1
            lbldep2.BackColor = &H3ABCDC
         Else
            fechasuspensao_matesport
            tbsuspensao_matesport.Open "select * from suspensao_matesport where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto10 & "' and " _
                           & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                           & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
            If Not tbsuspensao_matesport.EOF Then
               lbldep2.BackStyle = 1
               lbldep2.BackColor = &HC00000
            End If
         End If
      End If
   End If
End Sub

Private Sub suspensao11()
   If Not IsNull(tbdepend!wfoto11) Then
      fechasuspensao
      tbsuspensao.Open "select * from suspensao where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto11 & "' and " _
                     & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                     & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
      If Not tbsuspensao.EOF Then
         lbldep3.BackStyle = 1
         lbldep3.BackColor = &HFF&
      Else
         fechasuspensao_quiosque
         tbsuspensao_quiosque.Open "select * from suspensao_quiosque where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto11 & "' and " _
                        & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                        & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
         If Not tbsuspensao_quiosque.EOF Then
            lbldep3.BackStyle = 1
            lbldep3.BackColor = &H3ABCDC
         Else
            fechasuspensao_matesport
            tbsuspensao_matesport.Open "select * from suspensao_matesport where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto11 & "' and " _
                           & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                           & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
            If Not tbsuspensao_matesport.EOF Then
               lbldep3.BackStyle = 1
               lbldep3.BackColor = &HC00000
            End If
         End If
      End If
   End If
End Sub

Private Sub suspensao12()
   If Not IsNull(tbdepend!wfoto12) Then
      fechasuspensao
      tbsuspensao.Open "select * from suspensao where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto12 & "' and " _
                     & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                     & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
      If Not tbsuspensao.EOF Then
         lbldep4.BackStyle = 1
         lbldep4.BackColor = &HFF&
      Else
         fechasuspensao_quiosque
         tbsuspensao_quiosque.Open "select * from suspensao_quiosque where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto12 & "' and " _
                        & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                        & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
         If Not tbsuspensao_quiosque.EOF Then
            lbldep4.BackStyle = 1
            lbldep4.BackColor = &H3ABCDC
         Else
            fechasuspensao_matesport
            tbsuspensao_matesport.Open "select * from suspensao_matesport where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto12 & "' and " _
                           & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                           & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
            If Not tbsuspensao_matesport.EOF Then
               lbldep4.BackStyle = 1
               lbldep4.BackColor = &HC00000
            End If
         End If
      End If
   End If
End Sub

Private Sub suspensao13()
   If Not IsNull(tbdepend!wfoto13) Then
      fechasuspensao
      tbsuspensao.Open "select * from suspensao where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto13 & "' and " _
                     & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                     & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
      If Not tbsuspensao.EOF Then
         lbldep5.BackStyle = 1
         lbldep5.BackColor = &HFF&
      Else
         fechasuspensao_quiosque
         tbsuspensao_quiosque.Open "select * from suspensao_quiosque where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto13 & "' and " _
                        & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                        & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
         If Not tbsuspensao_quiosque.EOF Then
            lbldep5.BackStyle = 1
            lbldep5.BackColor = &H3ABCDC
         Else
            fechasuspensao_matesport
            tbsuspensao_matesport.Open "select * from suspensao_matesport where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto13 & "' and " _
                           & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                           & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
            If Not tbsuspensao_matesport.EOF Then
               lbldep5.BackStyle = 1
               lbldep5.BackColor = &HC00000
            End If
         End If
      End If
   End If
End Sub

Private Sub suspensao14()
   If Not IsNull(tbdepend!wfoto14) Then
      fechasuspensao
      tbsuspensao.Open "select * from suspensao where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto14 & "' and " _
                     & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                     & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
      If Not tbsuspensao.EOF Then
         lbldep6.BackStyle = 1
         lbldep6.BackColor = &HFF&
      Else
         fechasuspensao_quiosque
         tbsuspensao_quiosque.Open "select * from suspensao_quiosque where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto14 & "' and " _
                        & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                        & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
         If Not tbsuspensao_quiosque.EOF Then
            lbldep6.BackStyle = 1
            lbldep6.BackColor = &H3ABCDC
         Else
            fechasuspensao_matesport
            tbsuspensao_matesport.Open "select * from suspensao_matesport where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto14 & "' and " _
                           & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                           & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
            If Not tbsuspensao_matesport.EOF Then
               lbldep6.BackStyle = 1
               lbldep6.BackColor = &HC00000
            End If
         End If
      End If
   End If
End Sub

Private Sub suspensao15()
   If Not IsNull(tbdepend!wfoto15) Then
      fechasuspensao
      tbsuspensao.Open "select * from suspensao where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto15 & "' and " _
                     & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                     & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
      If Not tbsuspensao.EOF Then
         lbldep7.BackStyle = 1
         lbldep7.BackColor = &HFF&
      Else
         fechasuspensao_quiosque
         tbsuspensao_quiosque.Open "select * from suspensao_quiosque where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto15 & "' and " _
                        & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                        & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
         If Not tbsuspensao_quiosque.EOF Then
            lbldep7.BackStyle = 1
            lbldep7.BackColor = &H3ABCDC
         Else
            fechasuspensao_matesport
            tbsuspensao_matesport.Open "select * from suspensao_matesport where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto15 & "' and " _
                           & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                           & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
            If Not tbsuspensao_matesport.EOF Then
               lbldep7.BackStyle = 1
               lbldep7.BackColor = &HC00000
            End If
         End If
      End If
   End If
End Sub

Private Sub suspensao16()
   If Not IsNull(tbdepend!wfoto16) Then
      fechasuspensao
      tbsuspensao.Open "select * from suspensao where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto16 & "' and " _
                     & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                     & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
      If Not tbsuspensao.EOF Then
         lbldep8.BackStyle = 1
         lbldep8.BackColor = &HFF&
      Else
         fechasuspensao_quiosque
         tbsuspensao_quiosque.Open "select * from suspensao_quiosque where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto16 & "' and " _
                        & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                        & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
         If Not tbsuspensao_quiosque.EOF Then
            lbldep8.BackStyle = 1
            lbldep8.BackColor = &H3ABCDC
         Else
            fechasuspensao_matesport
            tbsuspensao_matesport.Open "select * from suspensao_matesport where codsoc = '" & mskcodsocio & "' and coddep = '" & tbdepend!wfoto16 & "' and " _
                           & "cast(datafim as date) >= '" & Format(Now, "yyyy/mm/dd") & "' and " _
                           & "cast(dataini as date) <= '" & Format(Now, "yyyy/mm/dd") & "'", BancoSQL
            If Not tbsuspensao_matesport.EOF Then
               lbldep8.BackStyle = 1
               lbldep8.BackColor = &HC00000
            End If
         End If
      End If
   End If
End Sub

Private Sub fechasuspensao()
   On Error GoTo sai
   tbsuspensao.Close
sai:
End Sub

Private Sub fechasuspensao_quiosque()
   On Error GoTo sai
   tbsuspensao_quiosque.Close
sai:
End Sub

Private Sub fechasuspensao_matesport()
   On Error GoTo sai
   tbsuspensao_matesport.Close
sai:
End Sub

Private Sub limpaimagens()
   wnenhum = False
   imgdep1 = LoadPicture("aguia.jpg")
   imgdep2 = LoadPicture("aguia.jpg")
   imgdep3 = LoadPicture("aguia.jpg")
   imgdep4 = LoadPicture("aguia.jpg")
   imgdep5 = LoadPicture("aguia.jpg")
   imgdep6 = LoadPicture("aguia.jpg")
   imgdep7 = LoadPicture("aguia.jpg")
   imgdep8 = LoadPicture("aguia.jpg")
   lbldep1 = ""
   lbldep2 = ""
   lbldep3 = ""
   lbldep4 = ""
   lbldep5 = ""
   lbldep6 = ""
   lbldep7 = ""
   lbldep8 = ""
   lbldep1.BackStyle = 0
   lbldep2.BackStyle = 0
   lbldep3.BackStyle = 0
   lbldep4.BackStyle = 0
   lbldep5.BackStyle = 0
   lbldep6.BackStyle = 0
   lbldep7.BackStyle = 0
   lbldep8.BackStyle = 0
End Sub
