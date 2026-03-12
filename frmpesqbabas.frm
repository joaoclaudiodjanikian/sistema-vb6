VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmpesqbabas 
   Caption         =   "Entrada de Babás no clube"
   ClientHeight    =   7500
   ClientLeft      =   3945
   ClientTop       =   1935
   ClientWidth     =   6585
   LinkTopic       =   "Form1"
   Picture         =   "frmpesqbabas.frx":0000
   ScaleHeight     =   7500
   ScaleWidth      =   6585
   WindowState     =   2  'Maximized
   Begin MSDataGridLib.DataGrid dbgridbaba 
      Height          =   5025
      Left            =   5295
      TabIndex        =   19
      Top             =   975
      Visible         =   0   'False
      Width           =   8145
      _ExtentX        =   14367
      _ExtentY        =   8864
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
      Caption         =   "TABELA DE BABÁS"
      ColumnCount     =   3
      BeginProperty Column00 
         DataField       =   "nomebaba"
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
      BeginProperty Column01 
         DataField       =   "dataini"
         Caption         =   "DATA INÍCIO"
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
      BeginProperty Column02 
         DataField       =   "datafim"
         Caption         =   "DATA FINAL"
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
         MarqueeStyle    =   3
         AllowRowSizing  =   0   'False
         AllowSizing     =   0   'False
         BeginProperty Column00 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   5279,812
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
         EndProperty
      EndProperty
   End
   Begin VB.TextBox txtbaba 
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
      Left            =   7815
      MaxLength       =   210
      TabIndex        =   3
      Top             =   570
      Width           =   4770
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
      Left            =   2925
      MaxLength       =   210
      TabIndex        =   2
      Top             =   570
      Width           =   4770
   End
   Begin MSDataGridLib.DataGrid dbgridsocio 
      Height          =   6015
      Left            =   5295
      TabIndex        =   4
      Top             =   975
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
   Begin MSMask.MaskEdBox mskcartsocio 
      Height          =   300
      Left            =   60
      TabIndex        =   0
      Top             =   570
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
      Left            =   1650
      TabIndex        =   1
      Top             =   570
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
   Begin MSDataGridLib.DataGrid griddatas 
      Height          =   3510
      Left            =   90
      TabIndex        =   20
      Top             =   5865
      Visible         =   0   'False
      Width           =   3690
      _ExtentX        =   6509
      _ExtentY        =   6191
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
      ColumnCount     =   2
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
      BeginProperty Column01 
         DataField       =   "horas"
         Caption         =   "HORÁRIO"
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
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
         EndProperty
      EndProperty
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Nome da babá"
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
      Left            =   7815
      TabIndex        =   18
      Top             =   360
      Width           =   1230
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
      Left            =   4140
      TabIndex        =   17
      Top             =   7605
      Visible         =   0   'False
      Width           =   9855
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
      Left            =   60
      TabIndex        =   16
      Top             =   360
      Width           =   1350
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
      Left            =   1635
      TabIndex        =   15
      Top             =   360
      Width           =   945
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
      Left            =   2925
      TabIndex        =   14
      Top             =   360
      Width           =   495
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
      Left            =   120
      TabIndex        =   13
      Top             =   5115
      Width           =   2805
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
      Left            =   9630
      TabIndex        =   12
      Top             =   6990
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
      Left            =   7425
      TabIndex        =   11
      Top             =   7005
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
      Left            =   5250
      TabIndex        =   10
      Top             =   6975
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
      Left            =   3045
      TabIndex        =   9
      Top             =   6990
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
      Left            =   9645
      TabIndex        =   8
      Top             =   3720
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
      Left            =   7440
      TabIndex        =   7
      Top             =   3735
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
      Left            =   5265
      TabIndex        =   6
      Top             =   3705
      Width           =   2130
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblbaba 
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
      Left            =   3060
      TabIndex        =   5
      Top             =   3720
      Width           =   2100
      WordWrap        =   -1  'True
   End
   Begin VB.Image imgbaba 
      Height          =   2670
      Left            =   3075
      Picture         =   "frmpesqbabas.frx":0C42
      Stretch         =   -1  'True
      Top             =   1005
      Width           =   2085
   End
   Begin VB.Image imgtitular 
      Height          =   4050
      Left            =   60
      Picture         =   "frmpesqbabas.frx":629F
      Stretch         =   -1  'True
      Top             =   1005
      Width           =   2865
   End
   Begin VB.Image Image1 
      Height          =   9420
      Left            =   0
      Picture         =   "frmpesqbabas.frx":B8FC
      Stretch         =   -1  'True
      Top             =   0
      Width           =   14280
   End
End
Attribute VB_Name = "frmpesqbabas"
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
Dim tbsemcart As New ADODB.Recordset
Dim tbsocinad As New ADODB.Recordset
Dim tbbabas As New ADODB.Recordset
Dim i As Integer
Dim wapertou1 As Boolean, wnenhum As Boolean

Private Sub dbgridbaba_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If Not tbbabas.EOF Then
         txtbaba = Trim(tbbabas!nomebaba)
         vtexconv = "": removeacentos (IIf(Not IsNull(tbbabas!codbaba), tbbabas!codbaba, ""))
         On Error GoTo erro2
         imgbaba.Picture = LoadPicture(Replace(mskcodsocio, "-", "") + " - " + Replace(LCase(vtexconv), " ", "") + ".jpg")
         GoTo pula
erro2:
         imgbaba.Picture = LoadPicture("aguia.jpg")
pula:
         lblbaba = Trim(tbbabas!nomebaba)
         dbgridbaba.Visible = False
         If lblpend.BackColor <> 16777215 Then
         fechasemcart
         tbsemcart.Open "select * from pesqsemcartcoddepcsbaba ('" & Replace(mskcodsocio, "-", "") & "', 0, 'N')", BancoSQL
         If Not tbsemcart.EOF Then
            Set griddatas.DataSource = tbsemcart
            griddatas.Refresh
            griddatas.Visible = True
         End If
         If MsgBox("Confirma a entrada da Babá com o sócio", vbQuestion + vbYesNo, "Atenção") = vbYes Then
               gravaent
            End If
         Else
            mskcodsocio.Mask = "      "
            mskcodsocio.Mask = "#-####"
            mskcartsocio.Mask = "      "
            mskcartsocio.Mask = "#-####"
            txtnome = ""
         End If
      End If
   End If
End Sub

Private Sub dbgridsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskcartsocio.PromptInclude = False
      mskcartsocio = tbsocios!codsoc
      mskcartsocio.PromptInclude = True
      mskcodsocio.PromptInclude = False
      mskcodsocio = tbsocios!codsoc
      mskcodsocio.PromptInclude = True
      txtnome = Trim(tbsocios!nome)
      dbgridsocio.Visible = False
      verifsocio
   End If
End Sub

Private Sub imgtitular_Click()
   mskcodsocio.PromptInclude = False
   If mskcodsocio <> "" Then
      fechasemcart
      tbsemcart.Open "select * from pesqsemcartcoddepcs ('" & mskcodsocio & "', 0, 'N')", BancoSQL
      If Not tbsemcart.EOF Then
         Set griddatas.DataSource = tbsemcart
         griddatas.Visible = True
         griddatas.Refresh
      Else
         griddatas.Visible = False
      End If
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
      txtbaba.SetFocus
   ElseIf KeyCode = vbKeyF1 Then
      mskcodsocio.Mask = "      "
      mskcodsocio.Mask = "#-####"
      txtnome = ""
      txtnome.SetFocus
   ElseIf KeyCode = vbKeyF2 Then
      If lblpend.BackColor = &HFF& Then
         mskcodsocio.PromptInclude = False
         fechasocinad
         tbsocinad.Open "select * from pesqsocinadcoddata ('" & mskcodsocio & "', '" & Format(Now, "yyyymm") & "')", BancoSQL
         If Not tbsocinad.EOF Then
            MsgBox "SOLICITAR PRESENÇA NA SECRETARIA", , "COUNTRY"
         Else
            fechasocinad
            tbsocinad.Open "select inserisocinad ('" & mskcodsocio & "', '" & Format(Now, "yyyy/mm/dd") & "', '" & Format(Time, "hh:mm:ss") & "', 0)", BancoSQL
         End If
      End If
   ElseIf KeyCode = vbKeyEscape Then
      mskcodsocio.Mask = "      "
      mskcodsocio.Mask = "#-####"
      txtnome = ""
      txtbaba = ""
      lblpend.Visible = False
      imgtitular.Visible = True
      imgbaba.Visible = True
      imgtitular = LoadPicture("aguia.jpg")
      imgbaba = LoadPicture("aguia.jpg")
      lbltitular = ""
      lblbaba = ""
      fechasemcart
      tbsemcart.Open "select * from pesqsemcartcod (0)", BancoSQL
      Set griddatas.DataSource = tbsemcart
      griddatas.Refresh
      griddatas.Visible = False
   End If
End Sub


Private Sub txtbaba_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      fechababas
      tbbabas.Open "select * from babas where codsoc = '" & Replace(mskcodsocio, "-", "") & "' and to_ascii(nomebaba) ~* '" & txtbaba & "'", BancoSQL
      If Not tbbabas.EOF Then
         Set dbgridbaba.DataSource = tbbabas
         dbgridbaba.Visible = True
         dbgridbaba.SetFocus
      End If
   End If
End Sub

Private Sub txtnome_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If mskcodsocio = " -    " Or mskcodsocio = "" Then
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

Private Sub mostratit()
   On Error GoTo errotit
   mskcodsocio.PromptInclude = False
   imgtitular.Picture = LoadPicture(mskcodsocio + ".jpg")
   Exit Sub
errotit:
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

Private Sub fechababas()
   On Error GoTo sai
   tbbabas.Close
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
   imgbaba.Visible = True
   imgtitular = LoadPicture("aguia.jpg")
   imgbaba = LoadPicture("aguia.jpg")
   lbltitular = ""
   lblbaba = ""
   txtnome = ""
   txtbaba = ""
   fechasemcart
   tbsemcart.Open "select * from pesqsemcartcod (0)", BancoSQL
   Set griddatas.DataSource = tbsemcart
   griddatas.Refresh
   griddatas.Visible = False
End Sub

Private Sub gravaent()
   Dim wsemcart
   mskcodsocio.PromptInclude = False
   fechasemcart
   tbsemcart.Open "select inserisemcartbaba ('" & mskcodsocio & "', 0, '" & Format(Now, "yyyy/mm/dd") & "', '" & Format(Time, "hh:mm:ss") & "', 'N')", BancoSQL
   fechasemcart
   tbsemcart.Open "select * from pesqsemcartcoddepcsbaba ('" & mskcodsocio & "', 0, 'N')", BancoSQL
   mskcodsocio.PromptInclude = True
   If Not tbsemcart.EOF Then
      Set griddatas.DataSource = tbsemcart
      griddatas.Refresh
      griddatas.Visible = True
   End If
   mskcodsocio.PromptInclude = True
End Sub

Private Sub verifsocio()
   limpacampos
   fechasemcart
   tbsemcart.Open "select * from pesqsemcartcodbaba (0)", BancoSQL
   Set griddatas.DataSource = tbsemcart
   griddatas.Refresh
   griddatas.Visible = False
   If txtnome = "" Then
      mskcartsocio.PromptInclude = False
      fechasocios
      tbsocios.Open "select * from pesqsoccod ('" & Mid(mskcartsocio, 1, 5) & "')", BancoSQL
      mskcartsocio.PromptInclude = True
      If Not tbsocios.EOF Then
         verificasocio
         mskcodsocio.PromptInclude = True
         mskcartsocio.Mask = " -     "
         mskcartsocio.Mask = "#-#####"
      End If
   End If
End Sub

