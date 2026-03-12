VERSION 5.00
Object = "{0C8DE9F2-EAFC-44DF-A13F-B5A9B36ED780}#2.0#0"; "lvButton.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{D2618305-B2BB-11D2-925E-444553540000}#1.5#0"; "ReportX.ocx"
Begin VB.Form frmimptaxaper 
   Caption         =   "RELATÓRIO DE PAGAMENTOS DE TAXAS."
   ClientHeight    =   5160
   ClientLeft      =   2685
   ClientTop       =   2400
   ClientWidth     =   7200
   LinkTopic       =   "Form1"
   ScaleHeight     =   9.102
   ScaleMode       =   7  'Centimeter
   ScaleWidth      =   12.7
   Begin MSDataGridLib.DataGrid dbgridtaxas 
      Height          =   3060
      Left            =   1035
      TabIndex        =   24
      Top             =   1425
      Visible         =   0   'False
      Width           =   5190
      _ExtentX        =   9155
      _ExtentY        =   5398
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
      Caption         =   "TABELA DE TAXAS"
      ColumnCount     =   4
      BeginProperty Column00 
         DataField       =   "codtax"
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
         DataField       =   "descr"
         Caption         =   "DESCRIÇÃO"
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
         DataField       =   "valor"
         Caption         =   "VALOR"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   """R$ ""#.##0,00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "reserv"
         Caption         =   "RESERVA"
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
         EndProperty
         BeginProperty Column01 
            DividerStyle    =   6
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   7,064
         EndProperty
         BeginProperty Column02 
            DividerStyle    =   6
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
         EndProperty
         BeginProperty Column03 
            DividerStyle    =   6
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
         EndProperty
      EndProperty
   End
   Begin VB.TextBox txtdescricao 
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
      Left            =   2205
      MaxLength       =   30
      TabIndex        =   1
      Top             =   1065
      Width           =   3945
   End
   Begin VB.TextBox txtcodigo 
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
      Left            =   1050
      MaxLength       =   3
      TabIndex        =   0
      Top             =   1065
      Width           =   1050
   End
   Begin ReportX.ReportSection rptcabentsemcart 
      Height          =   2625
      Left            =   4170
      Top             =   5295
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   4630
      Tipo            =   2
      Begin ReportX.ReportField ReportField6 
         Height          =   240
         Left            =   9405
         TabIndex        =   27
         Top             =   1890
         Width           =   1890
         _ExtentX        =   3334
         _ExtentY        =   423
         Campo           =   "total"
         Formato         =   "Standard"
         Caption         =   ""
         TipoCampo       =   1
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField7 
         Height          =   240
         Left            =   7500
         TabIndex        =   28
         Top             =   1890
         Width           =   1890
         _ExtentX        =   3334
         _ExtentY        =   423
         Campo           =   "totalger"
         Formato         =   "Standard"
         Caption         =   ""
         TipoCampo       =   1
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   6975
         TabIndex        =   17
         Top             =   2370
         Width           =   1080
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Dt pagto"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   5775
         TabIndex        =   16
         Top             =   2370
         Width           =   960
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sócio"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   135
         TabIndex        =   15
         Top             =   2370
         Width           =   600
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "* * *  L I N S   C O U N T R Y   C L U B  * * *"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   2235
         TabIndex        =   14
         Top             =   435
         Width           =   7785
      End
      Begin VB.Label lbldata 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   675
         TabIndex        =   13
         Top             =   1215
         Width           =   120
      End
      Begin VB.Label lblhora 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   10395
         TabIndex        =   12
         Top             =   1215
         Width           =   120
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Relatório de taxas pagas por período"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   3990
         TabIndex        =   11
         Top             =   765
         Width           =   4335
      End
      Begin VB.Line Line1 
         BorderWidth     =   2
         X1              =   0
         X2              =   11450
         Y1              =   2610
         Y2              =   2610
      End
      Begin VB.Label lblperiodo 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   6090
         TabIndex        =   10
         Top             =   1095
         Width           =   135
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   10755
         TabIndex        =   9
         Top             =   2385
         Width           =   600
      End
   End
   Begin ReportX.ReportSection rptdetentsemcart 
      Height          =   300
      Left            =   4170
      Top             =   7905
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   529
      Begin ReportX.ReportField ReportField3 
         Height          =   240
         Left            =   5580
         TabIndex        =   5
         Top             =   30
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   423
         Campo           =   "dtpgto"
         Formato         =   "dd/mm/yyyy"
         Caption         =   ""
         TipoCampo       =   2
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField2 
         Height          =   240
         Left            =   1050
         TabIndex        =   6
         Top             =   30
         Width           =   4500
         _ExtentX        =   7938
         _ExtentY        =   423
         Campo           =   "nome"
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField1 
         Height          =   240
         Left            =   105
         TabIndex        =   7
         Top             =   30
         Width           =   915
         _ExtentX        =   1614
         _ExtentY        =   423
         Campo           =   "codsoc"
         Formato         =   "#-####"
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField5 
         Height          =   240
         Left            =   10020
         TabIndex        =   8
         Top             =   30
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   423
         Campo           =   "vlpgto"
         Formato         =   "Standard"
         Caption         =   ""
         TipoCampo       =   1
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField4 
         Height          =   240
         Left            =   6960
         TabIndex        =   18
         Top             =   30
         Width           =   3015
         _ExtentX        =   5318
         _ExtentY        =   423
         Campo           =   "descr"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
   End
   Begin ReportX.ReportMain rpttaxaper 
      Height          =   480
      Left            =   180
      TabIndex        =   4
      Top             =   4815
      Visible         =   0   'False
      Width           =   480
      _ExtentX        =   847
      _ExtentY        =   847
      Pagina          =   9
      Divisao         =   1
      Regua           =   -1  'True
      Escala          =   7
      Titulo          =   ""
      Registrado      =   0   'False
   End
   Begin lvButton.lvButtons_H cmdlimpar 
      Height          =   675
      Left            =   4155
      TabIndex        =   21
      Top             =   3630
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
      Image           =   "frmimptaxaper.frx":0000
      ImgSize         =   24
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdfim 
      Height          =   675
      Left            =   3105
      TabIndex        =   22
      Top             =   3630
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
      Image           =   "frmimptaxaper.frx":3052
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdimprimir 
      Height          =   675
      Left            =   1995
      TabIndex        =   23
      Top             =   3630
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
      Image           =   "frmimptaxaper.frx":33A4
      ImgSize         =   24
      cBack           =   16777215
   End
   Begin MSMask.MaskEdBox mskdtini 
      Height          =   300
      Left            =   2775
      TabIndex        =   2
      Top             =   1995
      Width           =   1305
      _ExtentX        =   2302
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
   Begin MSMask.MaskEdBox mskdtfim 
      Height          =   300
      Left            =   2775
      TabIndex        =   3
      Top             =   2655
      Width           =   1305
      _ExtentX        =   2302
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
   Begin VB.Label Label11 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "A"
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
      Left            =   3345
      TabIndex        =   26
      Top             =   2370
      Width           =   135
   End
   Begin VB.Label Label10 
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
      Left            =   2760
      TabIndex        =   25
      Top             =   1755
      Width           =   1335
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Descrição"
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
      Left            =   2205
      TabIndex        =   20
      Top             =   855
      Width           =   870
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Código"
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
      Left            =   1035
      TabIndex        =   19
      Top             =   855
      Width           =   600
   End
   Begin VB.Image Image1 
      Height          =   5160
      Left            =   0
      Picture         =   "frmimptaxaper.frx":3840
      Stretch         =   -1  'True
      Top             =   0
      Width           =   7200
   End
End
Attribute VB_Name = "frmimptaxaper"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbtaxas As New ADODB.Recordset
Dim tbarqmov As New ADODB.Recordset
Dim tbarqmovsum As New ADODB.Recordset

Private Sub cmdimprimir_Click()
   If txtdescricao = "" Then
      fechaarqmov
      tbarqmov.Open "select * from " _
      & "pesqarqmovsoc ('" & Format(mskdtini, "yyyy/mm/dd") & "', " _
      & "'" & Format(mskdtfim, "yyyy/mm/dd") & "', 'X')", BancoSQL
   Else
      fechaarqmov
      tbarqmov.Open "select * from " _
      & "pesqarqmovsoccdtx ('" & Format(mskdtini, "yyyy/mm/dd") & "', " _
      & "'" & Format(mskdtfim, "yyyy/mm/dd") & "', '" & txtcodigo & "')", BancoSQL
   End If
   If Not tbarqmov.EOF Then
      Set rpttaxaper.Recordset = tbarqmov
      lbldata = Format(Now, "dd/m/yyyy")
      lblhora = Format(Time, "hh:mm:ss")
      lblperiodo = "Período de: " + Format(mskdtini, "dd/mm/yyyy") + " A " + Format(mskdtfim, "dd/mm/yyyy")
      rpttaxaper.Ativar
   End If
End Sub

Private Sub cmdlimpar_Click()
   limpacampos
End Sub

Private Sub cmdfim_Click()
   Unload Me
End Sub

Private Sub dbgridtaxas_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If Not tbtaxas.EOF Then
         With tbtaxas
            If Not IsNull(!codtax) Then txtcodigo = !codtax
            If Not IsNull(!Descr) Then txtdescricao = Trim(!Descr)
         End With
      End If
      dbgridtaxas.Visible = False
      txtcodigo.SetFocus
   End If
End Sub

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "IMPRIME TAXAS"
End Sub

Private Sub mskdtini_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskdtfim.SetFocus
End Sub

Private Sub rpttaxaper_FormulaCampo(ByVal Campo As String, Valor As Variant)
   Dim i
   If i < 3 Then
      Select Case Campo
         Case "totalger"
            Valor = "TOTAL GERAL:"
         Case "total"
            If txtdescricao = "" Then
               fechaarqmovsum
               tbarqmovsum.Open "select sum(vlpgto) as wvalor " _
                                 & "from arqmov inner join socio on arqmov.codsoc = socio.codsoc " _
                                 & "where to_char(dtpgto, 'yyyy/mm/dd') >= '" & Format(mskdtini, "yyyy/mm/dd") & "' and " _
                                 & "to_char(dtpgto, 'yyyy/mm/dd') <= '" & Format(mskdtfim, "yyyy/mm/dd") & "' and " _
                                 & "not dtpgto is null and tipmov = 'X'", BancoSQL
            Else
               fechaarqmovsum
               tbarqmovsum.Open "select sum(vlpgto) as wvalor " _
                                 & "from arqmov inner join socio on arqmov.codsoc = socio.codsoc " _
                                 & "where to_char(dtpgto, 'yyyy/mm/dd') >= '" & Format(mskdtini, "yyyy/mm/dd") & "' and " _
                                 & "to_char(dtpgto, 'yyyy/mm/dd') <= '" & Format(mskdtfim, "yyyy/mm/dd") & "' and " _
                                 & "not dtpgto is null and codtax = '" & txtcodigo & "'", BancoSQL
            End If
            Valor = tbarqmovsum!wvalor
            i = 3
      End Select
   End If
   Select Case Campo
      Case "descr"
         If txtdescricao = "" Then
            fechataxas
            tbtaxas.Open "select * from pesqtaxacod ('" & tbarqmov!codtax & "')", BancoSQL
            If Not tbtaxas.EOF Then Valor = Trim(tbtaxas!Descr)
         Else
            Valor = txtdescricao
         End If
   End Select
End Sub

Private Sub txtcodigo_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If txtcodigo <> "" Then
         fechataxas
         tbtaxas.Open "select * from pesqtaxacod ('" & txtcodigo & "')", BancoSQL
         If Not tbtaxas.EOF Then
            With tbtaxas
               If Not IsNull(!Descr) Then txtdescricao = Trim(!Descr)
            End With
         End If
         txtdescricao.SetFocus
      Else
         mskdtini.SetFocus
      End If
   End If
End Sub

Private Sub limpacampos()
   txtcodigo = ""
   txtdescricao = ""
   mskdtini.Mask = "  /  /    "
   mskdtini.Mask = "##/##/####"
   mskdtfim.Mask = "  /  /    "
   mskdtfim.Mask = "##/##/####"
   txtcodigo.SetFocus
End Sub

Private Sub txtdescricao_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If txtcodigo = "" Then
         fechataxas
         tbtaxas.Open "select * from pesqtaxadesc ('" & txtdescricao & "')", BancoSQL
         If Not tbtaxas.EOF Then
            Set dbgridtaxas.DataSource = tbtaxas
            dbgridtaxas.Visible = True
            dbgridtaxas.SetFocus
         End If
      Else
         txtdescricao = Format(Trim(txtdescricao), ">")
         mskdtini.SetFocus
      End If
   End If
End Sub

Private Sub fechaarqmov()
   On Error GoTo sai
   tbarqmov.Close
sai:
End Sub

Private Sub fechataxas()
   On Error GoTo sai
   tbtaxas.Close
sai:
End Sub

Private Sub fechaarqmovsum()
   On Error GoTo sai
   tbarqmovsum.Close
sai:
End Sub
