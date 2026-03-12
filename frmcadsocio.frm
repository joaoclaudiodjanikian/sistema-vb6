VERSION 5.00
Object = "{0C8DE9F2-EAFC-44DF-A13F-B5A9B36ED780}#2.0#0"; "lvButton.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmcadsocio 
   ClientHeight    =   8085
   ClientLeft      =   480
   ClientTop       =   480
   ClientWidth     =   10920
   LinkTopic       =   "Form1"
   ScaleHeight     =   8085
   ScaleWidth      =   10920
   Begin MSDataGridLib.DataGrid dbgridsocio 
      Height          =   5700
      Left            =   1320
      TabIndex        =   33
      Top             =   1605
      Visible         =   0   'False
      Width           =   8145
      _ExtentX        =   14367
      _ExtentY        =   10054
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
   Begin MSDataGridLib.DataGrid dbgriddep 
      Height          =   5715
      Left            =   1320
      TabIndex        =   34
      Top             =   1605
      Visible         =   0   'False
      Width           =   8130
      _ExtentX        =   14340
      _ExtentY        =   10081
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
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
      Caption         =   "TABELA DE DEPENDENTES"
      ColumnCount     =   6
      BeginProperty Column00 
         DataField       =   "codsoc"
         Caption         =   "SÓCIO"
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
         DataField       =   "seqdep"
         Caption         =   "COD DEP"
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
      BeginProperty Column03 
         DataField       =   "sexo"
         Caption         =   "SEXO"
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
      BeginProperty Column04 
         DataField       =   "tipodep"
         Caption         =   "TIPO DEPENDENTE"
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
      BeginProperty Column05 
         DataField       =   "dtnasc"
         Caption         =   "DATA NASC"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "dd/MM/yyyy"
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
            ColumnWidth     =   1244,976
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   4724,788
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column04 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   1844,787
         EndProperty
         BeginProperty Column05 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   1785,26
         EndProperty
      EndProperty
   End
   Begin lvButton.lvButtons_H cmdtransf 
      Height          =   690
      Left            =   4830
      TabIndex        =   32
      Top             =   6570
      Width           =   1305
      _ExtentX        =   2302
      _ExtentY        =   1217
      Caption         =   "&Transferência"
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
      ImgAlign        =   4
      Image           =   "frmcadsocio.frx":0000
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdlimpa 
      Height          =   690
      Left            =   6615
      TabIndex        =   30
      Top             =   5790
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
      Image           =   "frmcadsocio.frx":0497
      ImgSize         =   24
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdfim 
      Height          =   690
      Left            =   5400
      TabIndex        =   29
      Top             =   5790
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
      Image           =   "frmcadsocio.frx":34E9
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdexc 
      Height          =   690
      Left            =   4185
      TabIndex        =   28
      Top             =   5790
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
      Image           =   "frmcadsocio.frx":383B
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdalt 
      Height          =   690
      Left            =   2970
      TabIndex        =   27
      Top             =   5790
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
      Image           =   "frmcadsocio.frx":688D
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdcad 
      Height          =   690
      Left            =   1755
      TabIndex        =   26
      Top             =   5790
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
      Image           =   "frmcadsocio.frx":98DF
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin VB.TextBox txtemail 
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
      Left            =   3255
      MaxLength       =   40
      TabIndex        =   25
      Top             =   5400
      Width           =   6180
   End
   Begin VB.TextBox txtendtrab 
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
      TabIndex        =   22
      Top             =   4815
      Width           =   3480
   End
   Begin VB.TextBox txtcidtrab 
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
      Left            =   1410
      MaxLength       =   30
      TabIndex        =   21
      Top             =   4815
      Width           =   2925
   End
   Begin VB.TextBox txtempresa 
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
      Left            =   6135
      MaxLength       =   40
      TabIndex        =   20
      Top             =   4215
      Width           =   3300
   End
   Begin VB.TextBox txtmae 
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
      Left            =   6900
      MaxLength       =   40
      TabIndex        =   16
      Top             =   3630
      Width           =   2535
   End
   Begin VB.TextBox txtpai 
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
      Left            =   3990
      MaxLength       =   40
      TabIndex        =   15
      Top             =   3630
      Width           =   2805
   End
   Begin VB.TextBox txtprof 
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
      Left            =   1410
      MaxLength       =   20
      TabIndex        =   14
      Top             =   3630
      Width           =   2475
   End
   Begin VB.TextBox txtnatural 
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
      Left            =   6810
      MaxLength       =   30
      TabIndex        =   13
      Top             =   3045
      Width           =   2625
   End
   Begin VB.TextBox txtuf 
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
      Left            =   4725
      MaxLength       =   2
      TabIndex        =   11
      Top             =   3045
      Width           =   705
   End
   Begin VB.TextBox txtcidade 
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
      Left            =   1410
      MaxLength       =   30
      TabIndex        =   10
      Top             =   3045
      Width           =   3225
   End
   Begin VB.TextBox txtbairro 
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
      Left            =   5490
      MaxLength       =   20
      TabIndex        =   9
      Top             =   2460
      Width           =   3945
   End
   Begin VB.TextBox txtendereco 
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
      Left            =   1410
      MaxLength       =   40
      TabIndex        =   8
      Top             =   2460
      Width           =   3945
   End
   Begin VB.ComboBox cmbcondpag 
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
      Height          =   315
      ItemData        =   "frmcadsocio.frx":C931
      Left            =   3480
      List            =   "frmcadsocio.frx":C93E
      TabIndex        =   5
      Top             =   1875
      Width           =   1755
   End
   Begin VB.ComboBox cmbestciv 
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
      Height          =   315
      ItemData        =   "frmcadsocio.frx":C960
      Left            =   1410
      List            =   "frmcadsocio.frx":C976
      TabIndex        =   4
      Top             =   1875
      Width           =   1710
   End
   Begin VB.ComboBox cmbsexo 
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
      Height          =   315
      ItemData        =   "frmcadsocio.frx":C9B5
      Left            =   6540
      List            =   "frmcadsocio.frx":C9BF
      TabIndex        =   2
      Top             =   1290
      Width           =   1485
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
      Left            =   2535
      MaxLength       =   40
      TabIndex        =   1
      Top             =   1290
      Width           =   3945
   End
   Begin MSMask.MaskEdBox mskdtnasc 
      Height          =   300
      Left            =   8070
      TabIndex        =   3
      Top             =   1290
      Width           =   1365
      _ExtentX        =   2408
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
   Begin MSMask.MaskEdBox mskrg 
      Height          =   300
      Left            =   5535
      TabIndex        =   6
      Top             =   1875
      Width           =   1770
      _ExtentX        =   3122
      _ExtentY        =   529
      _Version        =   393216
      Appearance      =   0
      BackColor       =   16382457
      ForeColor       =   10509827
      MaxLength       =   12
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Mask            =   "##.###.###-a"
      PromptChar      =   " "
   End
   Begin MSMask.MaskEdBox mskcpf 
      Height          =   300
      Left            =   7665
      TabIndex        =   7
      Top             =   1875
      Width           =   1770
      _ExtentX        =   3122
      _ExtentY        =   529
      _Version        =   393216
      Appearance      =   0
      BackColor       =   16382457
      ForeColor       =   10509827
      MaxLength       =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Mask            =   "###.###.###-##"
      PromptChar      =   " "
   End
   Begin MSMask.MaskEdBox mskcep 
      Height          =   300
      Left            =   5505
      TabIndex        =   12
      Top             =   3045
      Width           =   1230
      _ExtentX        =   2170
      _ExtentY        =   529
      _Version        =   393216
      Appearance      =   0
      BackColor       =   16382457
      ForeColor       =   10509827
      MaxLength       =   9
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Mask            =   "#####-###"
      PromptChar      =   " "
   End
   Begin MSMask.MaskEdBox mskfone 
      Height          =   300
      Left            =   1410
      TabIndex        =   17
      Top             =   4215
      Width           =   1605
      _ExtentX        =   2831
      _ExtentY        =   529
      _Version        =   393216
      Appearance      =   0
      BackColor       =   16382457
      ForeColor       =   10509827
      AllowPrompt     =   -1  'True
      MaxLength       =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Mask            =   "(###)####-####"
      PromptChar      =   " "
   End
   Begin MSMask.MaskEdBox mskcelular 
      Height          =   300
      Left            =   3030
      TabIndex        =   18
      Top             =   4215
      Width           =   1680
      _ExtentX        =   2963
      _ExtentY        =   529
      _Version        =   393216
      Appearance      =   0
      BackColor       =   16382457
      ForeColor       =   10509827
      AllowPrompt     =   -1  'True
      MaxLength       =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Mask            =   "(##)#####-####"
      PromptChar      =   " "
   End
   Begin MSMask.MaskEdBox mskdtcad 
      Height          =   300
      Left            =   4755
      TabIndex        =   19
      Top             =   4215
      Width           =   1320
      _ExtentX        =   2328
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
      Left            =   1410
      TabIndex        =   0
      Top             =   1290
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
   Begin MSMask.MaskEdBox mskfonetrab 
      Height          =   300
      Left            =   7860
      TabIndex        =   23
      Top             =   4815
      Width           =   1620
      _ExtentX        =   2858
      _ExtentY        =   529
      _Version        =   393216
      Appearance      =   0
      BackColor       =   16382457
      ForeColor       =   10509827
      AllowPrompt     =   -1  'True
      MaxLength       =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Mask            =   "(###)####-####"
      PromptChar      =   " "
   End
   Begin MSMask.MaskEdBox mskretcart 
      Height          =   300
      Left            =   1410
      TabIndex        =   24
      Top             =   5400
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
   Begin lvButton.lvButtons_H cmddepend 
      Height          =   690
      Left            =   3525
      TabIndex        =   31
      Top             =   6570
      Width           =   1245
      _ExtentX        =   2196
      _ExtentY        =   1217
      Caption         =   "&Dependentes"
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
      ImgAlign        =   4
      Image           =   "frmcadsocio.frx":C9D8
      cBack           =   16777215
   End
   Begin VB.Label Label26 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Email"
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
      Left            =   3255
      TabIndex        =   60
      Top             =   5205
      Width           =   465
   End
   Begin VB.Label Label25 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Retirada carteirinha"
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
      Left            =   1410
      TabIndex        =   59
      Top             =   5205
      Width           =   1695
   End
   Begin VB.Label Label24 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Fone de trabalho"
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
      Left            =   7875
      TabIndex        =   58
      Top             =   4620
      Width           =   1455
   End
   Begin VB.Label Label23 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Endereço de trabalho"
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
      Left            =   4380
      TabIndex        =   57
      Top             =   4620
      Width           =   1845
   End
   Begin VB.Label Label22 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cidade de trabalho"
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
      Left            =   1410
      TabIndex        =   56
      Top             =   4620
      Width           =   1620
   End
   Begin VB.Label Label21 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Empresa"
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
      Left            =   6135
      TabIndex        =   55
      Top             =   4020
      Width           =   735
   End
   Begin VB.Label Label20 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data cadastro"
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
      Left            =   4800
      TabIndex        =   54
      Top             =   4020
      Width           =   1215
   End
   Begin VB.Label Label19 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Celular"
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
      Left            =   3030
      TabIndex        =   53
      Top             =   4020
      Width           =   600
   End
   Begin VB.Label Label18 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Fone"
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
      Left            =   1410
      TabIndex        =   52
      Top             =   4020
      Width           =   435
   End
   Begin VB.Label Label17 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Mãe"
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
      Left            =   6900
      TabIndex        =   51
      Top             =   3435
      Width           =   375
   End
   Begin VB.Label Label16 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Pai"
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
      Left            =   3990
      TabIndex        =   50
      Top             =   3435
      Width           =   285
   End
   Begin VB.Label Label15 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Profissão"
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
      Left            =   1410
      TabIndex        =   49
      Top             =   3435
      Width           =   795
   End
   Begin VB.Label Label14 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Natural"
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
      Left            =   6810
      TabIndex        =   48
      Top             =   2835
      Width           =   630
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "C.E.P."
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
      Left            =   5505
      TabIndex        =   47
      Top             =   2835
      Width           =   555
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "U.F."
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
      Left            =   4725
      TabIndex        =   46
      Top             =   2835
      Width           =   375
   End
   Begin VB.Label Label11 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cidade"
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
      Left            =   1410
      TabIndex        =   45
      Top             =   2835
      Width           =   600
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Bairro"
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
      Left            =   5490
      TabIndex        =   44
      Top             =   2250
      Width           =   510
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Endereço"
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
      Left            =   1410
      TabIndex        =   43
      Top             =   2250
      Width           =   825
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "C.P.F."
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
      Left            =   7650
      TabIndex        =   42
      Top             =   1665
      Width           =   540
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Identidade"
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
      Left            =   5535
      TabIndex        =   41
      Top             =   1665
      Width           =   915
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Categoria pgto"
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
      Left            =   3480
      TabIndex        =   40
      Top             =   1665
      Width           =   1260
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Estado civil"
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
      Left            =   1410
      TabIndex        =   39
      Top             =   1665
      Width           =   1005
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data nascimento"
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
      Left            =   8040
      TabIndex        =   38
      Top             =   1080
      Width           =   1440
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Sexo"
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
      Left            =   6540
      TabIndex        =   37
      Top             =   1080
      Width           =   435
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
      Left            =   2535
      TabIndex        =   36
      Top             =   1080
      Width           =   495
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
      Left            =   1410
      TabIndex        =   35
      Top             =   1080
      Width           =   855
   End
   Begin VB.Image Image2 
      BorderStyle     =   1  'Fixed Single
      Height          =   1575
      Left            =   8235
      Picture         =   "frmcadsocio.frx":CED0
      Stretch         =   -1  'True
      Top             =   5775
      Width           =   1215
   End
   Begin VB.Image Image1 
      Height          =   8370
      Left            =   0
      Picture         =   "frmcadsocio.frx":E3AE
      Stretch         =   -1  'True
      Top             =   -150
      Width           =   10890
   End
End
Attribute VB_Name = "frmcadsocio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbsocio As New ADODB.Recordset
Dim tbdepend As New ADODB.Recordset
Dim tbdelsoc As New ADODB.Recordset
Dim tbdelmenstitu As New ADODB.Recordset
Dim tbmenstitu As New ADODB.Recordset
Dim tbmenscarn As New ADODB.Recordset
Dim tbdelmenscarn As New ADODB.Recordset
Dim tbdivida As New ADODB.Recordset
Dim tbdeldivida As New ADODB.Recordset
Dim tbdeldepend As New ADODB.Recordset
Dim passou As Boolean
Dim wsocio

Private Sub cmbcondpag_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskrg.SetFocus
End Sub

Private Sub cmbestciv_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then cmbcondpag.SetFocus
End Sub

Private Sub cmbsexo_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskdtnasc.SetFocus
End Sub

Private Sub cmdalt_Click()
   Dim wcategoria, wdtcad, wsexo, westciv, wdtnasc, wdtstat
   
   If cmbcondpag = "Integral" Then
      wcategoria = "01"
   ElseIf cmbcondpag = "Isento" Then
      wcategoria = "10"
   ElseIf cmbcondpag = "50% isento" Then
      wcategoria = "15"
   End If
   If IsDate(mskdtcad) Then wdtcad = mskdtcad Else wdtcad = "1111/11/11"
   If IsDate(mskretcart) Then wdtstat = mskretcart Else wdtstat = "1111/11/11"
   mskcep.PromptInclude = False
   mskfone.PromptInclude = True
   If cmbsexo = "Masculino" Then
      wsexo = "M"
   ElseIf cmbsexo = "Feminino" Then
      wsexo = "F"
   End If
   If cmbestciv = "Solteiro" Then
      westciv = "S"
   ElseIf cmbestciv = "Casado" Then
      westciv = "C"
   ElseIf cmbestciv = "Divorciado" Then
      westciv = "D"
   ElseIf cmbestciv = "Desquitado" Then
      westciv = "Q"
   ElseIf cmbestciv = "Viúvo" Then
      westciv = "V"
   ElseIf cmbestciv = "Amasiado" Then
      westciv = "A"
   End If
   mskfonetrab.PromptInclude = True
   mskcpf.PromptInclude = False
   mskrg.PromptInclude = False
   If IsDate(mskdtnasc) Then wdtnasc = mskdtnasc Else wdtnasc = "1111/11/11"
   mskcodsocio.PromptInclude = False
   fechasocio
   tbsocio.Open "select alterasocio ('" & mskcodsocio & "', '" & txtnome & "', " _
   & "'" & wcategoria & "', '" & Format(wdtcad, "yyyy/mm/dd") & "', '" & txtendereco & "', '" & txtbairro & "', " _
   & "'" & txtcidade & "', '" & txtuf & "', '" & mskcep & "', '" & mskfone & "', " _
   & "'" & wsexo & "', '" & westciv & "', '" & txtnatural & "', '" & txtprof & "', " _
   & "'" & txtempresa & "', '" & txtendtrab & "', '" & txtcidtrab & "', " _
   & "'" & mskfonetrab & "', '" & mskcpf & "', '" & mskrg & "', '" & txtpai & "', " _
   & "'" & txtmae & "', '" & Format(wdtnasc, "yyyy/mm/dd") & "', '" & txtemail & "', '" & mskcelular & "', '" & Format(wdtstat, "yyyy/mm/dd") & "', 'A')", BancoSQL
   mskcodsocio.PromptInclude = True
   mskcep.PromptInclude = True
   mskcpf.PromptInclude = True
   mskrg.PromptInclude = True
   limpacampos
End Sub

Private Sub cmdcad_Click()
   Dim wcategoria, wdtcad, wsexo, westciv, wdtnasc, wdtstat
   If cmbcondpag = "Integral" Then
      wcategoria = "01"
   ElseIf cmbcondpag = "Isento" Then
      wcategoria = "10"
   ElseIf cmbcondpag = "50% isento" Then
      wcategoria = "15"
   End If
   If IsDate(mskdtcad) Then wdtcad = mskdtcad Else wdtcad = "1111/11/11"
   If IsDate(mskretcart) Then wdtstat = mskretcart Else wdtstat = "1111/11/11"
   mskcep.PromptInclude = False
   mskfone.PromptInclude = True
   If cmbsexo = "Masculino" Then
      wsexo = "M"
   ElseIf cmbsexo = "Feminino" Then
      wsexo = "F"
   End If
   If cmbestciv = "Solteiro" Then
      westciv = "S"
   ElseIf cmbestciv = "Casado" Then
      westciv = "C"
   ElseIf cmbestciv = "Divorciado" Then
      westciv = "D"
   ElseIf cmbestciv = "Desquitado" Then
      westciv = "Q"
   ElseIf cmbestciv = "Viúvo" Then
      westciv = "V"
   ElseIf cmbestciv = "Amasiado" Then
      westciv = "A"
   End If
   mskfonetrab.PromptInclude = True
   mskcpf.PromptInclude = False
   mskrg.PromptInclude = False
   If IsDate(mskdtnasc) Then wdtnasc = mskdtnasc Else wdtnasc = "1111/11/11"
   mskcodsocio.PromptInclude = False
   fechasocio
   tbsocio.Open "select inserisocio ('" & mskcodsocio & "', '" & txtnome & "', " _
   & "'" & wcategoria & "', 'A', '" & Format(wdtcad, "yyyy/mm/dd") & "', '" & txtendereco & "', '" & txtbairro & "', " _
   & "'" & txtcidade & "', '" & txtuf & "', '" & mskcep & "', '" & mskfone & "', " _
   & "'" & wsexo & "', '" & westciv & "', '" & txtnatural & "', '" & txtprof & "', " _
   & "'" & txtempresa & "', '" & txtendtrab & "', '" & txtcidtrab & "', " _
   & "'" & mskfonetrab & "', '" & mskcpf & "', '" & mskrg & "', '" & txtpai & "', " _
   & "'" & txtmae & "', '" & Format(wdtnasc, "yyyy/mm/dd") & "', '" & txtemail & "', '" & mskcelular & "', '" & Format(wdtstat, "yyyy/mm/dd") & "')", BancoSQL
   mskcodsocio.PromptInclude = True
   mskcep.PromptInclude = True
   mskcpf.PromptInclude = True
   mskrg.PromptInclude = True
   frmdepend1.Show
End Sub

Private Sub cmddepend_Click()
   mskcodsocio.PromptInclude = False
   fechadepend
   tbdepend.Open "select * from pesqdepcodsoc ('" & mskcodsocio & "')", BancoSQL
   mskcodsocio.PromptInclude = True
   If Not tbdepend.EOF Then
      Set dbgriddep.DataSource = tbdepend
      dbgriddep.Visible = True
      dbgriddep.SetFocus
   End If
End Sub

Private Sub cmdexc_Click()
   Dim cFoto As String
   If MsgBox("Exclui o registro agora", vbQuestion + vbYesNo, "Atenção") = vbYes Then
      mskcodsocio.PromptInclude = False
      BancoSQL.Execute "delete from delsocio where codsoc = '" & mskcodsocio & "' and to_ascii(nome) ~* '" & txtnome & "'"
      copiasoc
      copiadep
      copiamensal
      copiatitu
      copiadiv
      mskcodsocio.PromptInclude = False
      fechadepend
      tbdepend.Open "select * from pesqdepcodsoc ('" & mskcodsocio & "')", BancoSQL
      cFoto = Dir(App.Path & "\" + mskcodsocio + ".jpg")
      If cFoto <> "" Then
         Kill App.Path & "\" + mskcodsocio + ".jpg"
      End If
      Do While Not tbdepend.EOF
         cFoto = Dir(App.Path & "\" + mskcodsocio + Trim(Str(tbdepend!seqdep)) + ".jpg")
         If cFoto <> "" Then
            Kill App.Path & "\" + mskcodsocio + Trim(Str(tbdepend!seqdep)) + ".jpg"
         End If
         tbdepend.MoveNext
      Loop
      fechasocio
      tbsocio.Open "delete from socio where codsoc = '" & mskcodsocio & "'", BancoSQL
      BancoSQL.Execute "delete from depend where codsoc = '" & mskcodsocio & "'"
      BancoSQL.Execute "delete from menstitu where codsoc = '" & mskcodsocio & "'"
      BancoSQL.Execute "delete from menscarn where codsoc = '" & mskcodsocio & "'"
      BancoSQL.Execute "delete from divida where codsoc = '" & mskcodsocio & "'"
      mskcodsocio.PromptInclude = True
      limpacampos
   End If
End Sub

Private Sub cmdfim_Click()
   Unload Me
End Sub

Private Sub cmdlimpa_Click()
   dbgriddep.Visible = False
   limpacampos
End Sub

Private Sub cmdtransf_Click()
   If MsgBox("Transfere o registro agora", vbQuestion + vbYesNo, "Atenção") = vbYes Then
      copiasoc
      copiadep
      copiamensal
      copiatitu
      copiadiv
      mskcodsocio.PromptInclude = False
      fechasocio
      tbsocio.Open "delete from socio where codsoc = '" & mskcodsocio & "'", BancoSQL
      BancoSQL.Execute "delete from depend where codsoc = '" & mskcodsocio & "'"
      BancoSQL.Execute "delete from menstitu where codsoc = '" & mskcodsocio & "'"
      BancoSQL.Execute "delete from menscarn where codsoc = '" & mskcodsocio & "'"
      BancoSQL.Execute "delete from divida where codsoc = '" & mskcodsocio & "'"
      mskcodsocio.PromptInclude = True
      wsocio = mskcodsocio
      limpacampos
      mskcodsocio.PromptInclude = False
      mskcodsocio = wsocio
      mskcodsocio.PromptInclude = True
   End If
End Sub

Private Sub dbgriddep_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      dbgriddep.Visible = False
      txtnome.SetFocus
      passou = True
   End If
End Sub

Private Sub dbgridsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If Not tbsocio.EOF Then
         With tbsocio
            mskcodsocio.PromptInclude = False
            If Not IsNull(!codsoc) Then mskcodsocio = Trim(!codsoc)
            If Not IsNull(!nome) Then txtnome = Trim(!nome)
            If Not IsNull(!categoria) Then
               If !categoria = "01" Then
                  cmbcondpag = "Integral"
               ElseIf !categoria = "10" Then
                  cmbcondpag = "Isento"
               Else
                  cmbcondpag = "50% isento"
               End If
            End If
            mskdtcad.PromptInclude = False
            If !dtcad <> "11/11/1111" Then mskdtcad = Format(!dtcad, "dd/mm/yyyy")
            mskdtcad.PromptInclude = True
            If Not IsNull(!endereco) Then txtendereco = Trim(!endereco)
            If Not IsNull(!bairro) Then txtbairro = Trim(!bairro)
            If Not IsNull(!cidade) Then txtcidade = Trim(!cidade)
            If Not IsNull(!uf) Then txtuf = Trim(!uf)
            mskcep.PromptInclude = False
            If Not IsNull(!cep) Then mskcep = Trim(!cep)
            mskcep.PromptInclude = True
            mskfone.PromptInclude = False
            If Not IsNull(!fone) Then mskfone = Trim(!fone)
            mskfone.PromptInclude = True
            mskcelular.PromptInclude = False
            If Not IsNull(!celular) Then mskcelular = Trim(!celular)
            mskcelular.PromptInclude = True
            If !sexo = "M" Then
               cmbsexo = "Masculino"
            ElseIf !sexo = "F" Then
               cmbsexo = "Feminino"
            End If
            If !estciv = "S" Then
               cmbestciv = "Solteiro"
            ElseIf !estciv = "C" Then
               cmbestciv = "Casado"
            ElseIf !estciv = "D" Then
               cmbestciv = "Divorciado"
            ElseIf !estciv = "Q" Then
               cmbestciv = "Desquitado"
            ElseIf !estciv = "V" Then
               cmbestciv = "Viúvo"
            ElseIf !estciv = "A" Then
               cmbestciv = "Amasiado"
            End If
            If Not IsNull(!naturasoc) Then txtnatural = Trim(!naturasoc)
            If Not IsNull(!profissao) Then txtprof = Trim(!profissao)
            If Not IsNull(!empresa) Then txtempresa = Trim(!empresa)
            If Not IsNull(!endcom) Then txtendtrab = Trim(!endcom)
            If Not IsNull(!cidcom) Then txtcidtrab = Trim(!cidcom)
            mskfonetrab.PromptInclude = False
            If Not IsNull(!fonecom) Then mskfonetrab = Trim(!fonecom)
            mskfonetrab.PromptInclude = True
            mskcpf.PromptInclude = False
            If Not IsNull(!cpf) Then mskcpf = Trim(!cpf)
            mskcpf.PromptInclude = True
            mskrg.PromptInclude = False
            If Not IsNull(!rg) Then mskrg = Trim(!rg)
            mskrg.PromptInclude = True
            If Not IsNull(!nomepai) Then txtpai = Trim(!nomepai)
            If Not IsNull(!nomemae) Then txtmae = Trim(!nomemae)
            mskretcart.PromptInclude = False
            If !dtstat <> "11/11/1111" Then mskretcart = Format(!dtstat, "dd/mm/yyyy")
            mskretcart.PromptInclude = True
            If Not IsNull(!Email) Then txtemail = Trim(!Email)
            mskdtnasc.PromptInclude = False
            If !dtnasct <> "11/11/1111" Then mskdtnasc = Format(!dtnasct, "dd/mm/yyyy")
            mskdtnasc.PromptInclude = True
            On Error GoTo erro1
            Image2.Picture = LoadPicture(mskcodsocio + ".jpg")
            GoTo pula
erro1:
            Image2.Picture = LoadPicture("aguia.jpg")
         End With
      End If
pula:
      mskcodsocio.PromptInclude = True
      dbgridsocio.Visible = False
      mskcodsocio.SetFocus
   End If
End Sub

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "CADASTRO DE SÓCIOS"
End Sub

Private Sub mskcelular_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskdtcad.SetFocus
End Sub

Private Sub mskcep_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then txtnatural.SetFocus
End Sub

Private Sub mskcodsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskcodsocio.PromptInclude = False
      If Trim(mskcodsocio) <> "" Then
         fechasocio
         tbsocio.Open "select * from pesqsoccod ('" & mskcodsocio & "')", BancoSQL
         If Not tbsocio.EOF Then
            With tbsocio
               If Not IsNull(!nome) Then txtnome = Trim(!nome)
               If Not IsNull(!categoria) Then
                  If !categoria = "01" Then
                     cmbcondpag = "Integral"
                  ElseIf !categoria = "10" Then
                     cmbcondpag = "Isento"
                  Else
                     cmbcondpag = "50% isento"
                  End If
               End If
               mskdtcad.PromptInclude = False
               If !dtcad <> "11/11/1111" Then mskdtcad = Format(!dtcad, "dd/mm/yyyy")
               mskdtcad.PromptInclude = True
               If Not IsNull(!endereco) Then txtendereco = Trim(!endereco)
               If Not IsNull(!bairro) Then txtbairro = Trim(!bairro)
               If Not IsNull(!cidade) Then txtcidade = Trim(!cidade)
               If Not IsNull(!uf) Then txtuf = Trim(!uf)
               mskcep.PromptInclude = False
               If Not IsNull(!cep) Then mskcep = Trim(!cep)
               mskcep.PromptInclude = True
               mskfone.PromptInclude = False
               If Not IsNull(!fone) Then mskfone = Trim(!fone)
               mskfone.PromptInclude = True
               mskcelular.PromptInclude = False
               If Not IsNull(!celular) Then mskcelular = Trim(!celular)
               mskcelular.PromptInclude = True
               If !sexo = "M" Then
                  cmbsexo = "Masculino"
               ElseIf !sexo = "F" Then
                  cmbsexo = "Feminino"
               End If
               If !estciv = "S" Then
                  cmbestciv = "Solteiro"
               ElseIf !estciv = "C" Then
                  cmbestciv = "Casado"
               ElseIf !estciv = "D" Then
                  cmbestciv = "Divorciado"
               ElseIf !estciv = "Q" Then
                  cmbestciv = "Desquitado"
               ElseIf !estciv = "V" Then
                  cmbestciv = "Viúvo"
               ElseIf !estciv = "A" Then
                  cmbestciv = "Amasiado"
               End If
               If Not IsNull(!naturasoc) Then txtnatural = Trim(!naturasoc)
               If Not IsNull(!profissao) Then txtprof = Trim(!profissao)
               If Not IsNull(!empresa) Then txtempresa = Trim(!empresa)
               If Not IsNull(!endcom) Then txtendtrab = Trim(!endcom)
               If Not IsNull(!cidcom) Then txtcidtrab = Trim(!cidcom)
               mskfonetrab.PromptInclude = False
               If Not IsNull(!fonecom) Then mskfonetrab = Trim(!fonecom)
               mskfonetrab.PromptInclude = True
               mskcpf.PromptInclude = False
               If Not IsNull(!cpf) Then mskcpf = Trim(!cpf)
               mskcpf.PromptInclude = True
               mskrg.PromptInclude = False
               If Not IsNull(!rg) Then mskrg = Trim(!rg)
               mskrg.PromptInclude = True
               If Not IsNull(!nomepai) Then txtpai = Trim(!nomepai)
               If Not IsNull(!nomemae) Then txtmae = Trim(!nomemae)
               mskretcart.PromptInclude = False
               If !dtstat <> "11/11/1111" Then mskretcart = Format(!dtstat, "dd/mm/yyyy")
               mskretcart.PromptInclude = True
               If Not IsNull(!Email) Then txtemail = Trim(!Email)
               mskdtnasc.PromptInclude = False
               If !dtnasct <> "11/11/1111" Then mskdtnasc = Format(!dtnasct, "dd/mm/yyyy")
               mskdtnasc.PromptInclude = True
               On Error GoTo erro2
               Image2.Picture = LoadPicture(mskcodsocio + ".jpg")
               GoTo pula
erro2:
               Image2.Picture = LoadPicture("aguia.jpg")
            End With
pula:
            cmdcad.Enabled = False
            cmdalt.Enabled = True
            cmdexc.Enabled = True
            cmddepend.Enabled = True
            cmdtransf.Enabled = True
         Else
            cmdcad.Enabled = True
            cmdalt.Enabled = False
            cmdexc.Enabled = False
         End If
         mskcodsocio.PromptInclude = True
         txtnome.SetFocus
      Else
         fechasocio
         tbsocio.Open "select * from pesqsocnome ('" & txtnome & "')", BancoSQL
         If Not tbsocio.EOF Then
            Set dbgridsocio.DataSource = tbsocio
            dbgridsocio.Visible = True
            dbgridsocio.SetFocus
         End If
      End If
   ElseIf KeyCode = vbKeyF2 Then
      mskcodsocio.PromptInclude = False
      If mskcodsocio <> "" Then
         fechamenscarn
         tbmenscarn.Open "select * from pesqmenscarncodsoc ('" & mskcodsocio & "')", BancoSQL
         If Not tbmenscarn.EOF Then
            MsgBox "Associado já está pagando mensalidade", vbInformation, "Atenção"
         Else
            frmformpag.Show 1
         End If
      End If
   End If
End Sub

Private Sub mskcpf_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then txtendereco.SetFocus
End Sub

Private Sub mskdtcad_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If IsDate(mskdtcad) Or mskdtcad = "  /  /    " Then
         mskdtcad = Format(mskdtcad, "dd/mm/yyyy")
         txtempresa.SetFocus
      End If
   End If
End Sub

Private Sub mskdtnasc_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If IsDate(mskdtnasc) Or mskdtnasc = "  /  /    " Then
         mskdtnasc = Format(mskdtnasc, "dd/mm/yyyy")
         cmbestciv.SetFocus
      End If
   End If
End Sub

Private Sub mskfone_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskcelular.SetFocus
End Sub

Private Sub mskfonetrab_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskretcart.SetFocus
End Sub

Private Sub mskretcart_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then txtemail.SetFocus
End Sub

Private Sub mskrg_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskcpf.SetFocus
End Sub

Private Sub txtbairro_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtbairro = Format(txtbairro, ">")
      txtcidade.SetFocus
   End If
End Sub

Private Sub txtcidade_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtcidade = Format(txtcidade, ">")
      txtuf.SetFocus
   End If
End Sub

Private Sub txtcidtrab_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtcidtrab = Format(txtcidtrab, ">")
      txtendtrab.SetFocus
   End If
End Sub

Private Sub txtempresa_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtempresa = Format(txtempresa, ">")
      txtcidtrab.SetFocus
   End If
End Sub

Private Sub txtendereco_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtendereco = Format(txtendereco, ">")
      txtbairro.SetFocus
   End If
End Sub

Private Sub txtendtrab_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtendtrab = Format(txtendtrab, ">")
      mskfonetrab.SetFocus
   End If
End Sub

Private Sub txtmae_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtmae = Format(txtmae, ">")
      mskfone.SetFocus
   End If
End Sub

Private Sub txtnatural_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtnatural = Format(txtnatural, ">")
      txtprof.SetFocus
   End If
End Sub

Private Sub txtnome_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If mskcodsocio = " -    " Then
         fechasocio
         tbsocio.Open "select * from pesqsocnome ('" & txtnome & "')", BancoSQL
         If Not tbsocio.EOF Then
            Set dbgridsocio.DataSource = tbsocio
            dbgridsocio.Visible = True
            dbgridsocio.SetFocus
         End If
      Else
         txtnome = Format(txtnome, ">")
         cmbsexo.SetFocus
      End If
   End If
End Sub

Private Sub txtpai_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtpai = Format(txtpai, ">")
      txtmae.SetFocus
   End If
End Sub

Private Sub txtprof_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtprof = Format(txtprof, ">")
      txtpai.SetFocus
   End If
End Sub

Private Sub txtuf_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtuf = Format(txtuf, ">")
      mskcep.SetFocus
   End If
End Sub

Private Sub limpacampos()
   mskcodsocio.PromptInclude = True
   mskcodsocio.Mask = " -    "
   mskcodsocio.Mask = "#-####"
   txtnome = ""
   cmbsexo = ""
   mskdtnasc.Mask = "  /  /    "
   mskdtnasc.Mask = "##/##/####"
   cmbestciv = ""
   cmbcondpag = ""
   mskrg.Mask = "  .   .   - "
   mskrg.Mask = "##.###.###-a"
   mskcpf.Mask = "   .   .   -  "
   mskcpf.Mask = "###.###.###-##"
   txtendereco = ""
   txtbairro = ""
   txtcidade = ""
   txtuf = ""
   mskcep.Mask = "     -   "
   mskcep.Mask = "#####-###"
   txtnatural = ""
   txtprof = ""
   txtpai = ""
   txtmae = ""
   mskfone.Mask = "(   )    -    "
   mskfone.Mask = "(###)####-####"
   mskdtcad.Mask = "  /  /    "
   mskdtcad.Mask = "##/##/####"
   txtempresa = ""
   txtcidtrab = ""
   txtendtrab = ""
   mskfonetrab.Mask = "(   )    -    "
   mskfonetrab.Mask = "(###)####-####"
   mskcelular.Mask = "(  )     -    "
   mskcelular.Mask = "(##)#####-####"
   mskretcart.Mask = "  /  /    "
   mskretcart.Mask = "##/##/####"
   txtemail = ""
   Image2.Picture = LoadPicture("aguia.jpg")
   cmdcad.Enabled = False
   cmdalt.Enabled = False
   cmdexc.Enabled = False
   cmddepend.Enabled = False
   cmdtransf.Enabled = False
   mskcodsocio.SetFocus
End Sub
Private Sub copiasoc()
   Dim wcategoria, wdtcad, wsexo, westciv, wdtnasc, wdtstat, wsituacao
   If cmbcondpag = "Integral" Then
      wcategoria = "01"
   ElseIf cmbcondpag = "Isento" Then
      wcategoria = "10"
   ElseIf cmbcondpag = "50% isento" Then
      wcategoria = "15"
   End If
   If IsDate(mskdtcad) Then wdtcad = mskdtcad Else wdtcad = "1111/11/11"
   If IsDate(mskretcart) Then wdtstat = mskretcart Else wdtstat = "1111/11/11"
   mskcep.PromptInclude = False
   mskfone.PromptInclude = True
   If cmbsexo = "Masculino" Then
      wsexo = "M"
   ElseIf cmbsexo = "Feminino" Then
      wsexo = "F"
   End If
   If cmbestciv = "Solteiro" Then
      westciv = "S"
   ElseIf cmbestciv = "Casado" Then
      westciv = "C"
   ElseIf cmbestciv = "Divorciado" Then
      westciv = "D"
   ElseIf cmbestciv = "Desquitado" Then
      westciv = "Q"
   ElseIf cmbestciv = "Viúvo" Then
      westciv = "V"
   ElseIf cmbestciv = "Amasiado" Then
      westciv = "A"
   End If
   mskfonetrab.PromptInclude = True
   mskcpf.PromptInclude = False
   mskrg.PromptInclude = False
   If IsDate(mskdtnasc) Then wdtnasc = mskdtnasc Else wdtnasc = "1111/11/11"
   mskcodsocio.PromptInclude = False
   If Not IsNull(tbsocio!situacao) Then wsituacao = tbsocio!situacao Else wsituacao = ""
   fechasocio
   tbsocio.Open "select inseridelsocio ('" & mskcodsocio & "', '" & txtnome & "', " _
   & "'" & wcategoria & "', '" & wsituacao & "', '" & Format(wdtcad, "yyyy/mm/dd") & "', '" & txtendereco & "', '" & txtbairro & "', " _
   & "'" & txtcidade & "', '" & txtuf & "', '" & mskcep & "', '" & mskfone & "', " _
   & "'" & wsexo & "', '" & westciv & "', '" & txtnatural & "', '" & txtprof & "', " _
   & "'" & txtempresa & "', '" & txtendtrab & "', '" & txtcidtrab & "', " _
   & "'" & mskfonetrab & "', '" & mskcpf & "', '" & mskrg & "', '" & txtpai & "', " _
   & "'" & txtmae & "', '" & Format(wdtnasc, "yyyy/mm/dd") & "', '" & txtemail & "', '" & mskcelular & "', '" & Format(wdtstat, "yyyy/mm/dd") & "')", BancoSQL
   mskcodsocio.PromptInclude = True
   mskcep.PromptInclude = True
   mskcpf.PromptInclude = True
   mskrg.PromptInclude = True
End Sub

Private Sub copiadep()
   mskcodsocio.PromptInclude = False
   fechadeldepend
   tbdeldepend.Open "select * from inserideldep ('" & mskcodsocio & "')", BancoSQL
   mskcodsocio.PromptInclude = True
End Sub
Private Sub copiatitu()
   mskcodsocio.PromptInclude = False
   fechadelmenstitu
   tbdelmenstitu.Open "select * from inseridelmenstitu ('" & mskcodsocio & "')", BancoSQL
   mskcodsocio.PromptInclude = True
End Sub
Private Sub copiadiv()
   mskcodsocio.PromptInclude = False
   fechadeldivida
   tbdeldivida.Open "select * from inserideldivida ('" & mskcodsocio & "')", BancoSQL
   mskcodsocio.PromptInclude = True
End Sub

Private Sub copiamensal()
   mskcodsocio.PromptInclude = False
   fechadelmenscarn
   tbdelmenscarn.Open "select * from inseridelmenscarn ('" & mskcodsocio & "')", BancoSQL
   mskcodsocio.PromptInclude = True
End Sub

Private Sub fechasocio()
   On Error GoTo sai
   tbsocio.Close
sai:
End Sub

Private Sub fechadeldepend()
   On Error GoTo sai
   tbdeldepend.Close
sai:
End Sub

Private Sub fechamenscarn()
   On Error GoTo sai
   tbmenscarn.Close
sai:
End Sub

Private Sub fechadepend()
   On Error GoTo sai
   tbdepend.Close
sai:
End Sub

Private Sub fechadelsoc()
   On Error GoTo sai
   tbdelsoc.Close
sai:
End Sub

Private Sub fechadelmenstitu()
   On Error GoTo sai
   tbdelmenstitu.Close
sai:
End Sub

Private Sub fechadeldivida()
   On Error GoTo sai
   tbdeldivida.Close
sai:
End Sub

Private Sub fechadelmenscarn()
   On Error GoTo sai
   tbdelmenscarn.Close
sai:
End Sub
