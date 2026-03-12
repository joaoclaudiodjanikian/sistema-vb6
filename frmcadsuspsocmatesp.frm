VERSION 5.00
Object = "{0C8DE9F2-EAFC-44DF-A13F-B5A9B36ED780}#2.0#0"; "lvButton.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmcadsuspsocmatesp 
   Caption         =   "Cadastro de suspensão de sócio - Material Esportivo"
   ClientHeight    =   8400
   ClientLeft      =   4275
   ClientTop       =   2370
   ClientWidth     =   10890
   LinkTopic       =   "Form1"
   ScaleHeight     =   8400
   ScaleWidth      =   10890
   Begin MSDataGridLib.DataGrid dbgridsocio 
      Height          =   5700
      Left            =   1365
      TabIndex        =   6
      Top             =   1800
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
         MarqueeStyle    =   3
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
      Height          =   5070
      Left            =   1365
      TabIndex        =   7
      Top             =   2430
      Visible         =   0   'False
      Width           =   8145
      _ExtentX        =   14367
      _ExtentY        =   8943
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
         Caption         =   "CÓD DEP"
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
         DataField       =   "dtnasc"
         Caption         =   "DATA NASCIMENTO"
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
      BeginProperty Column05 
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
            ColumnWidth     =   1395,213
         EndProperty
         BeginProperty Column01 
            DividerStyle    =   6
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   1395,213
         EndProperty
         BeginProperty Column02 
            DividerStyle    =   6
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   4004,788
         EndProperty
         BeginProperty Column03 
            DividerStyle    =   6
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   1395,213
         EndProperty
         BeginProperty Column04 
            DividerStyle    =   6
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
         EndProperty
         BeginProperty Column05 
            DividerStyle    =   6
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   1005,165
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dbgridsuspensao 
      Height          =   4980
      Left            =   1365
      TabIndex        =   8
      Top             =   2430
      Visible         =   0   'False
      Width           =   8145
      _ExtentX        =   14367
      _ExtentY        =   8784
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
      Caption         =   "TABELA DE PERÍODO DE SÓCIOS SUSPENSOS"
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "dataini"
         Caption         =   "DATA INICIAL"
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
            ColumnWidth     =   1995,024
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   1995,024
         EndProperty
      EndProperty
   End
   Begin MSMask.MaskEdBox mskdtfim 
      Height          =   300
      Left            =   3690
      TabIndex        =   5
      Top             =   2940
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
   Begin VB.TextBox txtnomedep 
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
      Left            =   2715
      MaxLength       =   30
      TabIndex        =   3
      Top             =   2100
      Width           =   3960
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
      Left            =   2730
      MaxLength       =   40
      TabIndex        =   1
      Top             =   1455
      Width           =   3945
   End
   Begin MSMask.MaskEdBox mskcodsocio 
      Height          =   300
      Left            =   1605
      TabIndex        =   0
      Top             =   1455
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
   Begin MSMask.MaskEdBox mskdtini 
      Height          =   300
      Left            =   1575
      TabIndex        =   4
      Top             =   2955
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
   Begin lvButton.lvButtons_H cmdlimpa 
      Height          =   690
      Left            =   7230
      TabIndex        =   9
      Top             =   4035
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
      Image           =   "frmcadsuspsocmatesp.frx":0000
      ImgSize         =   24
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdfim 
      Height          =   690
      Left            =   6015
      TabIndex        =   10
      Top             =   4035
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
      Image           =   "frmcadsuspsocmatesp.frx":3052
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdexc 
      Height          =   690
      Left            =   4800
      TabIndex        =   11
      Top             =   4035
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
      Image           =   "frmcadsuspsocmatesp.frx":33A4
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdalt 
      Height          =   690
      Left            =   3585
      TabIndex        =   12
      Top             =   4035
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
      Image           =   "frmcadsuspsocmatesp.frx":63F6
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdcad 
      Height          =   690
      Left            =   2370
      TabIndex        =   13
      Top             =   4035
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
      Image           =   "frmcadsuspsocmatesp.frx":9448
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin MSMask.MaskEdBox mskdep 
      Height          =   300
      Left            =   1590
      TabIndex        =   2
      Top             =   2100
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
   Begin VB.Label Label3 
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
      Left            =   1605
      TabIndex        =   19
      Top             =   1890
      Width           =   720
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
      Left            =   2730
      TabIndex        =   18
      Top             =   1890
      Width           =   495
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
      Left            =   2745
      TabIndex        =   17
      Top             =   1260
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
      Left            =   1620
      TabIndex        =   16
      Top             =   1245
      Width           =   855
   End
   Begin VB.Label Label21 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data início"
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
      Left            =   1620
      TabIndex        =   15
      Top             =   2730
      Width           =   945
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data final"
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
      Left            =   3690
      TabIndex        =   14
      Top             =   2730
      Width           =   840
   End
   Begin VB.Image Image2 
      BorderStyle     =   1  'Fixed Single
      Height          =   1575
      Left            =   6915
      Picture         =   "frmcadsuspsocmatesp.frx":C49A
      Stretch         =   -1  'True
      Top             =   1440
      Width           =   1215
   End
   Begin VB.Image Image3 
      BorderStyle     =   1  'Fixed Single
      Height          =   1575
      Left            =   8265
      Picture         =   "frmcadsuspsocmatesp.frx":D978
      Stretch         =   -1  'True
      Top             =   1440
      Width           =   1215
   End
   Begin VB.Image Image1 
      Height          =   8370
      Left            =   0
      Picture         =   "frmcadsuspsocmatesp.frx":EE56
      Stretch         =   -1  'True
      Top             =   -15
      Width           =   10890
   End
End
Attribute VB_Name = "frmcadsuspsocmatesp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbsocio As New ADODB.Recordset
Dim tbdepend As New ADODB.Recordset
Dim tbsuspensao As New ADODB.Recordset

Private Sub cmdalt_Click()
   mskdep.PromptInclude = False
   If Trim(mskdep) = "" Then mskdep = "0"
   mskdep.PromptInclude = True
   BancoSQL.Execute "update suspensao_matesport set dataini = '" & Format(mskdtini, "yyyy-mm-dd") & "', datafim = '" & Format(mskdtfim, "yyyy-mm-dd") & "' " _
                   & "where codsoc = '" & Replace(mskcodsocio, "-", "") & "' and coddep = '" & mskdep & "'"
   limpacampos
End Sub

Private Sub cmdcad_Click()
   mskdep.PromptInclude = False
   If Trim(mskdep) = "" Then mskdep = "0"
   mskdep.PromptInclude = True
   BancoSQL.Execute "insert into suspensao_matesport (codsoc, coddep, dataini, datafim) values ('" & Replace(mskcodsocio, "-", "") & "', '" & mskdep & "', " _
                   & "'" & Format(mskdtini, "yyyy-mm-dd") & "', '" & Format(mskdtfim, "yyyy-mm-dd") & "')"
   limpacampos
End Sub

Private Sub cmdexc_Click()
   If MsgBox("Deseja excluir mesmo o registro", vbQuestion + vbYesNo, "Atenção") = vbYes Then
      mskdep.PromptInclude = False
      If Trim(mskdep) = "" Then mskdep = "0"
      mskdep.PromptInclude = True
      BancoSQL.Execute "delete from suspensao_matesport where codsoc = '" & Replace(mskcodsocio, "-", "") & "' and coddep = '" & mskdep & "' and " _
                     & "cast(dataini as date) = '" & Format(mskdtini, "yyyymmdd") & "' and cast(datafim as date) = '" & Format(mskdtfim, "yyyymmdd") & "'"
   End If
   limpacampos
End Sub

Private Sub cmdfim_Click()
   Unload Me
End Sub

Private Sub cmdlimpa_Click()
   limpacampos
End Sub

Private Sub dbgriddep_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If Not tbdepend.EOF Then
         With tbdepend
            If mskcodsocio = " -    " Then
               fechasocio
               tbsocio.Open "select * from pesqsoccod ('" & tbdepend!codsoc & "')", BancoSQL
               If Not tbsocio.EOF Then
                  mskcodsocio.PromptInclude = False
                  If Not IsNull(tbsocio!codsoc) Then mskcodsocio = Trim(tbsocio!codsoc)
                  mskcodsocio.PromptInclude = True
                  If Not IsNull(tbsocio!nome) Then txtnome = Trim(tbsocio!nome)
               End If
            End If
            mskdep.PromptInclude = False
            If Not IsNull(!seqdep) Then mskdep = Trim(!seqdep)
            mskdep.PromptInclude = True
            If Not IsNull(!nome) Then txtnomedep = Trim(!nome)
            On Error GoTo erro1
            Image3.Picture = LoadPicture(Trim(mskcodsocio) + Trim(mskdep) + ".jpg")
            GoTo pula
erro1:
            Image3.Picture = LoadPicture("aguia.jpg")
         End With
      End If
pula:
      dbgriddep.Visible = False
      mskdtini.SetFocus
   End If
End Sub

Private Sub dbgridsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If Not tbsocio.EOF Then
         mskcodsocio.PromptInclude = False
         mskcodsocio = tbsocio!codsoc
         mskcodsocio.PromptInclude = True
         txtnome = Trim(tbsocio!nome)
         On Error GoTo erro2
         Image2.Picture = LoadPicture(Replace(mskcodsocio, "-", "") + ".jpg")
         GoTo pula
erro2:
         Image2.Picture = LoadPicture("aguia.jpg")
      End If
pula:
      dbgridsocio.Visible = False
      mskdep.SetFocus
   End If
End Sub

Private Sub dbgridsuspensao_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If Not tbsuspensao.EOF Then
         If MsgBox("Deseja alterar a(s) data(s) deste registro", vbQuestion + vbYesNo, "Atenção") = vbYes Then
            mskdtini.PromptInclude = False
            mskdtfim.PromptInclude = False
            mskdtini = tbsuspensao!dataini
            mskdtfim = tbsuspensao!datafim
            mskdtini.PromptInclude = True
            mskdtfim.PromptInclude = True
            cmdcad.Enabled = False
            cmdalt.Enabled = True
            cmdexc.Enabled = True
         Else
            cmdcad.Enabled = True
            cmdalt.Enabled = False
            cmdexc.Enabled = False
         End If
         dbgridsuspensao.Visible = False
         mskdtini.SetFocus
      End If
   End If
End Sub

Private Sub mskcodsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If mskcodsocio <> " -    " Then
         fechasocio
         tbsocio.Open "select * from pesqsoccod ('" & Replace(mskcodsocio, "-", "") & "')", BancoSQL
         If Not tbsocio.EOF Then
            txtnome = Trim(tbsocio!nome)
            On Error GoTo erro2
            Image2.Picture = LoadPicture(Replace(mskcodsocio, "-", "") + ".jpg")
            GoTo pula
erro2:
            Image2.Picture = LoadPicture("aguia.jpg")
pula:
            mskdep.SetFocus
         End If
      Else
         fechasocio
         tbsocio.Open "select * from pesqsocnome ('" & txtnome & "')", BancoSQL
         If Not tbsocio.EOF Then
            Set dbgridsocio.DataSource = tbsocio
            dbgridsocio.Visible = True
            dbgridsocio.SetFocus
         End If
      End If
   End If
End Sub

Private Sub mskdep_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If Trim(mskdep) <> "" Then
         mskcodsocio.PromptInclude = False
         fechadepend
         tbdepend.Open "select * from pesqdepcodseq ('" & mskcodsocio & "', '" & mskdep & "')", BancoSQL
         If Not tbdepend.EOF Then
            With tbdepend
               If Not IsNull(!nome) Then txtnomedep = Trim(!nome)
               On Error GoTo erro2
               Image3.Picture = LoadPicture(Trim(mskcodsocio) + Trim(mskdep) + ".jpg")
               GoTo pula
erro2:
               Image3.Picture = LoadPicture("aguia.jpg")
            End With
pula:
         End If
         mskdtini.SetFocus
      Else
         fechadepend
         tbdepend.Open "select * from pesqdepnomecod ('" & txtnomedep & "', '" & Replace(mskcodsocio, "-", "") & "')", BancoSQL
         If Not tbdepend.EOF Then
            Set dbgriddep.DataSource = tbdepend
            dbgriddep.Visible = True
            dbgriddep.SetFocus
         End If
      End If
   End If
End Sub

Private Sub mskdtini_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If mskdtini = "  /  /    " Then
         If mskcodsocio <> " -    " Then
            mskdep.PromptInclude = False
            If Trim(mskdep) = "" Then mskdep = "0"
            mskdep.PromptInclude = True
            fechasuspensao
            tbsuspensao.Open "select * from suspensao_matesport where codsoc = '" & Replace(mskcodsocio, "-", "") & "' and coddep = '" & mskdep & "'", BancoSQL
            If Not tbsuspensao.EOF Then
               Set dbgridsuspensao.DataSource = tbsuspensao
               dbgridsuspensao.Visible = True
               dbgridsuspensao.SetFocus
            End If
         End If
      ElseIf IsDate(mskdtini) Then
         cmdcad.Enabled = True
         cmdalt.Enabled = False
         cmdexc.Enabled = False
         mskdtfim.SetFocus
      End If
   End If
End Sub

Private Sub fechasocio()
   On Error GoTo sai
   tbsocio.Close
sai:
End Sub

Private Sub fechadepend()
   On Error GoTo sai
   tbdepend.Close
sai:
End Sub

Private Sub fechasuspensao()
   On Error GoTo sai
   tbsuspensao.Close
sai:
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
      End If
   End If
End Sub

Private Sub limpacampos()
   mskcodsocio.Mask = " -    "
   mskcodsocio.Mask = "#-####"
   txtnome = ""
   mskdep.Mask = "  "
   mskdep.Mask = "##"
   txtnomedep = ""
   mskdtini.Mask = "  /  /    "
   mskdtini.Mask = "##/##/####"
   mskdtfim.Mask = "  /  /    "
   mskdtfim.Mask = "##/##/####"
   cmdcad.Enabled = False
   cmdalt.Enabled = False
   cmdexc.Enabled = False
   Image2.Picture = LoadPicture("aguia.jpg")
   Image3.Picture = LoadPicture("aguia.jpg")
   mskcodsocio.SetFocus
End Sub

Private Sub txtnomedep_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If mskdep = "  " Then
         fechadepend
         tbdepend.Open "select * from pesqdepnomecod ('" & txtnomedep & "', '" & Replace(mskcodsocio, "-", "") & "')", BancoSQL
         If Not tbdepend.EOF Then
            Set dbgriddep.DataSource = tbdepend
            dbgriddep.Visible = True
            dbgriddep.SetFocus
         End If
      End If
   End If
End Sub
