VERSION 5.00
Object = "{0C8DE9F2-EAFC-44DF-A13F-B5A9B36ED780}#2.0#0"; "lvButton.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmrecdiv 
   ClientHeight    =   7530
   ClientLeft      =   6465
   ClientTop       =   1575
   ClientWidth     =   10035
   LinkTopic       =   "Form1"
   ScaleHeight     =   13.282
   ScaleMode       =   7  'Centimeter
   ScaleWidth      =   17.701
   Begin MSDataGridLib.DataGrid gridreserva 
      Height          =   3555
      Left            =   1275
      TabIndex        =   56
      Top             =   2355
      Visible         =   0   'False
      Width           =   7290
      _ExtentX        =   12859
      _ExtentY        =   6271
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
      Caption         =   "RESERVAS EFETUADAS"
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "codmov"
         Caption         =   "CÓD. MOV."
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
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   7,938
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dbgridsocio 
      Height          =   4080
      Left            =   1275
      TabIndex        =   53
      Top             =   2535
      Visible         =   0   'False
      Width           =   7335
      _ExtentX        =   12938
      _ExtentY        =   7197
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
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   8,811
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame25 
      Caption         =   "Evento"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1440
      Left            =   4320
      TabIndex        =   65
      Top             =   4500
      Visible         =   0   'False
      Width           =   4410
      Begin VB.TextBox txtdescevento 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   1170
         TabIndex        =   67
         Top             =   240
         Width           =   3060
      End
      Begin MSMask.MaskEdBox mskhoras 
         Height          =   300
         Left            =   1170
         TabIndex        =   66
         Top             =   780
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   529
         _Version        =   393216
         MaxLength       =   5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "##:##"
         PromptChar      =   " "
      End
      Begin VB.Label Label26 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   69
         Top             =   300
         Width           =   930
      End
      Begin VB.Label Label25 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Horário:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   345
         TabIndex        =   68
         Top             =   825
         Width           =   690
      End
   End
   Begin VB.Frame Frame26 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   4320
      TabIndex        =   62
      Top             =   4980
      Visible         =   0   'False
      Width           =   4410
      Begin VB.TextBox txtpresidente 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   1170
         TabIndex        =   63
         Top             =   240
         Width           =   3060
      End
      Begin VB.Label Label24 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Presidente:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   64
         Top             =   300
         Width           =   975
      End
   End
   Begin VB.Frame Frame27 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   5415
      TabIndex        =   59
      Top             =   5025
      Visible         =   0   'False
      Width           =   2385
      Begin VB.TextBox txtquiosque 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   1170
         TabIndex        =   60
         ToolTipText     =   "DIGITE ""T"" PARA CHURRASQUEIRA DO TÊNIS, ""C"" CHURRASQUEIRA GRANDE, ""S"" SALÃO SOCIAL"
         Top             =   240
         Width           =   675
      End
      Begin VB.Label Label23 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Quiosque:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   61
         Top             =   345
         Width           =   870
      End
   End
   Begin VB.Frame Frame24 
      Caption         =   "Relatórios"
      Height          =   705
      Left            =   5040
      TabIndex        =   57
      Top             =   5895
      Width           =   3630
      Begin VB.ComboBox cmbrelat 
         Height          =   315
         ItemData        =   "frmrecdiv.frx":0000
         Left            =   75
         List            =   "frmrecdiv.frx":0010
         TabIndex        =   58
         Top             =   240
         Width           =   3450
      End
   End
   Begin MSDataGridLib.DataGrid dbgridtaxas 
      Height          =   3615
      Left            =   1350
      TabIndex        =   54
      Top             =   2550
      Visible         =   0   'False
      Width           =   7335
      _ExtentX        =   12938
      _ExtentY        =   6376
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
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   7,064
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   4,419
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   4,419
         EndProperty
      EndProperty
   End
   Begin VB.Frame fracheque 
      Caption         =   "CHEQUE"
      Height          =   2505
      Left            =   1350
      TabIndex        =   15
      Top             =   2520
      Visible         =   0   'False
      Width           =   7335
      Begin VB.TextBox txtnomebanco 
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
         Left            =   1470
         Locked          =   -1  'True
         MaxLength       =   30
         TabIndex        =   18
         Top             =   480
         Width           =   4830
      End
      Begin VB.TextBox txtagencia 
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
         Left            =   1470
         Locked          =   -1  'True
         MaxLength       =   30
         TabIndex        =   17
         Top             =   1110
         Width           =   4815
      End
      Begin VB.TextBox txtncheque 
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
         Left            =   195
         MaxLength       =   8
         TabIndex        =   16
         Top             =   1785
         Width           =   1230
      End
      Begin MSMask.MaskEdBox mskbanco 
         Height          =   300
         Left            =   195
         TabIndex        =   19
         Top             =   480
         Width           =   1050
         _ExtentX        =   1852
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16382457
         ForeColor       =   10509827
         MaxLength       =   3
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "###"
         PromptChar      =   " "
      End
      Begin MSMask.MaskEdBox mskagencia 
         Height          =   300
         Left            =   195
         TabIndex        =   20
         Top             =   1110
         Width           =   1050
         _ExtentX        =   1852
         _ExtentY        =   529
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16382457
         ForeColor       =   10509827
         MaxLength       =   4
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Mask            =   "####"
         PromptChar      =   " "
      End
      Begin MSMask.MaskEdBox mskvctoch 
         Height          =   300
         Left            =   2115
         TabIndex        =   21
         Top             =   1785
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
      Begin MSMask.MaskEdBox mskvalcheque 
         Height          =   300
         Left            =   4680
         TabIndex        =   22
         Top             =   1785
         Width           =   1590
         _ExtentX        =   2805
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
         Format          =   "$#,##0.00;($#,##0.00)"
         PromptChar      =   " "
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cód banco"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   195
         Left            =   195
         TabIndex        =   29
         Top             =   270
         Width           =   930
      End
      Begin VB.Label Label15 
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
         ForeColor       =   &H00404040&
         Height          =   195
         Left            =   1470
         TabIndex        =   28
         Top             =   270
         Width           =   495
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Agência"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   195
         Left            =   195
         TabIndex        =   27
         Top             =   900
         Width           =   705
      End
      Begin VB.Label Label17 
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
         ForeColor       =   &H00404040&
         Height          =   195
         Left            =   1485
         TabIndex        =   26
         Top             =   900
         Width           =   495
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nº cheque"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   195
         Left            =   195
         TabIndex        =   25
         Top             =   1575
         Width           =   915
      End
      Begin VB.Label Label19 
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
         ForeColor       =   &H00404040&
         Height          =   195
         Left            =   2115
         TabIndex        =   24
         Top             =   1575
         Width           =   1455
      End
      Begin VB.Label Label20 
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
         ForeColor       =   &H00404040&
         Height          =   195
         Left            =   4680
         TabIndex        =   23
         Top             =   1575
         Width           =   930
      End
   End
   Begin MSDataGridLib.DataGrid dbgridvisita 
      Height          =   4185
      Left            =   1200
      TabIndex        =   55
      Top             =   2505
      Visible         =   0   'False
      Width           =   7365
      _ExtentX        =   12991
      _ExtentY        =   7382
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
      Caption         =   "TABELA DE VISITANTES"
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "cocdsoc"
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
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   7,938
         EndProperty
      EndProperty
   End
   Begin VB.ComboBox cmbtipopes 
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
      ItemData        =   "frmrecdiv.frx":0064
      Left            =   6705
      List            =   "frmrecdiv.frx":006E
      TabIndex        =   51
      Top             =   1620
      Width           =   1785
   End
   Begin VB.TextBox txtdoc 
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
      MaxLength       =   8
      TabIndex        =   0
      Top             =   1620
      Width           =   1290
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
      Left            =   2985
      Locked          =   -1  'True
      MaxLength       =   40
      TabIndex        =   46
      Top             =   2160
      Width           =   5490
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
      Left            =   2985
      Locked          =   -1  'True
      MaxLength       =   30
      TabIndex        =   42
      Top             =   2730
      Width           =   5490
   End
   Begin VB.TextBox txtcodtaxa 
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
      MaxLength       =   3
      TabIndex        =   40
      Top             =   2730
      Width           =   1050
   End
   Begin VB.ComboBox cmbtiplanc 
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
      ItemData        =   "frmrecdiv.frx":0084
      Left            =   6720
      List            =   "frmrecdiv.frx":008E
      TabIndex        =   38
      Top             =   3300
      Width           =   1785
   End
   Begin VB.TextBox txttotal 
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
      Left            =   4980
      Locked          =   -1  'True
      MaxLength       =   12
      TabIndex        =   36
      Top             =   3300
      Width           =   1380
   End
   Begin VB.TextBox txtvalunit 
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
      Left            =   3135
      Locked          =   -1  'True
      MaxLength       =   12
      TabIndex        =   2
      Top             =   3300
      Width           =   1380
   End
   Begin VB.TextBox txtquant 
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
      MaxLength       =   3
      TabIndex        =   1
      Top             =   3300
      Width           =   1290
   End
   Begin VB.ComboBox cmbformpag 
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
      ItemData        =   "frmrecdiv.frx":00AB
      Left            =   6720
      List            =   "frmrecdiv.frx":00BE
      TabIndex        =   5
      Top             =   3885
      Width           =   1785
   End
   Begin MSMask.MaskEdBox mskdtpag 
      Height          =   300
      Left            =   1410
      TabIndex        =   3
      Top             =   3885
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
      Left            =   1410
      MaxLength       =   40
      TabIndex        =   6
      Top             =   4530
      Width           =   7065
   End
   Begin lvButton.lvButtons_H cmdrecibo 
      Height          =   690
      Left            =   1380
      TabIndex        =   14
      Top             =   5100
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   1217
      Caption         =   "&Recibo"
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
      Image           =   "frmrecdiv.frx":00F8
      ImgSize         =   32
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdlimpa 
      Height          =   690
      Left            =   7380
      TabIndex        =   9
      Top             =   5100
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
      Image           =   "frmrecdiv.frx":096F
      ImgSize         =   24
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdfim 
      Height          =   690
      Left            =   6165
      TabIndex        =   10
      Top             =   5100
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
      Image           =   "frmrecdiv.frx":39C1
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdexc 
      Height          =   690
      Left            =   4950
      TabIndex        =   11
      Top             =   5100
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
      Image           =   "frmrecdiv.frx":3D13
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdalt 
      Height          =   690
      Left            =   3735
      TabIndex        =   12
      Top             =   5100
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
      Image           =   "frmrecdiv.frx":6D65
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdcad 
      Height          =   690
      Left            =   2520
      TabIndex        =   13
      Top             =   5100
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
      Image           =   "frmrecdiv.frx":9DB7
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin VB.Frame Frame23 
      Caption         =   "Impressoras"
      Height          =   705
      Left            =   1380
      TabIndex        =   7
      Top             =   5895
      Width           =   3630
      Begin VB.ComboBox cboimpressora 
         Height          =   315
         Left            =   75
         TabIndex        =   8
         Top             =   240
         Width           =   3450
      End
   End
   Begin MSComDlg.CommonDialog cll 
      Left            =   150
      Top             =   720
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSMask.MaskEdBox mskdtreserva 
      Height          =   300
      Left            =   3930
      TabIndex        =   4
      Top             =   3885
      Width           =   1545
      _ExtentX        =   2725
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
      TabIndex        =   44
      Top             =   2160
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
   Begin MSMask.MaskEdBox mskdtmov 
      Height          =   300
      Left            =   3630
      TabIndex        =   49
      Top             =   1620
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
   Begin VB.Label Label22 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo de pessoa"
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
      Left            =   6705
      TabIndex        =   52
      Top             =   1410
      Width           =   1320
   End
   Begin VB.Label Label21 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data movimento"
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
      Left            =   3630
      TabIndex        =   50
      Top             =   1410
      Width           =   1380
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Documento"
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
      TabIndex        =   48
      Top             =   1410
      Width           =   975
   End
   Begin VB.Label Label12 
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
      Left            =   2985
      TabIndex        =   47
      Top             =   1950
      Width           =   495
   End
   Begin VB.Label Label11 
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
      Left            =   1410
      TabIndex        =   45
      Top             =   1950
      Width           =   600
   End
   Begin VB.Label Label10 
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
      Left            =   2985
      TabIndex        =   43
      Top             =   2520
      Width           =   870
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Código taxa"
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
      TabIndex        =   41
      Top             =   2520
      Width           =   1020
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo de lançamento"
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
      Left            =   6720
      TabIndex        =   39
      Top             =   3090
      Width           =   1695
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Valor total"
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
      Left            =   4980
      TabIndex        =   37
      Top             =   3090
      Width           =   885
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Valor unitário"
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
      Left            =   3135
      TabIndex        =   35
      Top             =   3090
      Width           =   1140
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Quantidade"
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
      TabIndex        =   34
      Top             =   3090
      Width           =   990
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Forma de pagamento"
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
      Left            =   6720
      TabIndex        =   33
      Top             =   3675
      Width           =   1785
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data da reserva"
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
      Left            =   3930
      TabIndex        =   32
      Top             =   3675
      Width           =   1380
   End
   Begin VB.Label Label2 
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
      Left            =   1410
      TabIndex        =   31
      Top             =   3675
      Width           =   1680
   End
   Begin VB.Label Label1 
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
      Left            =   1410
      TabIndex        =   30
      Top             =   4320
      Width           =   765
   End
   Begin VB.Image Image1 
      Height          =   7515
      Left            =   0
      Picture         =   "frmrecdiv.frx":CE09
      Stretch         =   -1  'True
      Top             =   -15
      Width           =   10020
   End
End
Attribute VB_Name = "frmrecdiv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbrecibo As New ADODB.Recordset
Dim tbarqmov As New ADODB.Recordset
Dim tbarqmov_pesq As New ADODB.Recordset
Dim tbvisita As New ADODB.Recordset
Dim tbsocio As New ADODB.Recordset
Dim tbtaxas As New ADODB.Recordset
Dim tbcheque As New ADODB.Recordset
Dim tbreserva As New ADODB.Recordset
Dim tbbanco As New ADODB.Recordset
Dim tbextenso As New ADODB.Recordset
Dim objword As Word.Application
Dim wrec, wcodmov As Double
Dim impressoras As Printer
Dim mes As String * 9
Dim frase, frase1, frase2, frase3 As String
Dim i, j, m, n, wnumero, n1, n2, n3 As Integer
Dim K As Double
Dim wjur, wjur1, wdesc, wvalor, wmult As Double

Private Sub cmbformpag_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If cmbformpag = "Cheque" Then
         fracheque.Visible = True
         mskbanco.SetFocus
      Else
         txthist.SetFocus
      End If
   End If
End Sub

Private Sub cmbrelat_KeyDown(KeyCode As Integer, Shift As Integer)
   Dim temp As String
   Set objword = New Word.Application
   If KeyCode = vbKeyReturn Then
      If cmbrelat = "CHURRASQUEIRA GRANDE" Then
         Frame25.Visible = True
         txtdescevento.SetFocus
      ElseIf cmbrelat = "SALÃO SOCIAL - SÓCIO" Then
         Frame26.Visible = True
         txtpresidente.SetFocus
      ElseIf cmbrelat = "QUIOSQUE" Then
         Frame27.Visible = True
         txtquiosque.SetFocus
      End If
   End If
End Sub

Private Sub cmbtiplanc_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskdtpag.SetFocus
End Sub

Private Sub cmbtipopes_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskcodsocio.SetFocus
End Sub

Private Sub cmdalt_Click()
   Dim wtipopessoa, wsitua, wtipgto, wdtmov, wdtpag
   If IsDate(mskdtmov) Then
      wdtmov = mskdtmov
   Else
      wdtmov = "1111/11/11"
   End If
   If cmbtipopes = "Sócio" Then
      wtipopessoa = "S"
   ElseIf cmbtipopes = "Visitante" Then
      wtipopessoa = "V"
   End If
   mskcodsocio.PromptInclude = False
   If cmbtiplanc = "Cheque calção" Then
      wsitua = "C"
   ElseIf cmbtiplanc = "Dinheiro" Then
      wsitua = "D"
   End If
   If IsDate(mskdtpag) Then
      wdtpag = mskdtpag
   Else
      wdtpag = "1111/11/11"
   End If
   If cmbformpag = "Cheque" Then
      wtipgto = "C"
   ElseIf cmbformpag = "Dinheiro" Then
      wtipgto = "D"
   ElseIf cmbformpag = "Cartão Crédito" Then
      wtipgto = "R"
   ElseIf cmbformpag = "Cartão Débito" Then
      wtipgto = "T"
   ElseIf cmbformpag = "Pix" Then
      wtipgto = "P"
   End If
   mskcodsocio.PromptInclude = False
   fechaarqmov
   tbarqmov.Open "select alteraarqmov ('" & txtdoc & "', '" & Format(wdtmov, "yyyy/mm/dd") & "', " _
               & "'" & wtipopessoa & "', '" & mskcodsocio & "', '" & txtcodtaxa & "', '" & txtquant & "', " _
               & "'" & Replace(CDbl(txttotal), ",", ".") & "', '" & Replace(CDbl(txttotal), ",", ".") & "', '" & wsitua & "', " _
               & "'" & Format(wdtpag, "yyyy/mm/dd") & "', '" & wtipgto & "', '" & txthist & "')", BancoSQL
   mskcodsocio.PromptInclude = True
   BancoSQL.Execute "update reserva set " _
                  & "codtax = '" & txtcodtaxa & "', " _
                  & "dtresv = '" & Format(mskdtreserva, "yyyy/mm/dd") & "' " _
                  & "where codmov = '" & txtdoc & "'"
   cmdalt.Enabled = False
   cmdexc.Enabled = False
   cmdrecibo.Enabled = True
End Sub

Private Sub cmdcad_Click()
   Dim wtipopessoa, wsitua, wtipgto, wdtmov, wdtpag
   BancoSQL.Execute "update recibo set codmov = '" & txtdoc & "'"
   If IsDate(mskdtmov) Then
      wdtmov = mskdtmov
   Else
      wdtmov = "1111/11/11"
   End If
   If cmbtipopes = "Sócio" Then
      wtipopessoa = "S"
   ElseIf cmbtipopes = "Visitante" Then
      wtipopessoa = "V"
   End If
   mskcodsocio.PromptInclude = False
   If cmbtiplanc = "Cheque calção" Then
      wsitua = "C"
   ElseIf cmbtiplanc = "Dinheiro" Then
      wsitua = "D"
   End If
   If IsDate(mskdtpag) Then
      wdtpag = mskdtpag
   Else
      wdtpag = "1111/11/11"
   End If
   If cmbformpag = "Cheque" Then
      wtipgto = "C"
   ElseIf cmbformpag = "Dinheiro" Then
      wtipgto = "D"
   ElseIf cmbformpag = "Cartão Crédito" Then
      wtipgto = "R"
   ElseIf cmbformpag = "Cartão Débito" Then
      wtipgto = "T"
   ElseIf cmbformpag = "Pix" Then
      wtipgto = "P"
   End If
   mskcodsocio.PromptInclude = False
   fechaarqmov
   tbarqmov.Open "select inseriarqmov ('" & txtdoc & "', 'X', '" & wtipopessoa & "', '" & mskcodsocio & "', " _
               & "'" & Format(wdtmov, "yyyy/mm/dd") & "', '" & Format(wdtpag, "yyyy/mm/dd") & "', '" & Replace(CDbl(txttotal), ",", ".") & "', " _
               & "'" & Replace(CDbl(txttotal), ",", ".") & "', 0, 0, 0, '" & txtcodtaxa & "', " _
               & "'" & wsitua & "', '" & wtipgto & "', '" & txthist & "', 0, '" & txtdoc & "', 0, '" & txtquant & "')", BancoSQL
   mskcodsocio.PromptInclude = True
   If mskdtreserva = "  /  /    " Then mskdtreserva = "11/11/1111"
   BancoSQL.Execute "insert into reserva (codtax, dtresv, codmov) " _
                  & "values ('" & txtcodtaxa & "', '" & Format(mskdtreserva, "yyyy/mm/dd") & "', '" & txtdoc & "')"
   If mskdtreserva = "11/11/1111" Then mskdtreserva = "  /  /    "
   cmdcad.Enabled = False
   cmdrecibo.Enabled = True
End Sub

Private Sub cmdexc_Click()
   If MsgBox("Deseja excluir, este lançamento", vbQuestion + vbYesNo, "Atenção") = vbYes Then
      BancoSQL.Execute "delete from reserva where codmov = '" & txtdoc & "'"
      BancoSQL.Execute "delete from arqmov where codmov = '" & txtdoc & "'"
      BancoSQL.Execute "delete from cheque where codmov = '" & txtdoc & "'"
   End If
   limpacampos
   cmdcad.Enabled = False
   cmdalt.Enabled = False
   cmdexc.Enabled = False
   cmdrecibo.Enabled = False
End Sub

Private Sub cmdfim_Click()
   Unload Me
End Sub

Private Sub cmdlimpa_Click()
   limpacampos
   cmdcad.Enabled = False
   cmdalt.Enabled = False
   cmdexc.Enabled = False
   cmdrecibo.Enabled = False
End Sub

Private Sub cmdrecibo_Click()
   fechaarqmov
   tbarqmov.Open "select * from pesqarqmovcodmov ('" & txtdoc & "')", BancoSQL
   If Not tbarqmov.EOF Then
      If Not IsNull(tbarqmov!recib) And tbarqmov!recib <> "" Then
         wrec = tbarqmov!recib
      Else
         fecharecibo
         tbrecibo.Open "select * from recibo", BancoSQL
         If Not tbrecibo.EOF Then
            wrec = tbrecibo!recibo + 1
         Else
            wrec = 1
         End If
      End If
   Else
      fecharecibo
      tbrecibo.Open "select * from recibo", BancoSQL
      If Not tbrecibo.EOF Then
         wrec = tbrecibo!recibo + 1
      Else
         wrec = 1
      End If
   End If
   BancoSQL.Execute "update recibo set recibo = '" & wrec & "'"
   For Each impressoras In Printers
       Set Printer = impressoras
       If impressoras.DeviceName = cboimpressora.Text Then Exit For
   Next
'      cll.ShowPrinter
   Printer.FontName = "Courier new"
   Printer.FontSize = 7
   Printer.FontBold = True
   fechaarqmov
   tbarqmov.Open "select * from pesqarqmovcodmov ('" & txtdoc & "')", BancoSQL
   cabecalhoterm1
   Printer.Print "|  Referente a..: " + Space(46 - Len("|  Referente a..: ")) + " |"
   Printer.Print "|  " + txthist; Tab(48); "|"
   Printer.Print "|  Data do evento: " + mskdtreserva; Tab(48); "|"
   fechaarqmov
   tbarqmov.Open "select alteraarqmovrecr ('" & txtdoc & "', '" & wrec & "')", BancoSQL
   Printer.Print "|                                              |"
   Printer.Print "|                                              |"
   Printer.Print "|                                              |"
   Printer.Print "|                                              |"
   Printer.Print "|                                              |"
   Printer.Print "|                                              |"
   Printer.Print "|                   SECRETARIA                 |"
   Printer.Print "------------------------------------------------"
   Printer.EndDoc
End Sub

Private Sub dbgridsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskcodsocio.PromptInclude = False
      mskcodsocio = tbsocio!codsoc
      mskcodsocio.PromptInclude = True
      If Not IsNull(tbsocio!nome) Then txtnome = Trim(tbsocio!nome)
      txtnome.Locked = True
      mskcodsocio.SetFocus
      dbgridsocio.Visible = False
   End If
End Sub

Private Sub dbgridtaxas_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtcodtaxa = tbtaxas!codtax
      If Not IsNull(tbtaxas!Descr) Then txtdescricao = Trim(tbtaxas!Descr)
      txtdescricao.Locked = True
      txtcodtaxa.SetFocus
      dbgridtaxas.Visible = False
   End If
End Sub

Private Sub dbgridvisita_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskcodsocio.PromptInclude = False
      mskcodsocio = tbvisita!codvis
      mskcodsocio.PromptInclude = True
      If Not IsNull(tbvisita!nome) Then txtnome = Trim(tbvisita!nome)
      txtnome.Locked = True
      mskcodsocio.SetFocus
      dbgridvisita.Visible = False
   End If
End Sub

Private Sub Form_Activate()
   fecharecibo
   tbrecibo.Open "select * from recibo", BancoSQL
   If Not tbrecibo.EOF Then
      txtdoc = tbrecibo!codmov + 1
   Else
      txtdoc = 1
   End If
   mskdtmov = Format(Date, "dd/mm/yyyy")
   mskdtpag = Format(Date, "dd/mm/yyyy")
   cmdcad.Enabled = False
   cmdalt.Enabled = False
   cmdexc.Enabled = False
   cmdrecibo.Enabled = False
End Sub

Private Sub Form_Load()
   cboimpressora.Clear
   For i = 0 To Printers.Count - 1
      cboimpressora.AddItem Printers(i).DeviceName
   Next i
   
   If cboimpressora.ListCount > 0 Then cboimpressora.ListIndex = 0
End Sub

Private Sub gridreserva_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyEscape Then
      gridreserva.Visible = False
      cmbformpag.SetFocus
   ElseIf KeyCode = vbKeyReturn Then
      txtdoc = tbreserva!codmov
      gridreserva.Visible = False
      txtdoc.SetFocus
   End If
End Sub

Private Sub mskbanco_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskbanco.PromptInclude = False
      If mskbanco <> "" Then
         fechabanco
         tbbanco.Open "select * from pesqbancocod ('" & mskbanco & "')", BancoSQL
         If Not tbbanco.EOF Then
            With tbbanco
               If Not IsNull(!nombco) Then txtnomebanco = Trim(!nombco)
               mskagencia.PromptInclude = False
               If Not IsNull(!numag) Then mskagencia = Trim(!numag)
               If Not IsNull(!nomag) Then txtagencia = Trim(!nomag)
            End With
         End If
         txtncheque.SetFocus
      End If
   End If
End Sub

Private Sub mskcodsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And mskcodsocio <> " -    " Then
      mskcodsocio.PromptInclude = False
      If cmbtipopes = "Sócio" Then
         fechasocio
         tbsocio.Open "select * from pesqsoccod ('" & mskcodsocio & "')", BancoSQL
         If Not tbsocio.EOF Then
            If Not IsNull(tbsocio!nome) Then txtnome = Trim(tbsocio!nome)
         End If
      ElseIf cmbtipopes = "Visitante" Then
         fechavisita
         tbvisita.Open "select * from pesqvisitacod ('" & mskcodsocio & "')", BancoSQL
         If Not tbvisita.EOF Then
            If Not IsNull(tbvisita!nome) Then txtnome = Trim(tbvisita!nome)
         End If
      End If
      mskcodsocio.PromptInclude = True
      txtcodtaxa.SetFocus
   ElseIf KeyCode = vbKeyF1 Then
      mskcodsocio.Mask = "      "
      mskcodsocio.Mask = "#-####"
      txtnome = ""
      txtnome.Locked = False
      txtnome.SetFocus
   End If
End Sub

Private Sub mskdtmov_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And IsDate(mskdtmov) Then
      mskdtmov = Format(mskdtmov, "dd/mm/yyyy")
      cmbtipopes.SetFocus
   End If
End Sub

Private Sub mskdtpag_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And IsDate(mskdtpag) Then
      mskdtpag = Format(mskdtpag, "dd/mm/yyyy")
      mskdtreserva.SetFocus
   End If
End Sub

Private Sub mskdtreserva_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If mskdtreserva <> "  /  /    " Then
         mskdtreserva = Format(mskdtreserva, "dd/mm/yyyy")
         fechareserva
         On Error GoTo sai
         tbreserva.Open "select * from pesqreservataxadtresv ('" & Format(mskdtreserva, "yyyy/mm/dd") & "')", BancoSQL
         If Not tbreserva.EOF Then
            Set gridreserva.DataSource = tbreserva
            gridreserva.Visible = True
            gridreserva.SetFocus
         End If
      End If
   End If
sai:
End Sub

Private Sub mskhoras_KeyDown(KeyCode As Integer, Shift As Integer)
   Dim wdata As String
   If KeyCode = vbKeyReturn Then
      Frame25.Visible = False
      With objword
         .Documents.Open App.Path & "\CHURRASQUEIRA GRANDE.docx"
      End With
      Call Substitui_Var("@nome", Trim(txtnome))
      Call Substitui_Var("@socio", Mid(mskcodsocio, 1, 1) + "/" + Mid(mskcodsocio, 3, 4))
      Call Substitui_Var("@data", mskdtreserva)
      Call Substitui_Var("@evento", Trim(txtdescevento))
      Call Substitui_Var("@horas", mskhoras)
      wdata = Str(Day(mskdtmov)) + " de " + IIf(Month(mskdtmov) = 1, "janeiro", _
                                   IIf(Month(mskdtmov) = 2, "fevereiro", _
                                   IIf(Month(mskdtmov) = 3, "março", _
                                   IIf(Month(mskdtmov) = 4, "abril", _
                                   IIf(Month(mskdtmov) = 5, "maio", _
                                   IIf(Month(mskdtmov) = 6, "junho", _
                                   IIf(Month(mskdtmov) = 7, "julho", _
                                   IIf(Month(mskdtmov) = 8, "agosto", _
                                   IIf(Month(mskdtmov) = 9, "setembro", _
                                   IIf(Month(mskdtmov) = 10, "outubro", _
                                   IIf(Month(mskdtmov) = 11, "novembro", "dezembro"))))))))))) + _
              " de " + Str(Year(mskdtmov))
      Call Substitui_Var("@dataatual", wdata)
      Call Substitui_Var("@nome1", Trim(txtnome))
      With objword
      '   .Visible = True
         .PrintOut
         Sleep (2000)
         .Quit wdDoNotSaveChanges
      End With
      Set objword = Nothing
   End If
End Sub

Private Sub mskvalcheque_KeyDown(KeyCode As Integer, Shift As Integer)
   Dim wdtmov, wvctoch, wdtbaixa
   If KeyCode = vbKeyReturn Then
      If IsDate(mskdtmov) Then wdtmov = mskdtmov
      If IsDate(mskvctoch) Then wvctoch = mskvctoch
      If Format(wvctoch, "yyyy/mm/dd") = Format(wdtmov, "yyyy/mm/dd") Then
         wdtbaixa = mskvctoch
      Else
         wdtbaixa = "11/11/1111"
      End If
      fechacheque
      tbcheque.Open "select insericheque ('" & txtdoc & "', '" & Format(wdtmov, "yyyy/mm/dd") & "', " _
                  & "'" & Format(wvctoch, "yyyy/mm/dd") & "', '" & Replace(mskvalcheque, ",", ".") & "', " _
                  & "'" & mskbanco & "', '', '" & Format(wdtbaixa, "yyyy/mm/dd") & "', 0, '" & txtncheque & "')", BancoSQL
      txtncheque = ""
      mskvctoch.Mask = "  /  /    "
      mskvctoch.Mask = "##/##/####"
      mskvalcheque.Mask = "            "
      mskvalcheque.Mask = ""
      txtncheque.SetFocus
   End If
End Sub

Private Sub mskvctoch_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If IsDate(mskvctoch) Then
         mskvctoch = Format(mskvctoch, "dd/mm/yyyy")
         mskvalcheque.SetFocus
      End If
   End If
End Sub

Private Sub txtcodtaxa_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If txtcodtaxa <> "" Then
         fechataxas
         tbtaxas.Open "select * from pesqtaxacod ('" & txtcodtaxa & "')", BancoSQL
         If Not tbtaxas.EOF Then
            If Not IsNull(tbtaxas!Descr) Then txtdescricao = Trim(tbtaxas!Descr)
            If Not IsNull(tbtaxas!Valor) Then txtvalunit = Format(tbtaxas!Valor, "##,##0.00")
         End If
      End If
      txtquant.SetFocus
   ElseIf KeyCode = vbKeyF1 Then
      txtcodtaxa = ""
      txtdescricao.Locked = False
      txtdescricao.SetFocus
   End If
End Sub

Private Sub txtdescevento_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskhoras.SetFocus
End Sub

Private Sub txtdescricao_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      fechataxas
      tbtaxas.Open "select * from pesqtaxadesc ('" & txtdescricao & "')", BancoSQL
      If Not tbtaxas.EOF Then
         Set dbgridtaxas.DataSource = tbtaxas
         dbgridtaxas.Visible = True
         dbgridtaxas.SetFocus
      End If
   End If
End Sub

Private Sub txtdoc_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If txtdoc <> "" Then
         fechaarqmov
         tbarqmov.Open "select * from pesqarqmovcodmov ('" & txtdoc & "')", BancoSQL
         If Not tbarqmov.EOF Then
            With tbarqmov
               mskdtmov.PromptInclude = False
               If Not IsNull(!dtmov) Then mskdtmov = !dtmov
               mskdtmov.PromptInclude = True
               If !tipessoa = "S" Then
                  cmbtipopes = "Sócio"
                  mskcodsocio.PromptInclude = False
                  mskcodsocio = !codsoc
                  fechasocio
                  tbsocio.Open "select * from pesqsoccod ('" & mskcodsocio & "')", BancoSQL
                  If Not tbsocio.EOF Then If Not IsNull(tbsocio!nome) Then txtnome = Trim(tbsocio!nome)
                  mskcodsocio.PromptInclude = True
               ElseIf !tipessoa = "V" Then
                  cmbtipopes = "Visitante"
                  mskcodsocio.PromptInclude = False
                  mskcodsocio = !codsoc
                  fechavisita
                  tbvisita.Open "select * from pesqvisitacod ('" & mskcodsocio & "')", BancoSQL
                  If Not tbvisita.EOF Then
                     If Not IsNull(tbvisita!nome) Then txtnome = Trim(tbvisita!nome)
                  End If
                  mskcodsocio.PromptInclude = True
               End If
               If Not IsNull(!codtax) Then txtcodtaxa = !codtax
               fechataxas
               tbtaxas.Open "select * from pesqtaxacod ('" & txtcodtaxa & "')", BancoSQL
               If Not tbtaxas.EOF Then
                  If Not IsNull(tbtaxas!Descr) Then txtdescricao = Trim(tbtaxas!Descr)
                  If Not IsNull(tbtaxas!Valor) Then txtvalunit = tbtaxas!Valor
               End If
               If Not IsNull(!qtvis) Then txtquant = !qtvis
               If txtvalunit <> "" Then txttotal = txtvalunit * txtquant
               If Not IsNull(!situa) Then
                  If !situa = "C" Then
                     cmbtiplanc = "Cheque calção"
                  ElseIf !situa = "D" Then
                     cmbtiplanc = "Dinheiro"
                  End If
               End If
               mskdtpag.PromptInclude = False
               If Not IsNull(!dtpgto) Then mskdtpag = Format(!dtpgto, "dd/mm/yyyy")
               mskdtpag.PromptInclude = True
               fechareserva
               tbreserva.Open "select * from pesqreservacod ('" & txtdoc & "')", BancoSQL
               If Not tbreserva.EOF Then
                  mskdtreserva.PromptInclude = False
                  If Not IsNull(tbreserva!dtresv) Then mskdtreserva = Format(tbreserva!dtresv, "dd/mm/yyyy")
                  mskdtreserva.PromptInclude = True
               End If
               If Not IsNull(!tipgto) Then
                  If !tipgto = "C" Then
                     cmbformpag = "Cheque"
                  ElseIf !tipgto = "D" Then
                     cmbformpag = "Dinheiro"
                  ElseIf !tipgto = "R" Then
                     cmbformpag = "Cartão Crédito"
                  ElseIf !tipgto = "T" Then
                     cmbformpag = "Cartão Débito"
                  ElseIf !tipgto = "P" Then
                     cmbformpag = "Pix"
                  End If
               End If
               If Not IsNull(!hist) Then txthist = Trim(!hist)
            End With
            cmdcad.Enabled = False
            cmdalt.Enabled = True
            cmdexc.Enabled = True
         Else
            cmdcad.Enabled = True
            cmdalt.Enabled = False
            cmdexc.Enabled = False
         End If
         mskdtmov.SetFocus
      End If
   End If
End Sub

Private Sub txthist_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If cmdcad.Enabled = True Then
         cmdcad.SetFocus
      ElseIf cmdalt.Enabled = True Then
         cmdalt.SetFocus
      ElseIf cmdrecibo.Enabled = True Then
         cmdrecibo.SetFocus
      End If
   End If
End Sub

Private Sub txtncheque_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskvctoch.SetFocus
   ElseIf KeyCode = vbKeyEscape Then
      fracheque.Visible = False
      mskbanco = ""
      mskbanco.Mask = "###"
      txtnomebanco = ""
      mskagencia = ""
      mskagencia.Mask = "####"
      txtagencia = ""
      If cmdcad.Enabled Then
         cmdcad.SetFocus
      Else
         cmdalt.SetFocus
      End If
   End If
End Sub

Private Sub txtnome_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If mskcodsocio = " -    " Then
         If cmbtipopes = "Sócio" Then
            fechasocio
            tbsocio.Open "select * from pesqsocnome ('" & txtnome & "')", BancoSQL
            If Not tbsocio.EOF Then
               Set dbgridsocio.DataSource = tbsocio
               dbgridsocio.Visible = True
               dbgridsocio.SetFocus
            End If
         ElseIf cmbtipopes = "Visitante" Then
            fechavisita
            tbvisita.Open "select * from pesqvisitanome ('" & txtnome & "')", BancoSQL
            If Not tbvisita.EOF Then
               Set dbgridvisita.DataSource = tbvisita
               dbgridvisita.Visible = True
               dbgridvisita.SetFocus
            End If
         End If
      End If
   End If
End Sub

Private Sub txtpresidente_KeyDown(KeyCode As Integer, Shift As Integer)
   Dim wdata As String
   If KeyCode = vbKeyReturn Then
      Frame26.Visible = False
      With objword
         .Documents.Open App.Path & "\contrato salão social.docx"
      End With
      Call Substitui_Var("@presidente", txtpresidente)
      Call Substitui_Var("@socio", txtnome)
      wdata = Str(Day(mskdtmov)) + " de " + IIf(Month(mskdtmov) = 1, "janeiro", _
                                   IIf(Month(mskdtmov) = 2, "fevereiro", _
                                   IIf(Month(mskdtmov) = 3, "março", _
                                   IIf(Month(mskdtmov) = 4, "abril", _
                                   IIf(Month(mskdtmov) = 5, "maio", _
                                   IIf(Month(mskdtmov) = 6, "junho", _
                                   IIf(Month(mskdtmov) = 7, "julho", _
                                   IIf(Month(mskdtmov) = 8, "agosto", _
                                   IIf(Month(mskdtmov) = 9, "setembro", _
                                   IIf(Month(mskdtmov) = 10, "outubro", _
                                   IIf(Month(mskdtmov) = 11, "novembro", "dezembro"))))))))))) + _
              " de " + Str(Year(mskdtmov))
      Call Substitui_Var("@dataatual", wdata)
      Call Substitui_Var("@socio1", Trim(txtnome))
      Call Substitui_Var("@presidente1", txtpresidente)
      With objword
      '   .Visible = True
         .PrintOut
         Sleep (2000)
         .Quit wdDoNotSaveChanges
      End With
      Set objword = Nothing
   End If
End Sub

Private Sub txtquant_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txttotal = Format(txtquant * txtvalunit, "##,##0.00")
      cmbtiplanc.SetFocus
   End If
End Sub

Private Sub limpacampos()
   txtdoc = ""
   mskdtmov.Mask = "  /  /    "
   mskdtmov.Mask = "##/##/####"
   cmbtipopes = ""
   mskcodsocio.Mask = " -    "
   mskcodsocio.Mask = "#-####"
   txtnome = ""
   txtcodtaxa = ""
   txtdescricao = ""
   txtquant = ""
   txtvalunit = ""
   txttotal = ""
   cmbtiplanc = ""
   mskdtpag.Mask = "  /  /    "
   mskdtpag.Mask = "##/##/####"
   mskdtreserva.Mask = "  /  /    "
   mskdtreserva.Mask = "##/##/####"
   cmbformpag = ""
   txthist = ""
   txtdoc.SetFocus
   fecharecibo
   tbrecibo.Open "select * from recibo", BancoSQL
   If Not tbrecibo.EOF Then
      txtdoc = tbrecibo!codmov + 1
   Else
      txtdoc = 1
   End If
   mskdtmov = Format(Date, "dd/mm/yyyy")
   mskdtpag = Format(Date, "dd/mm/yyyy")
End Sub

Private Sub extenso2()
   If Mid(Date, 4, 2) = "01" Then
      mes = "janeiro"
   ElseIf Mid(Date, 4, 2) = "02" Then
      mes = "fevereiro"
   ElseIf Mid(Date, 4, 2) = "03" Then
      mes = "marco"
   ElseIf Mid(Date, 4, 2) = "04" Then
      mes = "abril"
   ElseIf Mid(Date, 4, 2) = "05" Then
      mes = "maio"
   ElseIf Mid(Date, 4, 2) = "06" Then
      mes = "junho"
   ElseIf Mid(Date, 4, 2) = "07" Then
      mes = "julho"
   ElseIf Mid(Date, 4, 2) = "08" Then
      mes = "agosto"
   ElseIf Mid(Date, 4, 2) = "09" Then
      mes = "setembro"
   ElseIf Mid(Date, 4, 2) = "10" Then
      mes = "outubro"
   ElseIf Mid(Date, 4, 2) = "11" Then
      mes = "novembro"
   ElseIf Mid(Date, 4, 2) = "12" Then
      mes = "dezembro"
   End If
End Sub

Private Sub extenso1()
   frase = ""
   If CDbl(Format(txttotal, "#,##0.00")) > 900 Then
      calc900
   ElseIf CDbl(Format(txttotal, "#,##0.00")) > 0.99 Then
      calc9
   Else
      calc09
   End If
End Sub

Private Sub calc900()
   If CDbl(txttotal) >= 1000 Then
      n1 = Mid(Format(txttotal, "#,##0.00"), 1, 1)
      fechaextenso
      tbextenso.Open "select * from extenso where numero = " & Replace(n1, ",", ".") & "", BancoSQL
      frase1 = Trim(tbextenso!descricao)
      n2 = Mid(Format(txttotal, "#,##0.00"), 3, 3)
      fechaextenso
      tbextenso.Open "select * from extenso where numero = " & Replace(n2, ",", ".") & "", BancoSQL
      If Not tbextenso.EOF Then frase2 = Trim(tbextenso!descricao)
      n3 = Mid(Format(txttotal, "#,##0.00"), 7, 2)
      fechaextenso
      tbextenso.Open "select * from extenso where numero = " & Replace(n3, ",", ".") & "", BancoSQL
      If Not tbextenso.EOF Then frase3 = Trim(tbextenso!descricao)
      If n2 = 0 And n3 = 0 Then
         frase = frase1 + " mil reais"
      ElseIf n2 = 0 And n1 = 1 Then
         frase = frase1 + " mil reais e " + frase3 + " centavo"
      ElseIf n2 = 0 Then
         frase = frase1 + " mil reais e " + frase3 + " centavos"
      ElseIf n3 = 0 Then
         If Mid(n2, 2, 2) = 0 Then
            frase = frase1 + " mil e " + frase2 + " reais"
         Else
            frase = frase1 + " mil, " + frase2 + " reais"
         End If
      Else
         If n3 = 1 Then
            frase = frase1 + " mil, " + frase2 + " reais e " + frase3 + " centavo"
         Else
            frase = frase1 + " mil, " + frase2 + " reais e " + frase3 + " centavos"
         End If
      End If
   Else
      n2 = Mid(Format(txttotal, "##0.00"), 1, 3)
      fechaextenso
      tbextenso.Open "select * from extenso where numero = " & Replace(n2, ",", ".") & "", BancoSQL
      If Not tbextenso.EOF Then frase2 = Trim(tbextenso!descricao)
      n3 = Mid(Format(txttotal, "##0.00"), 5, 2)
      fechaextenso
      tbextenso.Open "select * from extenso where numero = " & Replace(n3, ",", ".") & "", BancoSQL
      If Not tbextenso.EOF Then frase3 = Trim(tbextenso!descricao)
      If n3 = 0 Then
         If Mid(n2, 2, 2) = 0 Then
            frase = frase2 + " reais"
         Else
            frase = frase2 + " reais"
         End If
      Else
         If n3 = 1 Then
            frase = frase2 + " reais e " + frase3 + " centavo"
         Else
            frase = frase2 + " reais e " + frase3 + " centavos"
         End If
      End If
   End If
End Sub

Private Sub calc9()
   If CDbl(Format(txttotal, "#,##0.00")) < 10 Then
      n2 = Mid(Format(txttotal, "#,##0.00"), 1, 1)
      n3 = Mid(Format(txttotal, "#,##0.00"), 3, 2)
   ElseIf CDbl(Format(txttotal, "#,##0.00")) < 100 Then
      n2 = Mid(Format(txttotal, "#,##0.00"), 1, 2)
      n3 = Mid(Format(txttotal, "#,##0.00"), 4, 2)
   Else
      n2 = Mid(Format(txttotal, "#,##0.00"), 1, 3)
      n3 = Mid(Format(txttotal, "#,##0.00"), 5, 2)
   End If
   fechaextenso
   tbextenso.Open "select * from extenso where numero = " & Replace(n2, ",", ".") & "", BancoSQL
   If Not tbextenso.EOF Then frase2 = Trim(tbextenso!descricao)
   fechaextenso
   tbextenso.Open "select * from extenso where numero = " & Replace(n3, ",", ".") & "", BancoSQL
   If Not tbextenso.EOF Then frase3 = Trim(tbextenso!descricao)
   If n2 = 0 And n3 = 1 Then
      frase = frase3 + " centavo"
   ElseIf n2 = 0 Then
      frase = frase3 + " centavos"
   ElseIf n2 = 1 And n3 = 0 Then
      frase = frase2 + " real"
   ElseIf n3 = 0 Then
      frase = frase2 + " reais"
   ElseIf n2 <> 0 Then
      If n2 = 1 And n3 = 1 Then
         frase = frase2 + " real e " + frase3 + " centavo"
      ElseIf n2 = 1 Then
         frase = frase2 + " real e " + frase3 + " centavos"
      ElseIf n2 > 1 And n3 = 1 Then
         frase = frase2 + " reais e " + frase3 + " centavo"
      ElseIf n2 > 1 Then
         frase = frase2 + " reais e " + frase3 + " centavos"
      End If
   End If
End Sub

Private Sub calc09()
   n3 = Mid(Format(txttotal, "#,##0.00"), 7, 2)
   fechaextenso
   tbextenso.Open "select * from extenso where numero = " & Replace(n3, ",", ".") & "", BancoSQL
   If Not tbextenso.EOF Then frase3 = Trim(tbextenso!descricao)
   If n3 = 1 Then
      frase = frase3 + " centavo"
   Else
      frase = frase3 + " centavos"
   End If
End Sub

Private Sub cabecalhoterm1()
   Printer.Print "------------------------------------------------"
   Printer.Print "|                                              |"
   Printer.Print "|          *** LINS COUNTRY CLUB ***           |"
   Printer.Print "|                                              |"
   Printer.Print "------------------------------------------------"
   Printer.Print "|                                              |"
   extenso2
   Printer.Print "| LINS, " + Str(Day(Date)) + " de " + Trim(mes) + " de " + Format(Year(Date), "####") + " Rec: " + Format(wrec, "########") + Space(46 - Len("| LINS, " + Str(Day(Date)) + " de " + Trim(mes) + " de " + Format(Year(Date), "####") + " Rec: " + Format(wrec, "########"))) + " |"
   Printer.Print "|                                              |"
   vtexconv = "": removeacentos (txtnome)
   If cmbtipopes = "Sócio" Then
      Printer.Print "| Recebemos de:                                |"
      Printer.Print "|                                              |"
      Printer.Print "| " + Format(txtnome, ">") + Space(46 - Len("| " + Trim(txtnome))) + " |"
      Printer.Print "| TITULO Nº " + mskcodsocio; Tab(48); "|"
      Printer.Print "|----------------------------------------------|"
   ElseIf cmbtipopes = "Visitante" Then
      Printer.Print "| Recebemos de:                                |"
      Printer.Print "|                                              |"
      Printer.Print "| " + Format(txtnome, ">") + Space(46 - Len("| " + Trim(txtnome))) + " |"
   End If
   Printer.Print "|  a quantia de R$ " + Format(txttotal, "#,##0.00"); Tab(48); "|"
   Printer.Print "|----------------------------------------------|"
   extenso1
   frase1 = ""
   For m = Len(frase) To 210
      frase1 = frase1 + "*"
   Next
   frase = frase + " " + frase1
   Printer.Print "| " + Mid(frase, 1, 42); Tab(48); "|"
   Printer.Print "| " + Mid(frase, 43, 42); Tab(48); "|"
   Printer.Print "| " + Mid(frase, 85, 42); Tab(48); "|"
   Printer.Print "| " + Mid(frase, 127, 42); Tab(48); "|"
   Printer.Print "| " + Mid(frase, 169, 42); Tab(48); "|"
   Printer.Print "|----------------------------------------------|"
   Printer.Print "|                                              |"
   If cmbformpag = "Cheque" Then
      fechacheque
      tbcheque.Open "select * from pesqchequecm ('" & txtdoc & "')", BancoSQL
      If Not tbcheque.EOF Then
         tbcheque.MoveFirst
         i = 1
         frase3 = ""
         Do
           frase3 = frase3 + Str(tbcheque!ncheq) + "  "
           tbcheque.MoveNext
           i = i + 1
         Loop Until i = 3 Or tbcheque.EOF
         frase2 = ""
         If i = 3 And Not tbcheque.EOF Then
            Do
              frase2 = frase2 + Str(tbcheque!ncheq) + "  "
              tbcheque.MoveNext
            Loop Until tbcheque.EOF
         End If
      End If
      Printer.Print "| Pagamento efetuado em Cheque Nº(s):          |"
      Printer.Print "| " + Trim(frase3) + Space(47 - Len("| " + Trim(frase3))) + " |"
      Printer.Print "| " + Trim(frase2) + Space(47 - Len("| " + Trim(frase2))) + " |"
      Printer.Print "|                                              |"
   Else
      Printer.Print "| Pagamento efetuado em " + cmbformpag; Tab(47); " |"
   End If
End Sub

Private Sub Substitui_Var(Header As String, Data As String)
  
  With objword.Selection.Find
     .ClearFormatting
     .Text = Header
     .Execute Forward:=True
  End With
  
  Clipboard.Clear
  Clipboard.SetText (Data)
  objword.Selection.Paste
  Clipboard.Clear
  
End Sub

Private Sub txtquiosque_KeyDown(KeyCode As Integer, Shift As Integer)
   Dim wdata As String
   If KeyCode = vbKeyReturn Then
      mskcodsocio.PromptInclude = False
      fechasocio
      tbsocio.Open "select * from pesqsoccod ('" & mskcodsocio & "')", BancoSQL
      mskcodsocio.PromptInclude = True
      If Not tbsocio.EOF Then
         fechareserva
         tbreserva.Open "select * from reserva where codtax = '" & txtcodtaxa & "' and " + _
                                                     "cast(dtresv as date) = cast('" & Format(mskdtreserva, "yyyymmdd") & "' as  date) and " + _
                                                     "codmov = '" & txtdoc & "'", BancoSQL
         If Not tbreserva.EOF Then
            MsgBox "Reserva já feita nesse dia, deste quiosque"
         Else
            With objword
               .Documents.Open App.Path & "\quiosque.doc"
            End With
            wdata = "Lins, " + Str(Day(mskdtmov)) + " de " + IIf(Month(mskdtmov) = 1, "janeiro", _
                                         IIf(Month(mskdtmov) = 2, "fevereiro", _
                                         IIf(Month(mskdtmov) = 3, "março", _
                                         IIf(Month(mskdtmov) = 4, "abril", _
                                         IIf(Month(mskdtmov) = 5, "maio", _
                                         IIf(Month(mskdtmov) = 6, "junho", _
                                         IIf(Month(mskdtmov) = 7, "julho", _
                                         IIf(Month(mskdtmov) = 8, "agosto", _
                                         IIf(Month(mskdtmov) = 9, "setembro", _
                                         IIf(Month(mskdtmov) = 10, "outubro", _
                                         IIf(Month(mskdtmov) = 11, "novembro", "dezembro"))))))))))) + _
                    " de " + Str(Year(mskdtmov))
            Call Substitui_Var("@dataatual", wdata)
            Call Substitui_Var("@n", txtquiosque)
            Call Substitui_Var("@socio", Trim(txtnome))
            Call Substitui_Var("@codsoc", Mid(mskcodsocio, 1, 1) + "/" + Mid(mskcodsocio, 3, 4))
            Call Substitui_Var("@dtevento", mskdtreserva)
            If Not IsNull(tbsocio!fone) Then Call Substitui_Var("@fone", tbsocio!fone) Else Call Substitui_Var("@fone", " ")
            Call Substitui_Var("@n1", txtquiosque)
            Call Substitui_Var("@dtevento1", mskdtreserva)
            With objword
               .Visible = True
               '.PrintOut
               'Sleep (2000)
               '.Quit wdDoNotSaveChanges
            End With
            Set objword = Nothing
         End If
         mskcodsocio.PromptInclude = False
         If txtquiosque = "T" Then
            BancoSQL.Execute "insert into quiosques(codsoc, quiosque, datares) values('" & mskcodsocio & "', '14', '" & Format(mskdtreserva, "yyyy/mm/dd") & "')"
         ElseIf txtquiosque = "C" Then
            BancoSQL.Execute "insert into quiosques(codsoc, quiosque, datares) values('" & mskcodsocio & "', '15', '" & Format(mskdtreserva, "yyyy/mm/dd") & "')"
         ElseIf txtquiosque = "S" Then
            BancoSQL.Execute "insert into quiosques(codsoc, quiosque, datares) values('" & mskcodsocio & "', '16', '" & Format(mskdtreserva, "yyyy/mm/dd") & "')"
         Else
            BancoSQL.Execute "insert into quiosques(codsoc, quiosque, datares) values('" & mskcodsocio & "', '" & txtquiosque & "', '" & Format(mskdtreserva, "yyyy/mm/dd") & "')"
         End If
         mskcodsocio.PromptInclude = True
      End If
      Frame27.Visible = False
      txtquiosque = ""
   End If
End Sub

Private Sub fechasocio()
   On Error GoTo sai
   tbsocio.Close
sai:
End Sub

Private Sub fechaarqmov()
   On Error GoTo sai
   tbarqmov.Close
sai:
End Sub

Private Sub fecharecibo()
   On Error GoTo sai
   tbrecibo.Close
sai:
End Sub

Private Sub fechabanco()
   On Error GoTo sai
   tbbanco.Close
sai:
End Sub

Private Sub fechavisita()
   On Error GoTo sai
   tbvisita.Close
sai:
End Sub

Private Sub fechareserva()
   On Error GoTo sai
   tbreserva.Close
sai:
End Sub

Private Sub fechacheque()
   On Error GoTo sai
   tbcheque.Close
sai:
End Sub

Private Sub fechataxas()
   On Error GoTo sai
   tbtaxas.Close
sai:
End Sub

Private Sub fechaextenso()
   On Error GoTo sai
   tbextenso.Close
sai:
End Sub

