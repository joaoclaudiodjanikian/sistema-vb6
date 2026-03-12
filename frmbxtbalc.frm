VERSION 5.00
Object = "{0C8DE9F2-EAFC-44DF-A13F-B5A9B36ED780}#2.0#0"; "lvButton.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmbxtbalc 
   ClientHeight    =   7410
   ClientLeft      =   135
   ClientTop       =   1185
   ClientWidth     =   11730
   LinkTopic       =   "Form1"
   ScaleHeight     =   7410
   ScaleWidth      =   11730
   Begin MSDataGridLib.DataGrid dbgridsocio 
      Height          =   3795
      Left            =   735
      TabIndex        =   18
      Top             =   2550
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
   Begin VB.Frame fracheque 
      Caption         =   "CHEQUE"
      Height          =   2370
      Left            =   3390
      TabIndex        =   19
      Top             =   4050
      Visible         =   0   'False
      Width           =   6600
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
         TabIndex        =   22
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
         TabIndex        =   21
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
         TabIndex        =   20
         Top             =   1785
         Width           =   1230
      End
      Begin MSMask.MaskEdBox mskbanco 
         Height          =   300
         Left            =   195
         TabIndex        =   23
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
         TabIndex        =   24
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
         TabIndex        =   25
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
         TabIndex        =   26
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
         TabIndex        =   33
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
         TabIndex        =   32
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
         TabIndex        =   31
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
         TabIndex        =   30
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
         TabIndex        =   29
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
         TabIndex        =   28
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
         TabIndex        =   27
         Top             =   1575
         Width           =   930
      End
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid flexestmens 
      Height          =   2850
      Left            =   4830
      TabIndex        =   15
      Top             =   3180
      Visible         =   0   'False
      Width           =   2145
      _ExtentX        =   3784
      _ExtentY        =   5027
      _Version        =   393216
      BackColor       =   16777215
      FixedCols       =   0
      BackColorFixed  =   8388608
      ForeColorFixed  =   16777215
      ForeColorSel    =   4210752
      BackColorBkg    =   8421504
      BorderStyle     =   0
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid flexbxbalc 
      Height          =   3015
      Left            =   2685
      TabIndex        =   16
      Top             =   3600
      Visible         =   0   'False
      Width           =   4290
      _ExtentX        =   7567
      _ExtentY        =   5318
      _Version        =   393216
      BackColor       =   16777215
      FixedCols       =   0
      BackColorFixed  =   8388608
      ForeColorFixed  =   16777215
      ForeColorSel    =   4210752
      BackColorBkg    =   8421504
      BorderStyle     =   0
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid flexestchq 
      Height          =   2805
      Left            =   765
      TabIndex        =   17
      Top             =   3615
      Visible         =   0   'False
      Width           =   3240
      _ExtentX        =   5715
      _ExtentY        =   4948
      _Version        =   393216
      BackColor       =   16777215
      FixedCols       =   0
      BackColorFixed  =   8388608
      ForeColorFixed  =   16777215
      ForeColorSel    =   4210752
      BackColorBkg    =   8421504
      BorderStyle     =   0
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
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
      Left            =   810
      MaxLength       =   3
      TabIndex        =   10
      Top             =   3555
      Width           =   1050
   End
   Begin VB.TextBox txtcobrador 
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
      Left            =   2175
      Locked          =   -1  'True
      MaxLength       =   40
      TabIndex        =   11
      Top             =   3555
      Width           =   3735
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
      Left            =   6405
      MaxLength       =   40
      TabIndex        =   12
      Top             =   3555
      Width           =   3435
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
      Left            =   4185
      Locked          =   -1  'True
      MaxLength       =   12
      TabIndex        =   8
      Top             =   2865
      Width           =   1590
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
      ItemData        =   "frmbxtbalc.frx":0000
      Left            =   8010
      List            =   "frmbxtbalc.frx":0010
      TabIndex        =   9
      Top             =   2865
      Width           =   1860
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
      Left            =   2010
      Locked          =   -1  'True
      MaxLength       =   210
      TabIndex        =   4
      Top             =   2175
      Width           =   3960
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
      Left            =   8475
      Locked          =   -1  'True
      MaxLength       =   12
      TabIndex        =   6
      Top             =   2175
      Width           =   1380
   End
   Begin lvButton.lvButtons_H cmdrecibo 
      Height          =   690
      Left            =   2850
      TabIndex        =   34
      Top             =   5670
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
      Image           =   "frmbxtbalc.frx":0045
      ImgSize         =   32
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdcoprec 
      Height          =   690
      Left            =   4005
      TabIndex        =   35
      Top             =   5670
      Width           =   1110
      _ExtentX        =   1958
      _ExtentY        =   1217
      Caption         =   "&Cópia Recibo"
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
      Image           =   "frmbxtbalc.frx":08BC
      ImgSize         =   32
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdcad 
      Height          =   690
      Left            =   1695
      TabIndex        =   36
      Top             =   5655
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
      Image           =   "frmbxtbalc.frx":1133
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdestorno 
      Height          =   690
      Left            =   7590
      TabIndex        =   37
      Top             =   5670
      Width           =   1170
      _ExtentX        =   2064
      _ExtentY        =   1217
      Caption         =   "&Estorno"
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
      Image           =   "frmbxtbalc.frx":4185
      ImgSize         =   24
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdfim 
      Height          =   690
      Left            =   5160
      TabIndex        =   38
      Top             =   5670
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
      Image           =   "frmbxtbalc.frx":71D7
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdlimpa 
      Height          =   690
      Left            =   6375
      TabIndex        =   39
      Top             =   5670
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
      Image           =   "frmbxtbalc.frx":7529
      ImgSize         =   24
      cBack           =   16777215
   End
   Begin VB.Frame Frame21 
      Caption         =   "Impressoras"
      Height          =   705
      Left            =   6225
      TabIndex        =   13
      Top             =   4050
      Width           =   3630
      Begin VB.ComboBox cboimpressora 
         Height          =   315
         Left            =   75
         TabIndex        =   14
         Top             =   240
         Width           =   3450
      End
   End
   Begin MSComDlg.CommonDialog cll 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSMask.MaskEdBox mskdtcaixa 
      Height          =   300
      Left            =   810
      TabIndex        =   0
      Top             =   1560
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
   Begin MSMask.MaskEdBox mskdtvcto 
      Height          =   300
      Left            =   4200
      TabIndex        =   1
      Top             =   1560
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
   Begin MSMask.MaskEdBox mskdtcalc 
      Height          =   300
      Left            =   8100
      TabIndex        =   2
      Top             =   1560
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
   Begin MSMask.MaskEdBox mskcodsocio 
      Height          =   300
      Left            =   810
      TabIndex        =   3
      Top             =   2175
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
   Begin MSMask.MaskEdBox mskdtpag 
      Height          =   300
      Left            =   6210
      TabIndex        =   5
      Top             =   2175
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
      Left            =   810
      TabIndex        =   7
      Top             =   2865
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
      Left            =   810
      TabIndex        =   52
      Top             =   3345
      Width           =   600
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
      Left            =   2190
      TabIndex        =   51
      Top             =   3345
      Width           =   495
   End
   Begin VB.Label Label13 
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
      Left            =   6420
      TabIndex        =   50
      Top             =   3345
      Width           =   765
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
      Left            =   810
      TabIndex        =   49
      Top             =   2655
      Width           =   930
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
      Left            =   4200
      TabIndex        =   48
      Top             =   2655
      Width           =   1380
   End
   Begin VB.Label Label10 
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
      Left            =   8010
      TabIndex        =   47
      Top             =   2655
      Width           =   1785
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
      Left            =   810
      TabIndex        =   46
      Top             =   1965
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
      Left            =   2010
      TabIndex        =   45
      Top             =   1965
      Width           =   495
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
      Left            =   6225
      TabIndex        =   44
      Top             =   1965
      Width           =   1680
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
      Left            =   8475
      TabIndex        =   43
      Top             =   1965
      Width           =   1155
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
      Left            =   810
      TabIndex        =   42
      Top             =   1350
      Width           =   1200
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
      Left            =   4200
      TabIndex        =   41
      Top             =   1350
      Width           =   1725
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data para cálculo"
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
      Left            =   8100
      TabIndex        =   40
      Top             =   1350
      Width           =   1530
   End
   Begin VB.Image Image1 
      Height          =   7410
      Left            =   -870
      Picture         =   "frmbxtbalc.frx":A57B
      Stretch         =   -1  'True
      Top             =   0
      Width           =   12675
   End
End
Attribute VB_Name = "frmbxtbalc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbmovim1 As New ADODB.Recordset
Dim tbmovim As New ADODB.Recordset
Dim tbmenstit As New ADODB.Recordset
Dim tbcomissao As New ADODB.Recordset
Dim tbpctcomis As New ADODB.Recordset
Dim tbsocios As New ADODB.Recordset
Dim tbcheque As New ADODB.Recordset
Dim tbbanco As New ADODB.Recordset
Dim tbcobrador As New ADODB.Recordset
Dim tbrecibo As New ADODB.Recordset
Dim tbextenso As New ADODB.Recordset
Dim tbdivida As New ADODB.Recordset
Dim impressoras As Printer
Dim mes As String * 9
Dim frase, frase1, frase2, frase3 As String
Dim i, j, m, n, y, wnumero, n1, n2, n3 As Integer
Dim K As Double
Dim wcodmov, wjur, wjur1, wdesc, wvalor, wrec, wmult, wcodsoc, wdescmult As Double

Private Sub cmbformpag_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If cmbformpag = "Cheque" Then
         fracheque.Visible = True
         mskbanco.SetFocus
         wcodmov = 0
      Else
         txtcodigo.SetFocus
         wcodmov = 0
      End If
   End If
End Sub

Private Sub cmdcad_Click()
   Dim wcodmov, wtipmov, wtippes, wcodsoc, wdtmov, wdtpgto, _
       wvldesc, wvljuro, wvlmult, wvlapag, wvlpgto, wtippgto, whist
   Dim wperct, wdtrecb, wcodcobr, wdtvcto

   i = 1
'   Set tbmenstit = bdcountry.OpenRecordset("select * " _
                           & "from menstitu " _
                           & "where codsoc = " & Mid(mskcodsocio, 1, 1) + Mid(mskcodsocio, 3, 6) & " and " _
                           & "format(dtvenc, 'yyyymmdd') <= " & Format(mskdtvcto, "yyyymmdd") & " and " _
                           & "isnull(dtpgto) " _
                           & "order by [dtvenc]")
'   If Not tbmenstit.EOF Then tbmenstit.MoveFirst
   fechapctcomis
   tbpctcomis.Open "select * from pctcomis", BancoSQL
   Do
      flexbxbalc.Row = i
      flexbxbalc.Col = 0
      If flexbxbalc.CellBackColor = &HC0C000 Then
         wcodmov = flexbxbalc.TextMatrix(flexbxbalc.Row, 7)
         wtipmov = "T"
         wtippes = "S"
         mskcodsocio.PromptInclude = False
         wcodsoc = mskcodsocio
         mskcodsocio.PromptInclude = True
         wdtmov = mskdtcaixa
         wdtpgto = mskdtpag
         If CDbl(txtdescmult) < 0 Then
            If flexbxbalc.TextMatrix(flexbxbalc.Row, 6) <> "" Then wvldesc = Abs(CDbl(txtdescmult)) + CDbl(flexbxbalc.TextMatrix(flexbxbalc.Row, 6)) Else wvldesc = Abs(CDbl(txtdescmult))
         ElseIf flexbxbalc.TextMatrix(flexbxbalc.Row, 6) <> "" Then
            wvldesc = CDbl(flexbxbalc.TextMatrix(flexbxbalc.Row, 6))
         Else
            wvldesc = 0
         End If
         wdescmult = txtdescmult
         If flexbxbalc.TextMatrix(flexbxbalc.Row, 5) <> "" Then
            wvljuro = CDbl(flexbxbalc.TextMatrix(flexbxbalc.Row, 5))
         Else
            wvljuro = 0
         End If
         If CDbl(txtdescmult) > 0 Then
            wvlmult = CDbl(txtdescmult) + wdesc
         Else
            wvlmult = 0
         End If
         wvlapag = CDbl(flexbxbalc.TextMatrix(flexbxbalc.Row, 1)) + CDbl(txtdescmult)
         wvlpgto = CDbl(flexbxbalc.TextMatrix(flexbxbalc.Row, 1)) + CDbl(txtdescmult)
         txtdescmult = 0
         If cmbformpag = "Cheque" Then
            wtippgto = "C"
         ElseIf cmbformpag = "Dinheiro" Then
            wtippgto = "D"
         ElseIf cmbformpag = "Cartão Crédito" Then
            wtippgto = "R"
         ElseIf cmbformpag = "Cartão Débito" Then
            wtippgto = "T"
         ElseIf cmbformpag = "Pix" Then
            wtippgto = "P"
         End If
         whist = txthist
         fechamovim
         tbmovim.Open "select inseriarqmov ('" & wcodmov & "', '" & wtipmov & "', " _
         & "'" & wtippes & "', '" & wcodsoc & "', '" & Format(wdtmov, "yyyy/mm/dd") & "', " _
         & "'" & Format(wdtpgto, "yyyy/mm/dd") & "', '" & Replace(CDbl(wvlapag), ",", ".") & "', " _
         & "'" & Replace(CDbl(wvlpgto), ",", ".") & "', '" & Replace(CDbl(wvldesc), ",", ".") & "', " _
         & "'" & Replace(CDbl(wvlmult), ",", ".") & "', '" & Replace(CDbl(wvljuro), ",", ".") & "', " _
         & "0,'','" & wtippgto & "', '" & whist & "',0,0,0,0)", BancoSQL
         If flexbxbalc.TextMatrix(flexbxbalc.Row, 2) = "T" Then
            mskcodsocio.PromptInclude = False
            fechamenstit
            tbmenstit.Open "select alteramenstitucdsdtv ('" & mskcodsocio & "', '" & Format(flexbxbalc.TextMatrix(i, 0), "yyyy/mm/dd") & "', " _
            & "'" & Format(mskdtpag, "yyyy/mm/dd") & "')", BancoSQL
         End If
         wcodmov = flexbxbalc.TextMatrix(flexbxbalc.Row, 7)
         If Not tbpctcomis.EOF Then
            If CDate(mskdtpag) - CDate(flexbxbalc.TextMatrix(flexbxbalc.Row, 0)) > 90 Then
               wperct = tbpctcomis!pctcomis2
            Else
               wperct = tbpctcomis!pctcomis1
            End If
         Else
            wperct = 0
         End If
         wdtrecb = mskdtpag
         wcodcobr = txtcodigo
         wtipmov = "C"
         wdtpgto = mskdtpag
         wvlpgto = CDbl(flexbxbalc.TextMatrix(flexbxbalc.Row, 1))
         mskcodsocio.PromptInclude = False
         wcodsoc = mskcodsocio
         mskcodsocio.PromptInclude = True
         wdtvcto = flexbxbalc.TextMatrix(flexbxbalc.Row, 0)
         If cmbformpag = "Cheque" Then
            wtippgto = "C"
         ElseIf cmbformpag = "Dinheiro" Then
            wtippgto = "D"
         ElseIf cmbformpag = "Cartão Crédito" Then
            wtippgto = "R"
         ElseIf cmbformpag = "Cartão Débito" Then
            wtippgto = "T"
         ElseIf cmbformpag = "Pix" Then
            wtippgto = "P"
         End If
         fechacomissao
         tbcomissao.Open "select insericomiss ('" & wcodmov & "', '" & Replace(CDbl(wperct), ",", ".") & "', " _
         & "'" & Format(wdtrecb, "yyyy/mm/dd") & "', '" & wcodcobr & "', '" & wtipmov & "', " _
         & "'', '1111/11/11', 0, 0, '" & Format(wdtpgto, "yyyy/mm/dd") & "', " _
         & "'" & Replace(CDbl(wvlpgto), ",", ".") & "', '" & wcodsoc & "', " _
         & "'" & Format(wdtvcto, "yyyy/mm/dd") & "', 0, '" & wtippgto & "')", BancoSQL
      End If
      i = i + 1
   Loop Until i >= flexbxbalc.Rows
   txtdescmult = wdescmult
   cmdcad.Enabled = False
   cmdrecibo.Enabled = True
   cmdrecibo.SetFocus
End Sub

Private Sub cmdcoprec_Click()
   mskdtvcto.PromptInclude = False
   mskcodsocio.PromptInclude = False
   If mskdtvcto <> "" And mskcodsocio <> "" Then
      For Each impressoras In Printers
          Set Printer = impressoras
          If impressoras.DeviceName = cboimpressora.Text Then Exit For
      Next
'         cll.ShowPrinter
      Printer.FontName = "Courier new"
      Printer.FontSize = 7
      Printer.FontBold = True
      i = 1
      mskcodsocio.PromptInclude = False
      mskdtvcto.PromptInclude = True
      fechamenstit
      tbmenstit.Open "select * from pesqmenstitcoddtv ('" & mskcodsocio & "', '" & mskcodsocio & "', " _
      & "'" & Format(mskdtvcto, "yyyy/mm/dd") & "', '" & Format(mskdtvcto, "yyyy/mm/dd") & "')", BancoSQL
      If Not tbmenstit.EOF Then
         flexestmens.Visible = True
         flexestmens.ColWidth(0) = 1200
         flexestmens.ColWidth(1) = 0
         flexestmens.Col = 0
         flexestmens.Row = 0
         flexestmens = "Data Vcto"
         flexestmens.Row = 1
         flexestmens.Col = 0
         flexestmens = Format(tbmenstit!dtvenc, "dd/mm/yyyy")
         flexestmens.Col = 1
         flexestmens = tbmenstit!codsoc
         fechamovim
         tbmovim.Open "select * from somaarqmovcdtpg ('" & mskcodsocio & "', '" & Format(tbmenstit!dtpgto, "yyyy/mm/dd") & "')", BancoSQL
         If Not tbmovim.EOF Then wvalor = wvalor + tbmovim!wvalor
         wcodmov = tbmenstit!codmov
         cabecalhobematerm1
         mskcodsocio.PromptInclude = False
         fechamenstit
         tbmenstit.Open "select * from pesqmenstitcoddtv ('" & mskcodsocio & "', '" & mskcodsocio & "', " _
         & "'" & Format(mskdtvcto, "yyyy/mm/dd") & "', '" & Format(mskdtvcto, "yyyy/mm/dd") & "')", BancoSQL
         mskcodsocio.PromptInclude = True
         If Not tbmenstit.EOF Then
            Printer.Print "| Referente a taxa de manutencao               |"
            Printer.Print "| Mes: " + Format(tbmenstit!dtvenc, "mm/yyyy") + " parc N. " + Str(tbmenstit!nparc) + Space(46 - Len("| Mes: " + Format(flexbxbalc, "mm/yyyy") + " parc N. " + Str(Str(tbmenstit!nparc)))) + " |"
            Printer.Print "| Pagamento efetuado no dia " + Format(tbmenstit!dtpgto, "dd/mm/yyyy") + Space(46 - Len("| Pagamento efetuado no dia " + Format(tbmenstit!dtpgto, "dd/mm/yyyy"))) + " |"
            Printer.Print "| Valor de ref. R$ " + Format(wvalor, "#,##0.00") + Space(46 - Len("| Valor de ref. R$ " + Format(wvalor, "#,##0.00"))) + " |"
            If Format(wvalor, "#,##0.00") <> Format(tbmenstit!vlparc, "#,##0.00") Then
               fechamovim
               tbmovim.Open "select * from pesqarqmovcoddtm ('" & tbmenstit!codmov & "', " _
               & "'" & Format(mskdtcaixa, "yyyy/mm/dd") & "')", BancoSQL
               wdesc = 0
               wmult = 0
               wjur = 0
               If Not tbmovim.EOF Then
                  If tbmovim!vldesc > 0 Then wdesc = Format(tbmovim!vldesc, "#,##0.00")
                  If tbmovim!vlmult > 0 Then wmult = Format(tbmovim!vlmult, "#,##0.00")
                  If tbmovim!vljuro > 0 Then wjur = Format(tbmovim!vljuro, "#,##0.00")
               End If
               If wdesc > 0 Then
                  Printer.Print "| Desconto concedido R$ " + Format(wdesc, "#,##0.00") + Space(46 - Len("| Desconto concedido R$ " + Format(wdesc, "#,##0.00"))) + " |"
               End If
               If wmult > 0 Then
                  Printer.Print "| Multa aplicada R$ " + Format(wmult, "#,##0.00") + Space(46 - Len("| Multa aplicada R$ " + Format(wmult, "#,##0.00"))) + " |"
               End If
               If wjur > 0 Then
                  Printer.Print "| Juro aplicado R$ " + Format(wjur, "#,##0.00") + Space(46 - Len("| Juro aplicado R$ " + Format(wjur, "#,##0.00"))) + " |"
               End If
            End If
            Printer.Print "|                                              |"
            Printer.Print "|                                              |"
            Printer.Print "|                                              |"
            Printer.Print "|                                              |"
            Printer.Print "|                                              |"
            Printer.Print "|                                              |"
            Printer.Print "|                   SECRETARIA                 |"
            Printer.Print "------------------------------------------------"
            'fechamovim
            'tbmovim.Open "select alteraarqmovrec ('" & tbmenstit!codmov & "', '" & Format(mskdtcaixa, "yyyy/mm/dd") & "', '" & wrec & "')", BancoSQL
            'mskcodsocio.PromptInclude = False
            'fechamenstit
            'tbmenstit.Open "select alteramenstitrec ('" & mskcodsocio & "', '" & Format(mskdtvcto, "yyyy/mm/dd") & "', '" & wrec & "')", BancoSQL
            'mskcodsocio.PromptInclude = True
         End If
      End If
      Printer.EndDoc
   End If
   mskdtvcto.PromptInclude = True
   mskcodsocio.PromptInclude = True
End Sub

Private Sub cmdestorno_Click()
   If flexestchq.Visible = True Then
      y = 1
      Do
         flexestchq.Row = y
         flexestchq.Col = 0
         If flexestchq.CellBackColor = &HC0C000 Then
            wcodmov = flexestchq
            flexestchq.Col = 1
            BancoSQL.Execute "delete from cheque where codmov = " & wcodmov & " and " _
                        & "ncheq = '" & flexestchq & "'"
         End If
         y = y + 1
      Loop Until y >= flexestchq.Rows
   End If
   If flexestmens.Visible = True Then
      y = 1
      Do
         flexestmens.Row = y
         flexestmens.Col = 0
         If flexestmens.CellBackColor = &HC0C000 Then
            flexestmens.Col = 1
            wcodsoc = flexestmens
            flexestmens.Col = 0
            fechamenstit
            tbmenstit.Open "select alteramenstitdtprec ('" & wcodsoc & "', '" & Format(flexestmens.TextMatrix(y, 0), "yyyy/mm/dd") & "')", BancoSQL
            BancoSQL.Execute "delete  from arqmov " _
                     & "where codsoc = " & wcodsoc & " and " _
                     & "codmov = " & wcodmov & ""
         End If
         y = y + 1
      Loop Until y >= flexestmens.Rows
   End If
End Sub

Private Sub cmdfim_Click()
   If flexbxbalc.Rows > 2 Then
      flexbxbalc.Rows = flexbxbalc.Rows - (i - 2)
      flexbxbalc.Clear
   End If
   Unload Me
End Sub

Private Sub cmdlimpa_Click()
   limpacampos
   If flexbxbalc.Rows > 2 Then
      flexbxbalc.Rows = flexbxbalc.Rows - (i - 2)
      flexbxbalc.Clear
   End If
   If flexestmens.Rows > 2 Then
      flexestmens.Rows = flexestmens.Rows - (flexestmens.Rows - 2)
      flexestmens.Clear
   End If
   If flexestchq.Rows > 2 Then
      flexestchq.Rows = flexestchq.Rows - (flexestchq.Rows - 2)
      flexestchq.Clear
   End If
End Sub

Private Sub cmdrecibo_Click()
   fecharecibo
   tbrecibo.Open "select alterarecibo ()", BancoSQL
   fecharecibo
   tbrecibo.Open "select * from pesqrecibo ()", BancoSQL
   If Not tbrecibo.EOF Then
      wrec = tbrecibo!recibo
   Else
      wrec = 1
   End If
   For Each impressoras In Printers
       Set Printer = impressoras
       If impressoras.DeviceName = cboimpressora.Text Then Exit For
   Next
   Printer.FontName = "Courier new"
   Printer.FontSize = 7
   Printer.FontBold = True
   flexbxbalc.Col = 0
   mskcodsocio.PromptInclude = False
   fechamenstit
   tbmenstit.Open "select * from pesqmenstitcoddtv ('" & mskcodsocio & "', '" & mskcodsocio & "', " _
   & "'" & Format(flexbxbalc, "yyyy/mm/dd") & "', '" & Format(flexbxbalc, "yyyy/mm/dd") & "')", BancoSQL
   mskcodsocio.PromptInclude = True
   wcodmov = tbmenstit!codmov
   cabecalhobematerm
   n = 1
   j = 0
   Do
      flexbxbalc.Row = n
      flexbxbalc.Col = 2
      If flexbxbalc = "T" Then
         flexbxbalc.Col = 0
         If flexbxbalc.CellBackColor = &HC0C000 Then
            flexbxbalc.Col = 0
            mskcodsocio.PromptInclude = False
            fechamenstit
            tbmenstit.Open "select * from pesqmenstitcoddtv ('" & mskcodsocio & "', '" & mskcodsocio & "', " _
            & "'" & Format(flexbxbalc, "yyyy/mm/dd") & "', '" & Format(flexbxbalc, "yyyy/mm/dd") & "')", BancoSQL
            mskcodsocio.PromptInclude = True
            If Not tbmenstit.EOF Then
               Printer.Print "| Referente a taxa de manutencao               |"
               Printer.Print "| Mes: " + Format(flexbxbalc, "mm/yyyy") + " parc N. " + Str(tbmenstit!nparc) + Space(46 - Len("| Mes: " + Format(flexbxbalc, "mm/yyyy") + " parc N. " + Str(Str(tbmenstit!nparc)))) + " |"
               flexbxbalc.Col = 1
               Printer.Print "| Pagamento efetuado no dia " + Format(mskdtcaixa, "dd/mm/yyyy") + Space(46 - Len("| Pagamento efetuado no dia " + Format(mskdtcaixa, "dd/mm/yyyy"))) + " |"
               Printer.Print "| Valor de ref. R$ " + Format(flexbxbalc, "#,##0.00") + Space(46 - Len("| Valor de ref. R$ " + Format(flexbxbalc, "#,##0.00"))) + " |"
               flexbxbalc.Col = 1
               If Format(flexbxbalc, "#,##0.00") <> Format(tbmenstit!vlparc, "#,##0.00") Then
                  fechamovim
                  tbmovim.Open "select * from pesqarqmovcoddtm ('" & tbmenstit!codmov & "', " _
                  & "'" & Format(mskdtcaixa, "yyyy/mm/dd") & "')", BancoSQL
                  wdesc = 0
                  wmult = 0
                  wjur = 0
                  If Not tbmovim.EOF Then
                     If tbmovim!vldesc > 0 Then wdesc = Format(tbmovim!vldesc, "#,##0.00")
                     If tbmovim!vlmult > 0 Then wmult = Format(tbmovim!vlmult, "#,##0.00")
                     If tbmovim!vljuro > 0 Then wjur = Format(tbmovim!vljuro, "#,##0.00")
                  End If
                  If wdesc > 0 Then
                     Printer.Print "| Desconto concedido R$ " + Format(wdesc, "#,##0.00") + Space(46 - Len("| Desconto concedido R$ " + Format(wdesc, "#,##0.00"))) + " |"
                  End If
                  If wmult > 0 Then
                     Printer.Print "| Multa aplicada R$ " + Format(wmult, "#,##0.00") + Space(46 - Len("| Multa aplicada R$ " + Format(wmult, "#,##0.00"))) + " |"
                  End If
                  If wjur > 0 Then
                     Printer.Print "| Juro aplicado R$ " + Format(wjur, "#,##0.00") + Space(46 - Len("| Juro aplicado R$ " + Format(wjur, "#,##0.00"))) + " |"
                  End If
               End If
               Printer.Print "|                                              |"
               Printer.Print "|                                              |"
               Printer.Print "|                                              |"
               Printer.Print "|                                              |"
               Printer.Print "|                                              |"
               Printer.Print "|                                              |"
               Printer.Print "|                   SECRETARIA                 |"
               Printer.Print "------------------------------------------------"
               fechamovim
               tbmovim.Open "select alteraarqmovrec ('" & tbmenstit!codmov & "', '" & Format(mskdtcaixa, "yyyy/mm/dd") & "', '" & wrec & "')", BancoSQL
               flexbxbalc.Col = 0
               mskcodsocio.PromptInclude = False
               fechamenstit
               tbmenstit.Open "select alteramenstitrec ('" & mskcodsocio & "', '" & Format(flexbxbalc, "yyyy/mm/dd") & "', '" & wrec & "')", BancoSQL
               mskcodsocio.PromptInclude = True
            End If
         End If
      Else
         flexbxbalc.Col = 0
         If flexbxbalc.CellBackColor = &HC0C000 Then
            flexbxbalc.Col = 0
            mskcodsocio.PromptInclude = False
            fechadivida
            tbdivida.Open "select * from pesqdivcsdtv ('" & mskcodsocio & "', '" & Format(flexbxbalc, "yyyy/mm/dd") & "')", BancoSQL
            mskcodsocio.PromptInclude = True
            If Not tbdivida.EOF Then
                         '123456789012345678901234567890123456789012345678"
               Printer.Print "| Referente divida                             |"
               Printer.Print "| Mes: " + Format(flexbxbalc, "mm/yyyy") + " parc N. " + Str(tbdivida!boleto) + Space(46 - Len("| Mes: " + Format(flexbxbalc, "mm/yyyy") + " parc N. " + Str(tbdivida!boleto))) + " |"
               flexbxbalc.Col = 1
               Printer.Print "| Pagamento efetuado no dia " + Format(mskdtcaixa, "dd/mm/yyyy") + Space(46 - Len("| Pagamento efetuado no dia " + Format(mskdtcaixa, "dd/mm/yyyy"))) + " |"
               Printer.Print "| Valor de ref. R$ " + Format(flexbxbalc, "#,##0.00") + Space(46 - Len("| Valor de ref. R$ " + Format(flexbxbalc, "#,##0.00"))) + " |"
               fechamovim
               tbmovim.Open "select * from pesqarqmovcoddtm ('" & tbdivida!codmov & "', '" & Format(mskdtcaixa, "yyyy/mm/dd") & "')", BancoSQL
               If Not tbmovim.EOF Then
                  If tbmovim!vldesc > 0 Then wdesc = Format(tbmovim!vldesc, "#,##0.00")
                  If tbmovim!vlmult > 0 Then wmult = Format(tbmovim!vlmult, "#,##0.00")
                  If tbmovim!vljuro > 0 Then wjur = Format(tbmovim!vljuro, "#,##0.00")
               End If
               If wdesc > 0 Then
                  Printer.Print "| Desconto concedido R$ " + Format(wdesc, "#,##0.00") + Space(46 - Len("| Desconto concedido R$ " + Format(wdesc, "#,##0.00"))) + " |"
               End If
               If wmult > 0 Then
                  Printer.Print "| Multa aplicada R$ " + Format(wmult, "#,##0.00") + Space(46 - Len("| Multa aplicada R$ " + Format(wmult, "#,##0.00"))) + " |"
               End If
               If wjur > 0 Then
                  Printer.Print "| Juro aplicado R$ " + Format(wjur, "#,##0.00") + Space(46 - Len("| Juro aplicado R$ " + Format(wjur, "#,##0.00"))) + " |"
               End If
               Printer.Print "|                                              |"
               Printer.Print "|                                              |"
               Printer.Print "|                                              |"
               Printer.Print "|                                              |"
               Printer.Print "|                                              |"
               Printer.Print "|                                              |"
               Printer.Print "|                   SECRETARIA                 |"
               Printer.Print "------------------------------------------------"
               fechamovim
               tbmovim.Open "select alteraarqmovrec ('" & tbmenstit!codmov & "', '" & Format(mskdtcaixa, "yyyy/mm/dd") & "', '" & wrec & "')", BancoSQL
               mskcodsocio.PromptInclude = False
               flexbxbalc.Col = 0
               fechadivida
               tbdivida.Open "select alteradividarec ('" & mskcodsocio & "', '" & Format(flexbxbalc, "yyyy/mm/dd") & "')", BancoSQL
               mskcodsocio.PromptInclude = True
            End If
         End If
      End If
      n = n + 1
   Loop Until n >= flexbxbalc.Rows
   Printer.EndDoc
End Sub

Private Sub dbgridsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskcodsocio.PromptInclude = False
      mskcodsocio = tbsocios!codsoc
      mskcodsocio.PromptInclude = True
      If Not IsNull(tbsocios!nome) Then txtnome = tbsocios!nome
      txtnome.Locked = True
      mskcodsocio.SetFocus
      dbgridsocio.Visible = False
   End If
End Sub

Private Sub flexbxbalc_Dblclick()
   If flexbxbalc.CellBackColor = &HC0C000 Then
      flexbxbalc.Col = 0
      flexbxbalc.CellBackColor = &HFFFFFF
      flexbxbalc.Col = 1
      flexbxbalc.CellBackColor = &HFFFFFF
      txtvapag = Format(txtvapag - flexbxbalc, "##0.00")
   Else
      flexbxbalc.Col = 0
      flexbxbalc.CellBackColor = &HC0C000
      flexbxbalc.Col = 1
      flexbxbalc.CellBackColor = &HC0C000
      If txtvapag = "" Then txtvapag = 0
      txtvapag = Format(CDbl(txtvapag) + CDbl(flexbxbalc), "##0.00")
   End If
End Sub

Private Sub flexbxbalc_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If flexbxbalc.CellBackColor = &HC0C000 Then
         flexbxbalc.Col = 0
         flexbxbalc.CellBackColor = &HFFFFFF
         flexbxbalc.Col = 1
         flexbxbalc.CellBackColor = &HFFFFFF
         txtvapag = Format(txtvapag - flexbxbalc, "##0.00")
      Else
         flexbxbalc.Col = 0
         flexbxbalc.CellBackColor = &HC0C000
         flexbxbalc.Col = 1
         flexbxbalc.CellBackColor = &HC0C000
         If txtvapag = "" Then txtvapag = 0
         txtvapag = Format(CDbl(txtvapag) + CDbl(flexbxbalc), "##0.00")
      End If
   ElseIf KeyCode = vbKeyF5 Then
      i = 1
      Do
         flexbxbalc.Row = i
         flexbxbalc.Col = 3
         wvalor = flexbxbalc
         flexbxbalc.Col = 1
         txtvapag = Format(txtvapag - flexbxbalc + wvalor, "##0.00")
         flexbxbalc = wvalor
         i = i + 1
      Loop Until i >= flexbxbalc.Rows
      wjur = 0
      wdesc = 0
      wmult = 0
   ElseIf KeyCode = vbKeyF4 Then
      i = 1
      Do
         flexbxbalc.Row = i
         flexbxbalc.Col = 4
         wvalor = flexbxbalc
         flexbxbalc.Col = 1
         txtvapag = Format(txtvapag - flexbxbalc + wvalor, "##0.00")
         flexbxbalc = wvalor
         flexbxbalc.Col = 5
         If flexbxbalc = "" Then flexbxbalc = 0
         wjur = wjur + flexbxbalc
         flexbxbalc.Col = 6
         If flexbxbalc = "" Then flexbxbalc = 0
         wdesc = wdesc + flexbxbalc
         i = i + 1
      Loop Until i >= flexbxbalc.Rows
   End If
End Sub

Private Sub flexbxbalc_KeyPress(KeyAscii As Integer)
   If KeyAscii = 27 Then
      KeyAscii = 0
      flexbxbalc.Visible = False
      mskdtpag.SetFocus
   End If
End Sub

Private Sub flexestchq_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      flexestchq.Col = 0
      flexestchq.CellBackColor = &HC0C000
      flexestchq.Col = 1
      flexestchq.CellBackColor = &HC0C000
   End If
End Sub

Private Sub flexestmens_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      flexestmens.Col = 0
      flexestmens.CellBackColor = &HC0C000
      flexestmens.Col = 1
      flexestmens.CellBackColor = &HC0C000
   End If
End Sub

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "TÍTULO - BAIXA NO BALCÃO"
   mskdtcaixa = Format(Now, "dd/mm/yyyy")
   mskdtpag = Format(Now, "dd/mm/yyyy")
   mskdtcalc = Format(Now, "dd/mm/yyyy")
End Sub

Private Sub Form_Load()
   cboimpressora.Clear
   
   For i = 0 To Printers.Count - 1
      cboimpressora.AddItem Printers(i).DeviceName
   Next i
   
   If cboimpressora.ListCount > 0 Then cboimpressora.ListIndex = 0
End Sub

Private Sub mskbanco_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskbanco.PromptInclude = False
      If mskbanco <> "" Then
         fechabanco
         tbbanco.Open "select * from pesqbancocod ('" & mskbanco & "')", BancoSQL
         If Not tbbanco.EOF Then
            With tbbanco
               If Not IsNull(!nombco) Then txtnomebanco = !nombco
               mskagencia.PromptInclude = False
               If Not IsNull(!numag) Then mskagencia = !numag
               If Not IsNull(!nomag) Then txtagencia = !nomag
            End With
         End If
         txtncheque.SetFocus
      End If
   End If
End Sub

Private Sub mskcodsocio_GotFocus()
   If flexbxbalc.Rows > 1 Then
      flexbxbalc.Clear
      flexbxbalc.Rows = flexbxbalc.Rows - (flexbxbalc.Rows - 2)
      flexbxbalc.Visible = False
   End If
End Sub

Private Sub mskcodsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And mskcodsocio <> " -    " Then
      mskcodsocio.PromptInclude = False
      fechasocios
      tbsocios.Open "select * from pesqsoccod ('" & mskcodsocio & "')", BancoSQL
      mskcodsocio.PromptInclude = True
      If Not tbsocios.EOF Then If Not IsNull(tbsocios!nome) Then txtnome = Trim(tbsocios!nome)
         mskcodsocio.PromptInclude = False
         fechamenstit
         tbmenstit.Open "select * from pesqmenstitcoddtvm ('" & mskcodsocio & "', " _
         & "'" & Format(mskdtvcto, "yyyy/mm/dd") & "')", BancoSQL
         mskcodsocio.PromptInclude = True
         If Not tbmenstit.EOF Then
            flexbxbalc.Visible = True
            flexbxbalc.Cols = 8
            flexbxbalc.ColWidth(0) = 1800
            flexbxbalc.ColWidth(1) = 1800
            flexbxbalc.ColWidth(2) = 0
            flexbxbalc.ColWidth(3) = 0
            flexbxbalc.ColWidth(4) = 0
            flexbxbalc.ColWidth(5) = 0
            flexbxbalc.ColWidth(6) = 0
            flexbxbalc.ColWidth(7) = 0
            flexbxbalc.Row = 0
            flexbxbalc.Col = 0
            flexbxbalc = "DATA VCTO"
            flexbxbalc.Col = 1
            flexbxbalc = "VALOR"
            i = 1
            wjur = 0
            wjur1 = 0
            wdesc = 0
            Do
               If Not tbmenstit.EOF Then
                  If i <> 1 Then flexbxbalc.Rows = flexbxbalc.Rows + 1
                  flexbxbalc.Row = i
                  flexbxbalc.Col = 0
                  If flexbxbalc = "" Then
                     flexbxbalc = Format(tbmenstit!dtvenc, "dd/mm/yyyy")
                     flexbxbalc.Col = 1
                     If CDate(mskdtpag) > tbmenstit!dtvenc Then
                        flexbxbalc = Format(tbmenstit!vlparc + (tbmenstit!vlparc * (((CDate(mskdtcalc) - tbmenstit!dtvenc) * tbmenstit!pctmult)) / 100), "##0.00")
                        flexbxbalc.Col = 5
                        flexbxbalc = Format((tbmenstit!vlparc * (((CDate(mskdtcalc) - tbmenstit!dtvenc) * tbmenstit!pctmult)) / 100), "##0.00")
                        wjur = wjur + Format((tbmenstit!vlparc * (((CDate(mskdtcalc) - tbmenstit!dtvenc) * tbmenstit!pctmult)) / 100), "##0.00")
                        flexbxbalc.Col = 3
                        flexbxbalc = Format(tbmenstit!vlparc, "##0.00")
                        flexbxbalc.Col = 4
                        flexbxbalc = Format(tbmenstit!vlparc + (tbmenstit!vlparc * (((CDate(mskdtcalc) - tbmenstit!dtvenc) * tbmenstit!pctmult)) / 100), "##0.00")
                     Else
                        flexbxbalc = Format(tbmenstit!vlparc, "##0.00")
                        flexbxbalc.Col = 3
                        flexbxbalc = Format(tbmenstit!vlparc, "##0.00")
                        flexbxbalc.Col = 4
                        flexbxbalc = Format(tbmenstit!vlparc, "##0.00")
                     End If
                     i = i + 1
                     flexbxbalc.Col = 2
                     flexbxbalc = "T"
                     flexbxbalc.Col = 7
                     flexbxbalc = tbmenstit!codmov
                     tbmenstit.MoveNext
                  End If
               End If
            Loop Until tbmenstit.EOF
            wjur1 = wjur
            flexbxbalc.Col = 0
            flexbxbalc.Row = 1
            flexbxbalc.SetFocus
         End If
   ElseIf KeyCode = vbKeyF1 Then
      mskcodsocio.Mask = "      "
      mskcodsocio.Mask = "#-####"
      txtnome = ""
      txtnome.Locked = False
      txtnome.SetFocus
   End If
End Sub

Private Sub mskdtcaixa_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If mskdtcaixa = "  /  /    " Or IsDate(mskdtcaixa) Then
         mskdtcaixa = Format(mskdtcaixa, "dd/mm/yyyy")
         mskdtvcto.SetFocus
      End If
   End If
End Sub

Private Sub mskdtcalc_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskdtcalc = Format(mskdtcalc, "dd/mm/yyyy")
      mskcodsocio.SetFocus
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
         mskdtcalc.SetFocus
      End If
   End If
End Sub

Private Sub mskvalcheque_KeyDown(KeyCode As Integer, Shift As Integer)
   Dim wdtbaixa
   If KeyCode = vbKeyReturn Then
      i = 1
      Do
         flexbxbalc.Row = i
         flexbxbalc.Col = 2
         i = i + 1
      Loop Until i >= flexbxbalc.Rows Or flexbxbalc = "M"
      If Format(mskvctoch, "yyyymmdd") = Format(mskdtcaixa, "yyyymmdd") Then
         wdtbaixa = mskvctoch
      Else
         wdtbaixa = "1111/11/11"
      End If
      flexbxbalc.Col = 7
      fechacheque
      tbcheque.Open "select insericheque ('" & flexbxbalc & "', " _
               & "'" & Format(mskdtcaixa, "yyyy/mm/dd") & "', '" & Format(mskvctoch, "yyyy/mm/dd") & "', " _
               & "'" & Replace(mskvalcheque, ",", ".") & "', '" & mskbanco & "', '', " _
               & "'" & Format(wdtbaixa, "yyyy/mm/dd") & "',0, '" & txtncheque & "')", BancoSQL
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

Private Sub mskvpag_GotFocus()
   mskvpag.MaxLength = 7
End Sub

Private Sub mskvpag_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If mskvpag <> "" Then
         mskvpag.MaxLength = 12
         txtdescmult = Format(mskvpag - txtvapag, "##0.00")
         cmbformpag.SetFocus
      End If
   End If
End Sub

Private Sub txtcodigo_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If txtcodigo <> "" Then
         fechacobrador
         tbcobrador.Open "select * from pesqcobradcod ('" & txtcodigo & "')", BancoSQL
         If Not tbcobrador.EOF Then If Not IsNull(tbcobrador!nome) Then txtcobrador = tbcobrador!nome
      End If
      txthist.SetFocus
   End If
End Sub

Private Sub txthist_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      cmdcad.Enabled = True
      cmdcad.SetFocus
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
      txtcodigo.SetFocus
   End If
End Sub

Private Sub cabecalho()
   Print #1, Chr(15)
   Print #1, "--------------------------------------------------------------------------------"
   j = j + 1
   Print #1, "|                                                                              |"
   j = j + 1
   Print #1, "|                * * *  L I N S  C O U N T R Y  C L U B  * * *                 |"
   j = j + 1
   Print #1, "|                                                                              |"
   j = j + 1
   Print #1, "--------------------------------------------------------------------------------"
   j = j + 1
   Print #1, "|                                                                              |"
   j = j + 1
   extenso2
   Print #1, "|            LINS, " + Str(Day(Date)) + " de " + mes + " de " + Format(Year(Date), "####") + "     Recibo Nº " + Format(wrec, "########"); Tab(80); "|"
   j = j + 1
   Print #1, "|                                                                              |"
   j = j + 1
   vtexconv = "": removeacentos (txtnome)
   Print #1, "|  Recebemos de " + Format(vtexconv, ">") + " - TITULO Nº " + mskcodsocio; Tab(80); "|"
   j = j + 1
   Print #1, "|  a quantia de R$ " + Format(mskvpag, "#,##0.00"); Tab(80); "|"
   j = j + 1
             '12345678901234567890123456789012345678901234567890123456789012345678901234567890
   Print #1, "|  +------------------------------------------------------------------------+  |"
   j = j + 1
   extenso1
   frase1 = ""
   For m = Len(frase) To 210
      frase1 = frase1 + "*"
   Next
   frase = frase + " " + frase1
   Print #1, "|  | " + Mid(frase, 1, 70); Tab(77); "|  |"
   j = j + 1
   Print #1, "|  | " + Mid(frase, 71, 70); Tab(77); "|  |"
   j = j + 1
   Print #1, "|  | " + Mid(frase, 141, 70); Tab(77); "|  |"
   j = j + 1
   Print #1, "|  +------------------------------------------------------------------------+  |"
   j = j + 1
   Print #1, "|                                                                              |"
   If cmbformpag = "Cheque" Then
      fechacheque
      tbcheque.Open "select * from pesqcheqfrase ('" & wcodmov & "')", BancoSQL
      If Not tbcheque.EOF Then
         j = j + 1
         Print #1, "|  Pagamento efetuado em " + cmbformpag + " Nº " + Trim(tbcheque!frase3); Tab(80); "|"
         j = j + 1
         Print #1, "|  " + Trim(tbcheque!frase2); Tab(80); "|"
         j = j + 1
         Print #1, "|"; Tab(80); "|"
         j = j + 1
      End If
   Else
      j = j + 1
      Print #1, "|  Pagamento efetuado em " + cmbformpag; Tab(80); "|"
      j = j + 1
   End If
End Sub
Private Sub cabecalho1()
   Print #1, Chr(15)
   Print #1, "--------------------------------------------------------------------------------"
   j = j + 1
   Print #1, "|                                                                              |"
   j = j + 1
   Print #1, "|                * * *  L I N S  C O U N T R Y  C L U B  * * *                 |"
   j = j + 1
   Print #1, "|                                                                              |"
   j = j + 1
   Print #1, "|                              Copia de Recibo                                 |"
   j = j + 1
   Print #1, "--------------------------------------------------------------------------------"
   j = j + 1
   Print #1, "|                                                                              |"
   j = j + 1
   extenso2
   Print #1, "|            LINS, " + Str(Day(Date)) + " de " + mes + " de " + Format(Year(Date), "####") + "     Recibo N. " + Format(tbmenstit!boleto, "########"); Tab(80); "|"
   j = j + 1
   Print #1, "|                                                                              |"
   j = j + 1
   vtexconv = "": removeacentos (txtnome)
   Print #1, "|  Recebemos de " + Format(vtexconv, ">") + " - TITULO N. " + mskcodsocio; Tab(80); "|"
   j = j + 1
   mskvpag.PromptInclude = False
   mskvpag = wvalor
   mskvpag.PromptInclude = True
   Print #1, "|  a quantia de R$ " + Format(mskvpag, "#,##0.00"); Tab(80); "|"
   j = j + 1
             '12345678901234567890123456789012345678901234567890123456789012345678901234567890
   Print #1, "|  +------------------------------------------------------------------------+  |"
   j = j + 1
   extenso1
   frase1 = ""
   For m = Len(frase) To 210
      frase1 = frase1 + "*"
   Next
   frase = frase + frase1
   Print #1, "|  | " + Mid(frase, 1, 70); Tab(77); "|  |"
   j = j + 1
   Print #1, "|  | " + Mid(frase, 71, 70); Tab(77); "|  |"
   j = j + 1
   Print #1, "|  | " + Mid(frase, 141, 70); Tab(77); "|  |"
   j = j + 1
   Print #1, "|  +------------------------------------------------------------------------+  |"
   j = j + 1
   Print #1, "|                                                                              |"
   mskcodsocio.PromptInclude = False
   fechamovim1
   tbmovim1.Open "select * from pesqarqmovcdtpg ('" & mskcodsocio & "', '" & Format(tbmenstit!dtpgto, "yyyy/mm/dd") & "')", BancoSQL
   mskcodsocio.PromptInclude = True
   If Not tbmovim1.EOF Then
      fechacheque
      tbcheque.Open "select * from pesqchequecm ('" & tbmovim1!codmov & "')", BancoSQL
   End If
   If Not tbmovim1.EOF Then
      i = 1
      frase3 = ""
      flexestchq.Visible = True
      flexestchq.ColWidth(0) = 1200
      flexestchq.ColWidth(1) = 1200
      flexestchq.Row = 0
      flexestchq.Col = 0
      flexestchq = "Movimento"
      flexestchq.Col = 1
      flexestchq = "Cheque"
      Do
        frase3 = frase3 + tbcheque!ncheq + "  "
        If Not flexestchq.Row = i Then
           GoTo acrelinha
        Else
           GoTo continua
        End If
acrelinha:
        flexestchq.Rows = flexestchq.Rows + 1
        flexestchq.Row = i
continua:
        flexestchq.Col = 0
        flexestchq = tbcheque!codmov
        flexestchq.Col = 1
        flexestchq = tbcheque!ncheq
        tbcheque.MoveNext
        i = i + 1
      Loop Until i = 3 Or tbcheque.EOF
      frase2 = ""
      If i = 3 And Not tbcheque.EOF Then
         Do
           frase2 = frase2 + tbcheque!ncheq + "  "
           If Not flexestchq.Row = i Then
              GoTo acrelinha1
           Else
              GoTo continua1
           End If
acrelinha1:
           flexestchq.Rows = flexestchq.Rows + 1
           flexestchq.Row = i
continua1:
           flexestchq.Col = 0
           flexestchq = tbcheque!codmov
           flexestchq.Col = 1
           flexestchq = tbcheque!ncheq
           tbcheque.MoveNext
         Loop Until tbcheque.EOF
      End If
      j = j + 1
      Print #1, "|  Pagamento efetuado em Cheque " + " N. " + frase3; Tab(80); "|"
      j = j + 1
      Print #1, "|  " + frase2; Tab(80); "|"
      j = j + 1
      Print #1, "|"; Tab(80); "|"
      j = j + 1
   Else
      j = j + 1
      Print #1, "|  Pagamento efetuado em " + cmbformpag; Tab(80); "|"
      j = j + 1
   End If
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
   If CDbl(Format(mskvpag, "#,##0.00")) > 900 Then
      calc900
   ElseIf CDbl(Format(mskvpag, "#,##0.00")) > 0.99 Then
      calc9
   Else
      calc09
   End If
End Sub

Private Sub calc900()
   If CDbl(Format(mskvpag, "#,##0.00")) >= 1000 Then
      n1 = Mid(Format(mskvpag, "#,##0.00"), 1, 1)
      fechaextenso
      tbextenso.Open "select * from pesqextenso ('" & n1 & "')", BancoSQL
      frase1 = Trim(tbextenso!descricao)
      n2 = Mid(Format(mskvpag, "#,##0.00"), 3, 3)
      n3 = Mid(Format(mskvpag, "#,##0.00"), 7, 2)
   Else
      n2 = Mid(Format(mskvpag, "#,##0.00"), 1, 3)
      n3 = Mid(Format(mskvpag, "#,##0.00"), 5, 2)
   End If
   fechaextenso
   tbextenso.Open "select * from pesqextenso ('" & n2 & "')", BancoSQL
   If Not tbextenso.EOF Then frase2 = Trim(tbextenso!descricao)
   fechaextenso
   tbextenso.Open "select * from pesqextenso ('" & n3 & "')", BancoSQL
   If Not tbextenso.EOF Then frase3 = Trim(tbextenso!descricao)
   If n1 > 0 Then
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
      frase = frase2 + " reais e " + frase3 + " centavos"
   End If
End Sub

Private Sub calc9()
   If CDbl(Format(mskvpag, "#,##0.00")) < 10 Then
      n2 = Mid(Format(mskvpag, "#,##0.00"), 1, 1)
      n3 = Mid(Format(mskvpag, "#,##0.00"), 3, 2)
   ElseIf CDbl(Format(mskvpag, "#,##0.00")) < 100 Then
      n2 = Mid(Format(mskvpag, "#,##0.00"), 1, 2)
      n3 = Mid(Format(mskvpag, "#,##0.00"), 4, 2)
   Else
      n2 = Mid(Format(mskvpag, "#,##0.00"), 1, 3)
      n3 = Mid(Format(mskvpag, "#,##0.00"), 5, 2)
   End If
   fechaextenso
   tbextenso.Open "select * from pesqextenso ('" & n2 & "')", BancoSQL
   If Not tbextenso.EOF Then frase2 = Trim(tbextenso!descricao)
   fechaextenso
   tbextenso.Open "select * from pesqextenso ('" & n3 & "')", BancoSQL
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
   n3 = Mid(Format(mskvpag, "#,##0.00"), 3, 2)
   fechaextenso
   tbextenso.Open "select * from pesqextenso ('" & n3 & "')", BancoSQL
   If Not tbextenso.EOF Then frase3 = Trim(tbextenso!descricao)
   If n3 = 1 Then
      frase = frase3 + " centavo"
   Else
      frase = frase3 + " centavos"
   End If
End Sub

Private Sub limpacampos()
   mskdtcaixa.Mask = "  /  /    "
   mskdtcaixa.Mask = "##/##/####"
   mskdtvcto.Mask = "  /  /    "
   mskdtvcto.Mask = "##/##/####"
   mskdtcalc.Mask = "  /  /    "
   mskdtcalc.Mask = "##/##/####"
   mskcodsocio.Mask = " -    "
   mskcodsocio.Mask = "#-####"
   txtnome = ""
   mskdtpag.Mask = "  /  /    "
   mskdtpag.Mask = "##/##/####"
   txtvapag = ""
   mskvpag.MaxLength = 7
   mskvpag.Text = ""
   txtdescmult = ""
   cmbformpag = ""
   txtcodigo = ""
   txtcobrador = ""
   txthist = ""
   flexestmens.Visible = False
   mskdtcaixa = Format(Now, "dd/mm/yyyy")
   mskdtpag = Format(Now, "dd/mm/yyyy")
   mskdtcalc = Format(Now, "dd/mm/yyyy")
   wcodsoc = 0
   wvalor = 0
   mskdtcaixa.SetFocus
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

Private Sub cabecalhobema()
   Print #1, "------------------------------------------------"
   Print #1, "|                                              |"
   Print #1, "|          *** LINS COUNTRY CLUB ***           |"
   Print #1, "|                                              |"
   Print #1, "------------------------------------------------"
   Print #1, "|                                              |"
   extenso2
   Print #1, "| LINS, " + Str(Day(Date)) + " de " + mes + " de " + Format(Year(Date), "####") + " Rec: " + Format(wrec, "########") + Space(46 - Len("| LINS, " + Str(Day(Date)) + " de " + mes + " de " + Format(Year(Date), "####") + " Rec: " + Format(wrec, "########"))) + " |"
   Print #1, "|                                              |"
   j = j + 1
   vtexconv = "": removeacentos (txtnome)
   Print #1, "| Recebemos de:                                |"
   Print #1, "|                                              |"
   Print #1, "| " + Format(Mid(vtexconv, 1, 40), ">") + Space(46 - Len("| " + Format(Mid(vtexconv, 1, 40), ">"))) + " |"
   Print #1, "| TITULO N " + mskcodsocio + ", a quantia de R$ " + Format(mskvpag, "#,##0.00") + Space(46 - Len("| TITULO N " + mskcodsocio + ", a quantia de R$ " + Format(mskvpag, "#,##0.00"))) + " |"
   Print #1, "|----------------------------------------------|"
   extenso1
   frase1 = ""
   For m = Len(frase) To 210
      frase1 = frase1 + "*"
   Next
   frase = frase + frase1
   Print #1, "|      " + Mid(frase, 1, 35) + "     |"
   Print #1, "|      " + Mid(frase, 36, 35) + "     |"
   Print #1, "|      " + Mid(frase, 71, 35) + "     |"
   Print #1, "|      " + Mid(frase, 106, 35) + "     |"
   Print #1, "|      " + Mid(frase, 141, 35) + "     |"
   Print #1, "|      " + Mid(frase, 176, 35) + "     |"
   Print #1, "|----------------------------------------------|"
   Print #1, "|                                              |"
   If cmbformpag = "Cheque" Then
      fechacheque
      tbcheque.Open "select * from pesqcheqfrase ('" & wcodmov & "')", BancoSQL
      If Not tbcheque.EOF Then
         Print #1, "| Pagamento efetuado em Cheque Nº(s):          |"
         Print #1, "| " + Trim(tbcheque!frase3) + Space(46 - Len("| " + Trim(tbcheque!frase3))) + " |"
         Print #1, "| " + Trim(tbcheque!frase2) + Space(46 - Len("| " + Trim(tbcheque!frase2))) + " |"
         Print #1, "|                                              |"
      End If
   Else
      Print #1, "| Pagamento efetuado em " + Trim(cmbformpag); Tab(46); " |"
   End If
End Sub

Private Sub cabecalhobema1()
   Print #1, "------------------------------------------------"
   Print #1, "|                                              |"
   Print #1, "|          *** LINS COUNTRY CLUB ***           |"
   Print #1, "|                                              |"
   Print #1, "|               COPIA DE RECIBO                |"
   Print #1, "|                                              |"
   Print #1, "------------------------------------------------"
   Print #1, "|                                              |"
   extenso2
   Print #1, "| LINS, " + Str(Day(Date)) + " de " + mes + " de " + Format(Year(Date), "####") + " Rec: " + Format(wrec, "########") + Space(46 - Len("| LINS, " + Str(Day(Date)) + " de " + mes + " de " + Format(Year(Date), "####") + " Rec: " + Format(wrec, "########"))) + " |"
   Print #1, "|                                              |"
   j = j + 1
   vtexconv = "": removeacentos (txtnome)
   mskvpag.PromptInclude = False
   mskvpag = wvalor
   mskvpag.PromptInclude = True
   Print #1, "| Recebemos de:                                |"
   Print #1, "|                                              |"
   Print #1, "| " + Format(Mid(vtexconv, 1, 40), ">") + Space(46 - Len("| " + Format(Mid(vtexconv, 1, 40), ">"))) + " |"
   Print #1, "| TITULO N " + mskcodsocio + ", a quantia de R$ " + Format(mskvpag, "#,##0.00") + Space(46 - Len("| TITULO N " + mskcodsocio + ", a quantia de R$ " + Format(mskvpag, "#,##0.00"))) + " |"
   Print #1, "|----------------------------------------------|"
   extenso1
   frase1 = ""
   For m = Len(frase) To 210
      frase1 = frase1 + "*"
   Next
   frase = frase + frase1
   Print #1, "|      " + Mid(frase, 1, 35) + "     |"
   Print #1, "|      " + Mid(frase, 36, 35) + "     |"
   Print #1, "|      " + Mid(frase, 71, 35) + "     |"
   Print #1, "|      " + Mid(frase, 106, 35) + "     |"
   Print #1, "|      " + Mid(frase, 141, 35) + "     |"
   Print #1, "|      " + Mid(frase, 176, 35) + "     |"
   Print #1, "|----------------------------------------------|"
   Print #1, "|                                              |"
   i = 1
   frase3 = ""
   flexestchq.Visible = True
   flexestchq.ColWidth(0) = 1200
   flexestchq.ColWidth(1) = 1200
   flexestchq.Row = 0
   flexestchq.Col = 0
   flexestchq = "Movimento"
   flexestchq.Col = 1
   flexestchq = "Cheque"
   fechacheque
   tbcheque.Open "select * from pesqchequecm ('" & wcodmov & "')", BancoSQL
   If Not tbcheque.EOF Then
      tbcheque.MoveFirst
      Do
        frase3 = frase3 + tbcheque!ncheq + "  "
        If Not flexestchq.Row = i Then
           GoTo acrelinha
        Else
           GoTo continua
        End If
acrelinha:
        flexestchq.Rows = flexestchq.Rows + 1
        flexestchq.Row = i
continua:
        flexestchq.Col = 0
        flexestchq = tbcheque!codmov
        flexestchq.Col = 1
        flexestchq = tbcheque!ncheq
        tbcheque.MoveNext
        i = i + 1
      Loop Until i = 3 Or tbcheque.EOF
      frase2 = ""
      If i = 3 And Not tbcheque.EOF Then
         Do
           frase2 = frase2 + tbcheque!ncheq + "  "
           If Not flexestchq.Row = i Then
              GoTo acrelinha1
           Else
              GoTo continua1
           End If
acrelinha1:
           flexestchq.Rows = flexestchq.Rows + 1
           flexestchq.Row = i
continua1:
           flexestchq.Col = 0
           flexestchq = tbcheque!codmov
           flexestchq.Col = 1
           flexestchq = tbcheque!ncheq
           tbcheque.MoveNext
         Loop Until tbcheque.EOF
      End If
'
'   Set tbcheque = bdcountry.OpenRecordset("select * " _
                           & "from cheque " _
                           & "where codmov = " & wcodmov & "")
'   If Not tbcheque.EOF Then
'      tbcheque.MoveFirst
'      i = 1
'      frase3 = ""
'      Do
'        frase3 = frase3 + tbcheque!ncheq + "  "
'        tbcheque.MoveNext
'        i = i + 1
'      Loop Until i = 3 Or tbcheque.EOF
'      frase2 = ""
'      If i = 3 And Not tbcheque.EOF Then
'         Do
'           frase2 = frase2 + tbcheque!ncheq + "  "
'           tbcheque.MoveNext
'         Loop Until tbcheque.EOF
'      End If
      Print #1, "| Pagamento efetuado em Cheque Nº(s):          |"
      Print #1, "| " + Trim(frase3) + Space(46 - Len("| " + Trim(frase3))) + " |"
      Print #1, "| " + Trim(frase2) + Space(46 - Len("| " + Trim(frase2))) + " |"
      Print #1, "|                                              |"
   Else
      Print #1, "| Pagamento efetuado em " + Trim(cmbformpag); Tab(46); " |"
   End If
End Sub

Private Sub cabecalhobematerm()
   Printer.Print "------------------------------------------------"
   Printer.Print "|                                              |"
   Printer.Print "|          *** LINS COUNTRY CLUB ***           |"
   Printer.Print "|                                              |"
   Printer.Print "------------------------------------------------"
   Printer.Print "|                                              |"
   extenso2
   Printer.Print "| LINS, " + Str(Day(Date)) + " de " + Trim(mes) + " de " + Format(Year(Date), "####") + " Rec: " + Format(wrec, "########") + Space(46 - Len("| LINS, " + Str(Day(Date)) + " de " + Trim(mes) + " de " + Format(Year(Date), "####") + " Rec: " + Format(wrec, "########"))) + " |"
   Printer.Print "|                                              |"
   j = j + 1
   vtexconv = "": removeacentos (txtnome)
'   mskvpag.PromptInclude = False
'   mskvpag = wvalor
'   mskvpag.PromptInclude = True
   Printer.Print "| Recebemos de:                                |"
   Printer.Print "|                                              |"
   Printer.Print "| " + Format(Mid(vtexconv, 1, 40), ">") + Space(46 - Len("| " + Format(Mid(vtexconv, 1, 40), ">"))) + " |"
   Printer.Print "| TITULO N " + mskcodsocio + ", a quantia de R$ " + Format(mskvpag, "#,##0.00") + Space(46 - Len("| TITULO N " + mskcodsocio + ", a quantia de R$ " + Format(mskvpag, "#,##0.00"))) + " |"
   Printer.Print "|----------------------------------------------|"
   extenso1
   frase1 = ""
   For m = Len(frase) To 210
      frase1 = frase1 + "*"
   Next
   frase = frase + frase1
   Printer.Print "|      " + Mid(frase, 1, 35) + "     |"
   Printer.Print "|      " + Mid(frase, 36, 35) + "     |"
   Printer.Print "|      " + Mid(frase, 71, 35) + "     |"
   Printer.Print "|      " + Mid(frase, 106, 35) + "     |"
   Printer.Print "|      " + Mid(frase, 141, 35) + "     |"
   Printer.Print "|      " + Mid(frase, 176, 35) + "     |"
   Printer.Print "|----------------------------------------------|"
   Printer.Print "|                                              |"
   fechacheque
   tbcheque.Open "select * from pesqchequecm ('" & wcodmov & "')", BancoSQL
   If Not tbcheque.EOF Then
      i = 1
      frase3 = ""
      flexestchq.Visible = True
      flexestchq.ColWidth(0) = 1200
      flexestchq.ColWidth(1) = 1200
      flexestchq.Row = 0
      flexestchq.Col = 0
      flexestchq = "Movimento"
      flexestchq.Col = 1
      flexestchq = "Cheque"
      tbcheque.MoveFirst
      Do
        frase3 = frase3 + tbcheque!ncheq + "  "
        If Not flexestchq.Row = i Then
           GoTo acrelinha
        Else
           GoTo continua
        End If
acrelinha:
        flexestchq.Rows = flexestchq.Rows + 1
        flexestchq.Row = i
continua:
        flexestchq.Col = 0
        flexestchq = tbcheque!codmov
        flexestchq.Col = 1
        flexestchq = tbcheque!ncheq
        tbcheque.MoveNext
        i = i + 1
      Loop Until i = 3 Or tbcheque.EOF
      frase2 = ""
      If i = 3 And Not tbcheque.EOF Then
         Do
           frase2 = frase2 + tbcheque!ncheq + "  "
           If Not flexestchq.Row = i Then
              GoTo acrelinha1
           Else
              GoTo continua1
           End If
acrelinha1:
           flexestchq.Rows = flexestchq.Rows + 1
           flexestchq.Row = i
continua1:
           flexestchq.Col = 0
           flexestchq = tbcheque!codmov
           flexestchq.Col = 1
           flexestchq = tbcheque!ncheq
           tbcheque.MoveNext
         Loop Until tbcheque.EOF
      End If
      Printer.Print "| Pagamento efetuado em Cheque Nº(s):          |"
      Printer.Print "| " + Trim(frase3) + Space(46 - Len("| " + Trim(frase3))) + " |"
      Printer.Print "| " + Trim(frase2) + Space(46 - Len("| " + Trim(frase2))) + " |"
      Printer.Print "|                                              |"
   Else
      Printer.Print "| Pagamento efetuado em " + Trim(cmbformpag); Tab(46); " |"
   End If
End Sub

Private Sub cabecalhobematerm1()
   Printer.Print "------------------------------------------------"
   Printer.Print "|                                              |"
   Printer.Print "|          *** LINS COUNTRY CLUB ***           |"
   Printer.Print "|                                              |"
   Printer.Print "|               COPIA DE RECIBO                |"
   Printer.Print "|                                              |"
   Printer.Print "------------------------------------------------"
   Printer.Print "|                                              |"
   extenso2
   Printer.Print "| LINS, " + Str(Day(Date)) + " de " + Trim(mes) + " de " + Format(Year(Date), "####") + " Rec: " + Format(wrec, "########") + Space(46 - Len("| LINS, " + Str(Day(Date)) + " de " + Trim(mes) + " de " + Format(Year(Date), "####") + " Rec: " + Format(wrec, "########"))) + " |"
   Printer.Print "|                                              |"
   j = j + 1
   vtexconv = "": removeacentos (txtnome)
   mskvpag.PromptInclude = False
   mskvpag = wvalor
   mskvpag.PromptInclude = True
   Printer.Print "| Recebemos de:                                |"
   Printer.Print "|                                              |"
   Printer.Print "| " + Format(Mid(vtexconv, 1, 40), ">") + Space(46 - Len("| " + Format(Mid(vtexconv, 1, 40), ">"))) + " |"
   Printer.Print "| TITULO N " + mskcodsocio + ", a quantia de R$ " + Format(mskvpag, "#,##0.00") + Space(46 - Len("| TITULO N " + mskcodsocio + ", a quantia de R$ " + Format(mskvpag, "#,##0.00"))) + " |"
   Printer.Print "|----------------------------------------------|"
   extenso1
   frase1 = ""
   For m = Len(frase) To 210
      frase1 = frase1 + "*"
   Next
   frase = frase + frase1
   Printer.Print "|      " + Mid(frase, 1, 35) + "     |"
   Printer.Print "|      " + Mid(frase, 36, 35) + "     |"
   Printer.Print "|      " + Mid(frase, 71, 35) + "     |"
   Printer.Print "|      " + Mid(frase, 106, 35) + "     |"
   Printer.Print "|      " + Mid(frase, 141, 35) + "     |"
   Printer.Print "|      " + Mid(frase, 176, 35) + "     |"
   Printer.Print "|----------------------------------------------|"
   Printer.Print "|                                              |"
   fechacheque
   tbcheque.Open "select * from pesqchequecm ('" & wcodmov & "')", BancoSQL
   If Not tbcheque.EOF Then
      i = 1
      frase3 = ""
      flexestchq.Visible = True
      flexestchq.ColWidth(0) = 1200
      flexestchq.ColWidth(1) = 1200
      flexestchq.Row = 0
      flexestchq.Col = 0
      flexestchq = "Movimento"
      flexestchq.Col = 1
      flexestchq = "Cheque"
      tbcheque.MoveFirst
      Do
        frase3 = frase3 + tbcheque!ncheq + "  "
        If Not flexestchq.Row = i Then
           GoTo acrelinha
        Else
           GoTo continua
        End If
acrelinha:
        flexestchq.Rows = flexestchq.Rows + 1
        flexestchq.Row = i
continua:
        flexestchq.Col = 0
        flexestchq = tbcheque!codmov
        flexestchq.Col = 1
        flexestchq = tbcheque!ncheq
        tbcheque.MoveNext
        i = i + 1
      Loop Until i = 3 Or tbcheque.EOF
      frase2 = ""
      If i = 3 And Not tbcheque.EOF Then
         Do
           frase2 = frase2 + tbcheque!ncheq + "  "
           If Not flexestchq.Row = i Then
              GoTo acrelinha1
           Else
              GoTo continua1
           End If
acrelinha1:
           flexestchq.Rows = flexestchq.Rows + 1
           flexestchq.Row = i
continua1:
           flexestchq.Col = 0
           flexestchq = tbcheque!codmov
           flexestchq.Col = 1
           flexestchq = tbcheque!ncheq
           tbcheque.MoveNext
         Loop Until tbcheque.EOF
      End If
      Printer.Print "| Pagamento efetuado em Cheque Nº(s):          |"
      Printer.Print "| " + Trim(frase3) + Space(46 - Len("| " + Trim(frase3))) + " |"
      Printer.Print "| " + Trim(frase2) + Space(46 - Len("| " + Trim(frase2))) + " |"
      Printer.Print "|                                              |"
   Else
      Printer.Print "| Pagamento efetuado em " + Trim(cmbformpag); Tab(46); " |"
   End If
End Sub

Private Sub fechamovim1()
   On Error GoTo sai
   tbmovim1.Close
sai:
End Sub

Private Sub fechamovim()
   On Error GoTo sai
   tbmovim.Close
sai:
End Sub

Private Sub fechamenstit()
   On Error GoTo sai
   tbmenstit.Close
sai:
End Sub

Private Sub fechacomissao()
   On Error GoTo sai
   tbcomissao.Close
sai:
End Sub

Private Sub fechapctcomis()
   On Error GoTo sai
   tbpctcomis.Close
sai:
End Sub

Private Sub fechasocios()
   On Error GoTo sai
   tbsocios.Close
sai:
End Sub

Private Sub fechacheque()
   On Error GoTo sai
   tbcheque.Close
sai:
End Sub

Private Sub fechabanco()
   On Error GoTo sai
   tbbanco.Close
sai:
End Sub

Private Sub fechacobrador()
   On Error GoTo sai
   tbcobrador.Close
sai:
End Sub

Private Sub fecharecibo()
   On Error GoTo sai
   tbrecibo.Close
sai:
End Sub

Private Sub fechaextenso()
   On Error GoTo sai
   tbextenso.Close
sai:
End Sub

Private Sub fechadivida()
   On Error GoTo sai
   tbdivida.Close
sai:
End Sub
