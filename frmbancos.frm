VERSION 5.00
Object = "{0C8DE9F2-EAFC-44DF-A13F-B5A9B36ED780}#2.0#0"; "lvButton.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmbancos 
   ClientHeight    =   4635
   ClientLeft      =   2790
   ClientTop       =   2250
   ClientWidth     =   6585
   LinkTopic       =   "Form1"
   ScaleHeight     =   4635
   ScaleWidth      =   6585
   Begin MSDataGridLib.DataGrid dbgridbanco 
      Height          =   2970
      Left            =   1020
      TabIndex        =   9
      Top             =   1200
      Visible         =   0   'False
      Width           =   6225
      _ExtentX        =   10980
      _ExtentY        =   5239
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
      Caption         =   "TABELA DE BANCOS"
      ColumnCount     =   9
      BeginProperty Column00 
         DataField       =   "codbco"
         Caption         =   "BANCO"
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
         DataField       =   "nombco"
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
      BeginProperty Column02 
         DataField       =   "numag"
         Caption         =   "AGÊNCIA"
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
         DataField       =   "nomag"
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
      BeginProperty Column04 
         DataField       =   "uf"
         Caption         =   "UF"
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
         DataField       =   "cidade"
         Caption         =   "CIDADE"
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
      BeginProperty Column06 
         DataField       =   "endereco"
         Caption         =   "ENDEREÇO"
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
      BeginProperty Column07 
         DataField       =   "fone"
         Caption         =   "FONE"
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
      BeginProperty Column08 
         DataField       =   "contato"
         Caption         =   "CONTATO"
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
            ColumnWidth     =   1409,953
         EndProperty
         BeginProperty Column01 
            DividerStyle    =   6
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   3750,236
         EndProperty
         BeginProperty Column02 
            DividerStyle    =   6
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   1409,953
         EndProperty
         BeginProperty Column03 
            DividerStyle    =   6
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   3750,236
         EndProperty
         BeginProperty Column04 
            DividerStyle    =   6
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column05 
            DividerStyle    =   6
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   3750,236
         EndProperty
         BeginProperty Column06 
            DividerStyle    =   6
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   4004,788
         EndProperty
         BeginProperty Column07 
            DividerStyle    =   6
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   1800
         EndProperty
         BeginProperty Column08 
            DividerStyle    =   6
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   3750,236
         EndProperty
      EndProperty
   End
   Begin VB.TextBox txtcontato 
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
      Left            =   4545
      MaxLength       =   20
      TabIndex        =   8
      Top             =   2910
      Width           =   2700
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
      Left            =   1095
      MaxLength       =   40
      TabIndex        =   7
      Top             =   2910
      Width           =   3210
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
      Left            =   4515
      MaxLength       =   2
      TabIndex        =   5
      Top             =   2220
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
      Left            =   1095
      MaxLength       =   30
      TabIndex        =   4
      Top             =   2220
      Width           =   3225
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
      Left            =   2415
      MaxLength       =   30
      TabIndex        =   3
      Top             =   1560
      Width           =   4815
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
      Left            =   2415
      MaxLength       =   30
      TabIndex        =   1
      Top             =   870
      Width           =   4830
   End
   Begin lvButton.lvButtons_H cmdlimpa 
      Height          =   690
      Left            =   6045
      TabIndex        =   10
      Top             =   3435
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
      ImgSize         =   24
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdfim 
      Height          =   690
      Left            =   4830
      TabIndex        =   11
      Top             =   3435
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
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdexc 
      Height          =   690
      Left            =   3615
      TabIndex        =   12
      Top             =   3435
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
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdalt 
      Height          =   690
      Left            =   2400
      TabIndex        =   13
      Top             =   3435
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
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdcad 
      Height          =   690
      Left            =   1185
      TabIndex        =   14
      Top             =   3435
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
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin MSMask.MaskEdBox mskbanco 
      Height          =   300
      Left            =   1095
      TabIndex        =   0
      Top             =   870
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
      Left            =   1095
      TabIndex        =   2
      Top             =   1560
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
   Begin MSMask.MaskEdBox mskfone 
      Height          =   300
      Left            =   5460
      TabIndex        =   6
      Top             =   2220
      Width           =   1770
      _ExtentX        =   3122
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
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Contato"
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
      Left            =   4560
      TabIndex        =   23
      Top             =   2685
      Width           =   675
   End
   Begin VB.Label Label8 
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
      Left            =   1125
      TabIndex        =   22
      Top             =   2685
      Width           =   825
   End
   Begin VB.Label Label7 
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
      Left            =   5460
      TabIndex        =   21
      Top             =   1995
      Width           =   435
   End
   Begin VB.Label Label6 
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
      Left            =   4515
      TabIndex        =   20
      Top             =   1995
      Width           =   375
   End
   Begin VB.Label Label5 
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
      Left            =   1125
      TabIndex        =   19
      Top             =   1995
      Width           =   600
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
      Left            =   2415
      TabIndex        =   18
      Top             =   1335
      Width           =   495
   End
   Begin VB.Label Label3 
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
      ForeColor       =   &H00808080&
      Height          =   195
      Left            =   1125
      TabIndex        =   17
      Top             =   1335
      Width           =   705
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
      Left            =   2415
      TabIndex        =   16
      Top             =   630
      Width           =   495
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cód Banco"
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
      Left            =   1125
      TabIndex        =   15
      Top             =   630
      Width           =   945
   End
   Begin VB.Image Image1 
      Height          =   4740
      Left            =   0
      Picture         =   "frmbancos.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   8355
   End
End
Attribute VB_Name = "frmbancos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbbanco As New ADODB.Recordset

Private Sub cmdalt_Click()
   Dim wagenc
   If mskagencia = "" Then wagenc = 0 Else wagenc = mskagencia
   mskfone.PromptInclude = False
   fechabanco
   tbbanco.Open "select alterabanco ('" & mskbanco & "', '" & txtnome & "', " _
            & "'" & wagenc & "', '" & txtagencia & "', " _
            & "'" & txtcidade & "', '" & txtuf & "', " _
            & "'" & txtendereco & "', '" & mskfone & "', " _
            & "'" & txtcontato & "')", BancoSQL
   mskfone.PromptInclude = True
   limpacampos
End Sub

Private Sub cmdcad_Click()
   Dim wagenc, wcodbco
   If mskagencia = "" Then wagenc = 0 Else wagenc = mskagencia
   If mskbanco = "" Then wcodbco = 0 Else wcodbco = mskbanco
   mskfone.PromptInclude = False
   fechabanco
   tbbanco.Open "select inseribanco ('" & mskbanco & "', '" & txtnome & "', " _
            & "'" & wagenc & "', '" & txtagencia & "', " _
            & "'" & txtcidade & "', '" & txtuf & "', " _
            & "'" & txtendereco & "', '" & mskfone & "', " _
            & "'" & txtcontato & "')", BancoSQL
   mskfone.PromptInclude = True
   limpacampos
End Sub

Private Sub cmdexc_Click()
   If MsgBox("Exclui o registro agora", vbQuestion + vbYesNo, "Atenção") = vbYes Then
      fechabanco
      BancoSQL.Execute "delete from banco where codbco = " & mskbanco & ""
      limpacampos
   End If
End Sub

Private Sub cmdfim_Click()
   Unload Me
End Sub

Private Sub cmdlimpa_Click()
   limpacampos
End Sub

Private Sub dbgridbanco_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If Not tbbanco.EOF Then
         With tbbanco
            If Not IsNull(!codbco) Then mskbanco = !codbco
            If Not IsNull(!nombco) Then txtnome = Trim(!nombco)
            mskagencia.PromptInclude = False
            If Not IsNull(!numag) Then mskagencia = Trim(!numag)
            If Not IsNull(!nomag) Then txtagencia = Trim(!nomag)
            If Not IsNull(!cidade) Then txtcidade = Trim(!cidade)
            If Not IsNull(!uf) Then txtuf = Trim(!uf)
            If Not IsNull(!endereco) Then txtendereco = Trim(!endereco)
            mskfone.PromptInclude = False
            If Not IsNull(!fone) Then mskfone = Trim(!fone)
            mskfone.PromptInclude = True
            If Not IsNull(!contato) Then txtcontato = Trim(!contato)
         End With
      End If
      dbgridbanco.Visible = False
      mskbanco.SetFocus
   End If
End Sub

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "CADASTRO DE BANCOS"
End Sub

Private Sub mskagencia_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then txtagencia.SetFocus
End Sub

Private Sub mskbanco_GotFocus()
   cmdcad.Enabled = False
   cmdalt.Enabled = False
   cmdexc.Enabled = False
End Sub

Private Sub mskbanco_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskbanco.PromptInclude = False
      If mskbanco <> "" Then
         fechabanco
         tbbanco.Open "select * from pesqbancocod ('" & mskbanco & "')", BancoSQL
         If Not tbbanco.EOF Then
            With tbbanco
               If Not IsNull(!nombco) Then txtnome = Trim(!nombco)
               mskagencia.PromptInclude = False
               If Not IsNull(!numag) Then mskagencia = Trim(!numag)
               If Not IsNull(!nomag) Then txtagencia = Trim(!nomag)
               If Not IsNull(!cidade) Then txtcidade = Trim(!cidade)
               If Not IsNull(!uf) Then txtuf = Trim(!uf)
               If Not IsNull(!endereco) Then txtendereco = Trim(!endereco)
               mskfone.PromptInclude = False
               If Not IsNull(!fone) Then mskfone = Trim(!fone)
               mskfone.PromptInclude = True
               If Not IsNull(!contato) Then txtcontato = Trim(!contato)
            End With
            cmdcad.Enabled = False
            cmdalt.Enabled = True
            cmdexc.Enabled = True
         Else
            cmdcad.Enabled = True
            cmdalt.Enabled = False
            cmdexc.Enabled = False
         End If
         txtnome.SetFocus
      End If
   ElseIf KeyCode = vbKeyF1 Then
      mskbanco.Mask = "  "
      mskbanco.Mask = "##"
      txtnome = ""
      txtnome.SetFocus
   End If
End Sub

Private Sub mskfone_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then txtendereco.SetFocus
End Sub

Private Sub txtagencia_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtagencia = Format(txtagencia, ">")
      txtcidade.SetFocus
   End If
End Sub

Private Sub txtcidade_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtcidade = Format(txtcidade, ">")
      txtuf.SetFocus
   End If
End Sub

Private Sub txtcontato_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtcontato = Format(txtcontato, ">")
      If cmdcad.Enabled Then
         cmdcad.SetFocus
      Else
         cmdalt.SetFocus
      End If
   End If
End Sub

Private Sub txtendereco_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtendereco = Format(txtendereco, ">")
      txtcontato.SetFocus
   End If
End Sub

Private Sub txtnome_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskbanco.PromptInclude = False
      If mskbanco = "" Then
         fechabanco
         tbbanco.Open "select * from pesqbancodesc ('" & txtnome & "')", BancoSQL
         If Not tbbanco.EOF Then
            Set dbgridbanco.DataSource = tbbanco
            dbgridbanco.Visible = True
            dbgridbanco.SetFocus
         End If
      Else
         txtnome = Format(txtnome, ">")
         mskagencia.SetFocus
      End If
   End If
End Sub

Private Sub limpacampos()
   mskbanco.Mask = "   "
   mskbanco.Mask = "###"
   txtnome = ""
   mskagencia.Mask = "    "
   mskagencia.Mask = "####"
   txtagencia = ""
   txtcidade = ""
   txtuf = ""
   mskfone.Mask = "(   )    -    "
   mskfone.Mask = "(###)####-####"
   txtendereco = ""
   txtcontato = ""
   mskbanco.SetFocus
End Sub

Private Sub txtuf_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtuf = Format(txtuf, ">")
      mskfone.SetFocus
   End If
End Sub

Private Sub fechabanco()
   On Error GoTo sai
   tbbanco.Close
sai:
End Sub


