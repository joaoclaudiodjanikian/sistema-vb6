VERSION 5.00
Object = "{0C8DE9F2-EAFC-44DF-A13F-B5A9B36ED780}#2.0#0"; "lvButton.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmempresa 
   ClientHeight    =   6945
   ClientLeft      =   1080
   ClientTop       =   1095
   ClientWidth     =   10155
   LinkTopic       =   "Form1"
   ScaleHeight     =   6945
   ScaleWidth      =   10155
   Begin MSDataGridLib.DataGrid dbgridempresa 
      Height          =   4470
      Left            =   1245
      TabIndex        =   25
      Top             =   1710
      Visible         =   0   'False
      Width           =   7515
      _ExtentX        =   13256
      _ExtentY        =   7885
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
      Caption         =   "TABELA DE EMPRESAS"
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "RSOCIAL"
         Caption         =   "RAZÃO SOCIAL"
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
         DataField       =   "RESPON"
         Caption         =   "RESPONSÁVEL"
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
            ColumnWidth     =   4004,788
         EndProperty
         BeginProperty Column01 
            DividerStyle    =   6
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   4004,788
         EndProperty
      EndProperty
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
      Left            =   4665
      MaxLength       =   2
      TabIndex        =   7
      Top             =   2670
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
      Left            =   1320
      MaxLength       =   30
      TabIndex        =   6
      Top             =   2670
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
      Left            =   6285
      MaxLength       =   20
      TabIndex        =   5
      Top             =   2010
      Width           =   2340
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
      Left            =   3435
      MaxLength       =   40
      TabIndex        =   4
      Top             =   2010
      Width           =   2760
   End
   Begin VB.TextBox txtresp 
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
      Left            =   5715
      MaxLength       =   40
      TabIndex        =   2
      Top             =   1350
      Width           =   2910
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
      Left            =   2445
      MaxLength       =   40
      TabIndex        =   1
      Top             =   1350
      Width           =   3210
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
      Left            =   1320
      MaxLength       =   5
      TabIndex        =   0
      Top             =   1350
      Width           =   1065
   End
   Begin MSMask.MaskEdBox mskcnpj 
      Height          =   300
      Left            =   1320
      TabIndex        =   3
      Top             =   2010
      Width           =   2040
      _ExtentX        =   3598
      _ExtentY        =   529
      _Version        =   393216
      Appearance      =   0
      BackColor       =   16382457
      ForeColor       =   10509827
      MaxLength       =   18
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Mask            =   "##.###.###/####-##"
      PromptChar      =   " "
   End
   Begin MSMask.MaskEdBox mskcep 
      Height          =   300
      Left            =   5490
      TabIndex        =   8
      Top             =   2670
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
      Left            =   6855
      TabIndex        =   9
      Top             =   2670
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
   Begin lvButton.lvButtons_H cmdlimpa 
      Height          =   690
      Left            =   6810
      TabIndex        =   20
      Top             =   5340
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
      Image           =   "frmempresa.frx":0000
      ImgSize         =   24
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdfim 
      Height          =   690
      Left            =   5595
      TabIndex        =   21
      Top             =   5340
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
      Image           =   "frmempresa.frx":3052
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdexc 
      Height          =   690
      Left            =   4380
      TabIndex        =   22
      Top             =   5340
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
      Image           =   "frmempresa.frx":33A4
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdalt 
      Height          =   690
      Left            =   3165
      TabIndex        =   23
      Top             =   5340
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
      Image           =   "frmempresa.frx":63F6
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdcad 
      Height          =   690
      Left            =   1950
      TabIndex        =   24
      Top             =   5340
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
      Image           =   "frmempresa.frx":9448
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin VB.Label Label10 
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
      Left            =   6855
      TabIndex        =   19
      Top             =   2460
      Width           =   435
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "CEP"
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
      TabIndex        =   18
      Top             =   2460
      Width           =   375
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "UF"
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
      Left            =   4680
      TabIndex        =   17
      Top             =   2460
      Width           =   255
   End
   Begin VB.Label Label7 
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
      Left            =   1320
      TabIndex        =   16
      Top             =   2460
      Width           =   600
   End
   Begin VB.Label Label6 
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
      Left            =   6285
      TabIndex        =   15
      Top             =   1800
      Width           =   510
   End
   Begin VB.Label Label5 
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
      Left            =   3435
      TabIndex        =   14
      Top             =   1800
      Width           =   825
   End
   Begin VB.Label Label4 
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
      Left            =   1320
      TabIndex        =   13
      Top             =   1125
      Width           =   600
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Responsável"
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
      Left            =   5715
      TabIndex        =   12
      Top             =   1140
      Width           =   1110
   End
   Begin VB.Label Label2 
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
      Left            =   2445
      TabIndex        =   11
      Top             =   1140
      Width           =   735
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "CNPJ"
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
      Left            =   1320
      TabIndex        =   10
      Top             =   1800
      Width           =   480
   End
   Begin VB.Image Image1 
      Height          =   6915
      Left            =   -15
      Picture         =   "frmempresa.frx":C49A
      Stretch         =   -1  'True
      Top             =   0
      Width           =   10140
   End
End
Attribute VB_Name = "frmempresa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbempresa As New ADODB.Recordset

Private Sub cmdalt_Click()
   mskcnpj.PromptInclude = False
   mskcep.PromptInclude = False
   mskfone.PromptInclude = True
   fechaempresa
   tbempresa.Open "select alteraempresa ('" & txtcodigo & "', '" & txtempresa & "', " _
               & "'" & txtresp & "', '" & mskcnpj & "', '" & txtcidade & "', " _
               & "'" & txtendereco & "', '" & txtbairro & "', '" & txtuf & "', " _
               & "'" & mskcep & "', '" & mskfone & "')", BancoSQL
   mskcnpj.PromptInclude = True
   mskcep.PromptInclude = True
   limpacampos
End Sub

Private Sub cmdcad_Click()
   mskcnpj.PromptInclude = False
   mskcep.PromptInclude = False
   mskfone.PromptInclude = True
   fechaempresa
   tbempresa.Open "select inseriempresa ('" & txtcodigo & "', '" & txtempresa & "', " _
               & "'" & txtresp & "', '" & mskcnpj & "', '" & txtcidade & "', " _
               & "'" & txtendereco & "', '" & txtbairro & "', '" & txtuf & "', " _
               & "'" & mskcep & "', '" & mskfone & "')", BancoSQL
   mskcnpj.PromptInclude = True
   mskcep.PromptInclude = True
   limpacampos
End Sub

Private Sub cmdexc_Click()
   If MsgBox("Exclui o registro agora", vbQuestion + vbYesNo, "Atenção") = vbYes Then
      BancoSQL.Execute "delete from empresas where codemp = " & txtcodigo & ""
      limpacampos
   End If
End Sub

Private Sub cmdfim_Click()
   Unload Me
End Sub

Private Sub cmdlimpa_Click()
   limpacampos
End Sub

Private Sub dbgridempresa_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If Not tbempresa.EOF Then
         With tbempresa
            txtcodigo = Trim(!codemp)
            If Not IsNull(!rsocial) Then txtempresa = Trim(!rsocial)
            If Not IsNull(!respon) Then txtresp = Trim(!respon)
            mskcnpj.PromptInclude = False
            If Not IsNull(!CNPJ) Then mskcnpj = !CNPJ
            mskcnpj.PromptInclude = True
            If Not IsNull(!cidade) Then txtcidade = Trim(!cidade)
            If Not IsNull(!uf) Then txtuf = Trim(!uf)
            If Not IsNull(!Ender) Then txtendereco = Trim(!Ender)
            If Not IsNull(!bairro) Then txtbairro = Trim(!bairro)
            mskcep.PromptInclude = False
            If Not IsNull(!cep) Then mskcep = !cep
            mskcep.PromptInclude = True
            mskfone.PromptInclude = False
            If Not IsNull(!fone) Then mskfone = !fone
            mskfone.PromptInclude = True
         End With
      End If
      dbgridempresa.Visible = False
      txtcodigo.SetFocus
   End If
End Sub

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "CADASTRO DE EMPRESAS"
End Sub

Private Sub mskcep_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskfone.SetFocus
End Sub

Private Sub mskcnpj_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then txtendereco.SetFocus
End Sub

Private Sub txtcodigo_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If txtcodigo <> "" Then
         fechaempresa
         tbempresa.Open "select * from pesqempcod('" & txtcodigo & "')", BancoSQL
         If Not tbempresa.EOF Then
            With tbempresa
               If Not IsNull(!rsocial) Then txtempresa = Trim(!rsocial)
               If Not IsNull(!respon) Then txtresp = Trim(!respon)
               mskcnpj.PromptInclude = False
               If Not IsNull(!CNPJ) Then mskcnpj = !CNPJ
               mskcnpj.PromptInclude = True
               If Not IsNull(!cidade) Then txtcidade = Trim(!cidade)
               If Not IsNull(!uf) Then txtuf = Trim(!uf)
               If Not IsNull(!Ender) Then txtendereco = Trim(!Ender)
               If Not IsNull(!bairro) Then txtbairro = Trim(!bairro)
               mskcep.PromptInclude = False
               If Not IsNull(!cep) Then mskcep = !cep
               mskcep.PromptInclude = True
               mskfone.PromptInclude = False
               If Not IsNull(!fone) Then mskfone = !fone
               mskfone.PromptInclude = True
            End With
            cmdcad.Enabled = False
            cmdalt.Enabled = True
            cmdexc.Enabled = True
         Else
            cmdcad.Enabled = True
            cmdalt.Enabled = False
            cmdexc.Enabled = False
         End If
         txtempresa.SetFocus
      End If
   ElseIf KeyCode = vbKeyF5 Then
      fechaempresa
      tbempresa.Open "select * pesqempordcod()", BancoSQL
      If Not tbempresa.EOF Then
         txtcodigo = tbempresa!codemp + 1
      Else
         txtcodigo = 1
      End If
   End If
End Sub

Private Sub mskfone_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If cmdcad.Enabled Then
         cmdcad.SetFocus
      Else
         cmdalt.SetFocus
      End If
   End If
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

Private Sub txtendereco_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtendereco = Format(txtendereco, ">")
      txtbairro.SetFocus
   End If
End Sub

Private Sub txtempresa_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If txtcodigo = "" Then
         fechaempresa
         tbempresa.Open "select * from pesqemprazsoc('" & txtempresa & "')", BancoSQL
         If Not tbempresa.EOF Then
            Set dbgridempresa.DataSource = tbempresa
            dbgridempresa.Visible = True
            dbgridempresa.SetFocus
         End If
      Else
         txtresp.SetFocus
      End If
   End If
End Sub

Private Sub txtresp_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtresp = Format(txtresp, ">")
      mskcnpj.SetFocus
   End If
End Sub

Private Sub txtuf_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtuf = Format(txtuf, ">")
      mskcep.SetFocus
   End If
End Sub

Private Sub limpacampos()
   txtcodigo = ""
   txtempresa = ""
   txtresp = ""
   mskcnpj.Mask = "  .   .   /    -  "
   mskcnpj.Mask = "##.###.###/####-##"
   txtendereco = ""
   txtbairro = ""
   txtcidade = ""
   txtuf = ""
   mskcep.Mask = "         "
   mskcep.Mask = "#####-###"
   mskfone.Mask = "              "
   mskfone.Mask = "(###)####-####"
   cmdcad.Enabled = False
   cmdalt.Enabled = False
   cmdexc.Enabled = False
   txtcodigo.SetFocus
End Sub

Private Sub fechaempresa()
   On Error GoTo sai
   tbempresa.Close
sai:
End Sub
