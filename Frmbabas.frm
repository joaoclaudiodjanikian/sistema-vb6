VERSION 5.00
Object = "{0C8DE9F2-EAFC-44DF-A13F-B5A9B36ED780}#2.0#0"; "lvButton.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form Frmbabas 
   Caption         =   "Cadastro de Babás - Autorização de entrada"
   ClientHeight    =   8385
   ClientLeft      =   510
   ClientTop       =   870
   ClientWidth     =   10920
   LinkTopic       =   "Form1"
   ScaleHeight     =   8385
   ScaleWidth      =   10920
   Begin MSDataGridLib.DataGrid dbgridsocio 
      Height          =   5700
      Left            =   1320
      TabIndex        =   6
      Top             =   1710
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
   Begin VB.TextBox txtcodbaba 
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
      Left            =   5310
      MaxLength       =   40
      TabIndex        =   3
      Top             =   2070
      Width           =   1125
   End
   Begin MSDataGridLib.DataGrid dbgridbaba 
      Height          =   5025
      Left            =   1305
      TabIndex        =   10
      Top             =   2385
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
      Height          =   300
      Left            =   1395
      MaxLength       =   40
      TabIndex        =   2
      Top             =   2070
      Width           =   3900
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
      Left            =   2505
      MaxLength       =   40
      TabIndex        =   1
      Top             =   1365
      Width           =   3945
   End
   Begin MSMask.MaskEdBox mskcodsocio 
      Height          =   300
      Left            =   1380
      TabIndex        =   0
      Top             =   1365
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
      Left            =   1410
      TabIndex        =   4
      Top             =   2850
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
   Begin MSMask.MaskEdBox mskdtfim 
      Height          =   300
      Left            =   3480
      TabIndex        =   5
      Top             =   2850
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
      Left            =   7020
      TabIndex        =   13
      Top             =   3945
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
      Image           =   "Frmbabas.frx":0000
      ImgSize         =   24
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdfim 
      Height          =   690
      Left            =   5805
      TabIndex        =   14
      Top             =   3945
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
      Image           =   "Frmbabas.frx":3052
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdexc 
      Height          =   690
      Left            =   4590
      TabIndex        =   15
      Top             =   3945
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
      Image           =   "Frmbabas.frx":33A4
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdalt 
      Height          =   690
      Left            =   3375
      TabIndex        =   16
      Top             =   3945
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
      Image           =   "Frmbabas.frx":63F6
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdcad 
      Height          =   690
      Left            =   2160
      TabIndex        =   17
      Top             =   3945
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
      Image           =   "Frmbabas.frx":9448
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cód babá"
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
      Left            =   5310
      TabIndex        =   18
      Top             =   1875
      Width           =   810
   End
   Begin VB.Image Image3 
      BorderStyle     =   1  'Fixed Single
      Height          =   1575
      Left            =   8055
      Picture         =   "Frmbabas.frx":C49A
      Stretch         =   -1  'True
      Top             =   1350
      Width           =   1215
   End
   Begin VB.Image Image2 
      BorderStyle     =   1  'Fixed Single
      Height          =   1575
      Left            =   6705
      Picture         =   "Frmbabas.frx":D978
      Stretch         =   -1  'True
      Top             =   1350
      Width           =   1215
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
      Left            =   3480
      TabIndex        =   12
      Top             =   2640
      Width           =   840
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
      Left            =   1410
      TabIndex        =   11
      Top             =   2640
      Width           =   945
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Babá"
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
      Left            =   1395
      TabIndex        =   9
      Top             =   1875
      Width           =   435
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
      Left            =   1380
      TabIndex        =   8
      Top             =   1155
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
      Left            =   2505
      TabIndex        =   7
      Top             =   1170
      Width           =   495
   End
   Begin VB.Image Image1 
      Height          =   8370
      Left            =   0
      Picture         =   "Frmbabas.frx":EE56
      Stretch         =   -1  'True
      Top             =   0
      Width           =   10890
   End
End
Attribute VB_Name = "Frmbabas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbsocio As New ADODB.Recordset
Dim tbbaba As New ADODB.Recordset

Private Sub cmdalt_Click()
   BancoSQL.Execute "update babas set dataini = '" & Format(mskdtini, "yyyy-mm-dd") & "', datafim = '" & Format(mskdtfim, "yyyy-mm-dd") & "', " _
                   & " codbaba = '" & txtcodbaba & "' where codsoc = '" & Replace(mskcodsocio, "-", "") & "' and nomebaba = '" & txtbaba & "'"
   limpacampos
End Sub

Private Sub cmdcad_Click()
   BancoSQL.Execute "insert into babas (codsoc, nomebaba, dataini, datafim, codbaba) values ('" & Replace(mskcodsocio, "-", "") & "', '" & txtbaba & "', " _
                   & "'" & Format(mskdtini, "yyyy-mm-dd") & "', '" & Format(mskdtfim, "yyyy-mm-dd") & "', '" & txtcodbaba & "')"
   limpacampos
End Sub

Private Sub cmdexc_Click()
   If MsgBox("Deseja excluir mesmo o registro", vbQuestion + vbYesNo, "Atenção") = vbYes Then
      BancoSQL.Execute "delete from babas where codsoc = '" & Replace(mskcodsocio, "-", "") & "' and nomebaba = '" & txtbaba & "' and " _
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

Private Sub dbgridbaba_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If Not tbbaba.EOF Then
         txtbaba = Trim(tbbaba!nomebaba)
         txtcodbaba = Trim(tbbaba!codbaba)
         vtexconv = "": removeacentos (txtcodbaba)
         On Error GoTo erro2
         Image3.Picture = LoadPicture(Replace(mskcodsocio, "-", "") + " - " + Replace(LCase(vtexconv), " ", "") + ".jpg")
         GoTo pula
erro2:
         Image3.Picture = LoadPicture("aguia.jpg")
pula:
         If MsgBox("Deseja alterar a(s) data(s) deste registro", vbQuestion + vbYesNo, "Atenção") = vbYes Then
            mskdtini.PromptInclude = False
            mskdtfim.PromptInclude = False
            mskdtini = tbbaba!dataini
            mskdtfim = tbbaba!datafim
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
         dbgridbaba.Visible = False
         mskdtini.SetFocus
      End If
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
      txtbaba.SetFocus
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
            txtbaba.SetFocus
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

Private Sub mskdtini_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If IsDate(mskdtini) Then
         mskdtfim.SetFocus
      End If
   End If
End Sub

Private Sub txtbaba_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      fechababa
      tbbaba.Open "select * from babas where codsoc = '" & Replace(mskcodsocio, "-", "") & "' and to_ascii(nomebaba) ~* '" & txtbaba & "'", BancoSQL
      If Not tbbaba.EOF Then
         txtcodbaba = Trim(tbbaba!codbaba)
         vtexconv = "": removeacentos (txtcodbaba)
         On Error GoTo erro2
         Image3.Picture = LoadPicture(Replace(mskcodsocio, "-", "") + " - " + Replace(LCase(vtexconv), " ", "") + ".jpg")
         GoTo pula
erro2:
         Image3.Picture = LoadPicture("aguia.jpg")
pula:
         Set dbgridbaba.DataSource = tbbaba
         dbgridbaba.Visible = True
         dbgridbaba.SetFocus
      Else
         cmdcad.Enabled = True
         cmdalt.Enabled = False
         cmdexc.Enabled = False
         mskdtini.SetFocus
      End If
   End If
End Sub

Private Sub fechasocio()
   On Error GoTo sai
   tbsocio.Close
sai:
End Sub

Private Sub fechababa()
   On Error GoTo sai
   tbbaba.Close
sai:
End Sub

Private Sub limpacampos()
   mskcodsocio.Mask = " -    "
   mskcodsocio.Mask = "#-####"
   txtnome = ""
   txtbaba = ""
   txtcodbaba = ""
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
