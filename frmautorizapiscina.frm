VERSION 5.00
Object = "{0C8DE9F2-EAFC-44DF-A13F-B5A9B36ED780}#2.0#0"; "lvButton.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmautorizapiscina 
   Caption         =   "AUTORIZAÇÃO ÚNICA - PISCINA ABERTA"
   ClientHeight    =   7245
   ClientLeft      =   1875
   ClientTop       =   1980
   ClientWidth     =   12675
   LinkTopic       =   "Form1"
   ScaleHeight     =   7245
   ScaleWidth      =   12675
   Begin MSDataGridLib.DataGrid dbgridsocio 
      Height          =   3795
      Left            =   1710
      TabIndex        =   2
      Top             =   2100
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
      Left            =   3060
      MaxLength       =   30
      TabIndex        =   11
      Top             =   2310
      Width           =   3960
   End
   Begin MSDataGridLib.DataGrid dbgriddep 
      Height          =   3135
      Left            =   1740
      TabIndex        =   10
      Top             =   2640
      Visible         =   0   'False
      Width           =   5805
      _ExtentX        =   10239
      _ExtentY        =   5530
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
   Begin MSMask.MaskEdBox mskdep 
      Height          =   300
      Left            =   1875
      TabIndex        =   12
      Top             =   2310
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
   Begin VB.Frame Frame21 
      Caption         =   "Impressoras"
      Height          =   705
      Left            =   7440
      TabIndex        =   3
      Top             =   5955
      Width           =   3630
      Begin VB.ComboBox cboimpressora 
         Height          =   315
         ItemData        =   "frmautorizapiscina.frx":0000
         Left            =   75
         List            =   "frmautorizapiscina.frx":0002
         TabIndex        =   4
         Top             =   240
         Width           =   3450
      End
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
      Left            =   3060
      MaxLength       =   210
      TabIndex        =   1
      Top             =   1755
      Width           =   3960
   End
   Begin MSMask.MaskEdBox mskcodsocio 
      Height          =   300
      Left            =   1860
      TabIndex        =   0
      Top             =   1755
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
   Begin lvButton.lvButtons_H cmdimprime 
      Height          =   690
      Left            =   2205
      TabIndex        =   7
      Top             =   2955
      Width           =   1275
      _ExtentX        =   2249
      _ExtentY        =   1217
      Caption         =   "&Imprime"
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
      Image           =   "frmautorizapiscina.frx":0004
      ImgSize         =   32
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdfim 
      Height          =   690
      Left            =   3525
      TabIndex        =   8
      Top             =   2955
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
      Image           =   "frmautorizapiscina.frx":087B
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdlimpa 
      Height          =   690
      Left            =   4740
      TabIndex        =   9
      Top             =   2955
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
      Image           =   "frmautorizapiscina.frx":0BCD
      ImgSize         =   24
      cBack           =   16777215
   End
   Begin VB.Image Image4 
      BorderStyle     =   1  'Fixed Single
      Height          =   1575
      Left            =   9420
      Picture         =   "frmautorizapiscina.frx":3C1F
      Stretch         =   -1  'True
      Top             =   1200
      Width           =   1215
   End
   Begin VB.Label Label2 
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
      Left            =   1875
      TabIndex        =   14
      Top             =   2100
      Width           =   720
   End
   Begin VB.Label Label1 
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
      Left            =   3075
      TabIndex        =   13
      Top             =   2100
      Width           =   495
   End
   Begin VB.Image Image3 
      Appearance      =   0  'Flat
      Height          =   3060
      Left            =   8505
      Picture         =   "frmautorizapiscina.frx":619F
      Stretch         =   -1  'True
      Top             =   3330
      Visible         =   0   'False
      Width           =   3960
   End
   Begin VB.Image Image2 
      BorderStyle     =   1  'Fixed Single
      Height          =   1575
      Left            =   8145
      Picture         =   "frmautorizapiscina.frx":AE4B
      Stretch         =   -1  'True
      Top             =   1215
      Width           =   1215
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
      Left            =   1860
      TabIndex        =   6
      Top             =   1545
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
      Left            =   3060
      TabIndex        =   5
      Top             =   1545
      Width           =   495
   End
   Begin VB.Image Image1 
      Height          =   7410
      Left            =   0
      Picture         =   "frmautorizapiscina.frx":D3CB
      Stretch         =   -1  'True
      Top             =   0
      Width           =   12675
   End
End
Attribute VB_Name = "frmautorizapiscina"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbsocios As New ADODB.Recordset
Dim tbdepend As New ADODB.Recordset
Dim impressoras As Printer
Dim i

Private Sub cboimpressora_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskcodsocio.SetFocus
   End If
End Sub

Private Sub cmdfim_Click()
   Unload Me
End Sub

Private Sub cmdimprime_Click()
   mskcodsocio.PromptInclude = False
   If txtnomedep = "" Then
      If CDate(tbsocios!dtnsoc) <> CDate("1111-11-11") Then
         If Month(tbsocios!dtnsoc) <> Month(Now) Then
            BancoSQL.Execute "update socio set dtnsoc = '" & Format(Now, "yyyy-mm-dd") & "' where codsoc = '" & mskcodsocio & "'"
         Else
            If MsgBox("Associado já tirou autorização este mês, no dia " + Format(tbsocios!dtnsoc, "dd/mm/yyyy") + Chr(13) + _
                      " confirma mesmo assim", vbQuestion + vbYesNo, "Atenção") = vbYes Then
               BancoSQL.Execute "update socio set dtnsoc = '" & Format(Now, "yyyy-mm-dd") & "' where codsoc = '" & mskcodsocio & "'"
            Else
               limpacampos
               mskcodsocio.PromptInclude = True
               Exit Sub
            End If
         End If
      End If
   Else
      If CDate(tbdepend!dtautoriza) <> CDate("1111-11-11") Then
         If Month(tbdepend!dtautoriza) <> Month(Now) Then
            BancoSQL.Execute "update depend set dtautoriza = '" & Format(Now, "yyyy-mm-dd") & "' where codsoc = '" & mskcodsocio & "' and seqdep = '" & mskdep & "'"
         Else
            If MsgBox("Associado já tirou autorização este mês, no dia " + Format(tbdepend!dtautoriza, "dd/mm/yyyy") + Chr(13) + _
                      " confirma mesmo assim", vbQuestion + vbYesNo, "Atenção") = vbYes Then
               BancoSQL.Execute "update depend set dtautoriza = '" & Format(Now, "yyyy-mm-dd") & "' where codsoc = '" & mskcodsocio & "' and seqdep = '" & mskdep & "'"
            Else
               limpacampos
               mskcodsocio.PromptInclude = True
               Exit Sub
            End If
         End If
      End If
   End If
   mskcodsocio.PromptInclude = True
   For Each impressoras In Printers
       Set Printer = impressoras
       If impressoras.DeviceName = cboimpressora.Text Then Exit For
   Next
'     cll.ShowPrinter
   Printer.FontName = "Courier new"
   Printer.FontSize = 14
   Printer.FontBold = True
   Printer.Print "    AUTORIZAÇÃO ÚNICA"
   Printer.PaintPicture Image3, 100, 1200, 3960, 3060
   Printer.FontSize = 10
   Printer.Print
   Printer.Print "PARA ENTRADA NA PISCINA ABERTA SEM"
   Printer.Print "A CARTEIRA DE SÓCIO"
   Printer.Print
   Printer.Print "ESTÁ  AUTORIZADO  A   ENTRADA   DO"
   Printer.Print "ASSOCIADO    ABAIXO  INDICADO,  NO"
   Printer.Print "DIA " + Format(Now, "dd/mm/yyyy")
   Printer.Print
   If txtnomedep = "" Then
      Printer.Print "NOME: " + Trim(txtnome)
   Else
      Printer.Print "NOME: " + Trim(txtnomedep)
   End If
   Printer.Print "SÓCIO Nº: "; mskcodsocio
   Printer.Print
   Printer.Print "OBSERVAÇÃO:  ESTA  AUTORIZAÇÃO  SÓ"
   Printer.Print "VALE PARA A  DATA  ACIMA  INDICADA"
   Printer.Print
   Printer.Print "ESSA  AUTORIZAÇÃO  SÓ  PODERÁ  SER"
   Printer.Print "UTILIZADA UMA  VEZ  AO  MÊS, SENDO"
   Printer.Print "QUE NA PRÓXIMA A ENTRADA  SÓ  SERÁ"
   Printer.Print "FEITA SOMENTE COM  A  APRESENTAÇÃO"
   Printer.Print "DA CARTEIRA  DE SÓCIO"
   Printer.Print
   Printer.Print "FUNC SECRETARIA:"
   Printer.Print
   Printer.Print
   Printer.Print "PORTEIRO PISCINA:"
   If txtnomedep = "" Then
      Printer.PaintPicture Image2, 1500, 5900, 1215, 1545
   Else
      Printer.PaintPicture Image4, 1500, 5900, 1215, 1545
   End If
   Printer.EndDoc
End Sub

Private Sub cmdlimpa_Click()
   limpacampos
End Sub

Private Sub dbgriddep_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If Not tbdepend.EOF Then
         mskdep.PromptInclude = False
         If Not IsNull(tbdepend!seqdep) Then mskdep = Trim(tbdepend!seqdep)
         mskdep.PromptInclude = True
         If Not IsNull(tbdepend!nome) Then txtnomedep = Trim(tbdepend!nome)
         On Error GoTo erro1
         Image4.Picture = LoadPicture(Trim(mskcodsocio) + Trim(mskdep) + ".jpg")
         GoTo pula
erro1:
      End If
pula:
      dbgriddep.Visible = False
      mskdep.SetFocus
   End If
End Sub

Private Sub dbgridsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskcodsocio.PromptInclude = False
      mskcodsocio = tbsocios!codsoc
      mskcodsocio.PromptInclude = True
      If Not IsNull(tbsocios!nome) Then txtnome = tbsocios!nome
      mskcodsocio.SetFocus
      dbgridsocio.Visible = False
      cmdimprime.Enabled = True
   End If
End Sub

Private Sub Form_Load()
   BancoSQL.Execute "update socio set dtnsoc = '1111-11-11' where dtnsoc is null"
   BancoSQL.Execute "update depend set dtautoriza = '1111-11-11' where dtautoriza is null"
   cboimpressora.Clear
   For i = 0 To Printers.Count - 1
      cboimpressora.AddItem Printers(i).DeviceName
   Next i
   If cboimpressora.ListCount > 0 Then cboimpressora.ListIndex = 0
End Sub

Private Sub mskcodsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And mskcodsocio <> " -    " Then
      mskcodsocio.PromptInclude = False
      fechasocios
      tbsocios.Open "select * from pesqsoccod ('" & mskcodsocio & "')", BancoSQL
      If Not tbsocios.EOF Then verificanome
      mskcodsocio.PromptInclude = True
      mskdep.SetFocus
   End If
End Sub

Private Sub mskdep_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If mskdep <> "  " Then
         mskcodsocio.PromptInclude = False
         fechadepend
         tbdepend.Open "select * from depend where codsoc = '" & mskcodsocio & "' and seqdep = '" & mskdep & "'", BancoSQL
         If Not tbdepend.EOF Then
            With tbdepend
               If Not IsNull(!nome) Then txtnomedep = Trim(!nome)
               On Error GoTo erro2
               Image4.Picture = LoadPicture(Trim(mskcodsocio) + Trim(mskdep) + ".jpg")
               GoTo pula
erro2:
               Image4.Picture = LoadPicture("aguia.jpg")
            End With
         End If
pula:
         txtnomedep.SetFocus
      End If
   End If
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

Private Sub verificanome()
   If txtnome = "" Then
      mskcodsocio.PromptInclude = False
      fechasocios
      tbsocios.Open "select * from pesqsoccod ('" & mskcodsocio & "')", BancoSQL
      If Not tbsocios.EOF Then If Not IsNull(tbsocios!nome) Then txtnome = Trim(tbsocios!nome)
      On Error GoTo erro2
      Image2.Picture = LoadPicture(mskcodsocio + ".jpg")
      GoTo pula
erro2:
      Image2.Picture = LoadPicture("aguia.jpg")
pula:
      mskcodsocio.PromptInclude = True
      cmdimprime.Enabled = True
   End If
End Sub

Private Sub limpacampos()
   cmdimprime.Enabled = False
   mskcodsocio.Mask = " -    "
   mskcodsocio.Mask = "#-####"
   txtnome = ""
   Image2.Picture = LoadPicture("aguia.jpg")
   mskdep.Mask = "  "
   mskdep.Mask = "##"
   txtnomedep = ""
   Image4.Picture = LoadPicture("aguia.jpg")
   mskcodsocio.SetFocus
End Sub

Private Sub fechasocios()
   On Error GoTo sai
   tbsocios.Close
sai:
End Sub

Private Sub fechadepend()
   On Error GoTo sai
   tbdepend.Close
sai:
End Sub

Private Sub nada()
   Printer.FontName = "Courier new"
   Printer.FontSize = 14
   Printer.FontBold = True
   Printer.Print "    AUTORIZAÇÃO ÚNICA"
   Printer.PaintPicture Image3, 100, 600, 3960, 3060
   Printer.FontSize = 7
   Printer.FontBold = False
   Printer.Print "------------------------------------------------"
   Printer.Print
   Printer.Print
   Printer.Print "PARA ENTRADA NA PISCINA ABERTA SEM A CARTEIRA DE"
   Printer.Print "SÓCIO"
   Printer.Print
   Printer.Print "ESTÁ  AUTORIZADO A ENTRADA DO  ASSOCIADO  ABAIXO"
   Printer.Print "INDICADO, NO DIA " + Format(Now, "dd/mm/yyyy")
   Printer.Print
   Printer.Print "NOME: " + Trim(txtnome)
   Printer.Print "SÓCIO Nº: "; mskcodsocio
   Printer.Print
   Printer.FontBold = True
   Printer.Print "OBSERVAÇÃO: ESTA AUTORIZAÇÃO SÓ VALE PARA A DATA"
   Printer.Print "ACIMA INDICADA"
   Printer.Print
   Printer.FontBold = False
   Printer.Print "ESSA AUTORIZAÇÃO SÓ PODERÁ SER UTILIZADA UMA VEZ"
   Printer.Print "AO MÊS, SENDO QUE NA PRÓXIMA A ENTRADA  SÓ  SERÁ"
   Printer.Print "FEITA SOMENTE COM A APRESENTAÇÃO DA CARTEIRA  DE"
   Printer.Print "SÓCIO"
   Printer.Print
   Printer.Print "FUNCIONÁRIO SECRETARIA:"
   Printer.Print
   Printer.Print
   Printer.Print "PORTEIRO PISCINA:"
   Printer.PaintPicture Image2, 1500, 4380, 1215, 1545
   Printer.EndDoc
End Sub

Private Sub txtnomedep_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If mskdep = "  " And mskcodsocio <> " -    " Then
         mskcodsocio.PromptInclude = False
         fechadepend
         tbdepend.Open "select * from depend where codsoc = '" & mskcodsocio & "'", BancoSQL
         If Not tbdepend.EOF Then
            Set dbgriddep.DataSource = tbdepend
            dbgriddep.Visible = True
            dbgriddep.SetFocus
         End If
         mskcodsocio.PromptInclude = True
      ElseIf mskdep = "  " And mskcodsocio = " -    " Then
         fechadepend
         tbdepend.Open "select * from depend where nome = '" & txtnomedep & "'", BancoSQL
         If Not tbdepend.EOF Then
            Set dbgriddep.DataSource = tbdepend
            dbgriddep.Visible = True
            dbgriddep.SetFocus
         End If
      End If
   End If
End Sub
