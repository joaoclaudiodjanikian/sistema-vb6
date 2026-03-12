VERSION 5.00
Object = "{0C8DE9F2-EAFC-44DF-A13F-B5A9B36ED780}#2.0#0"; "lvButton.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmpatrocinio 
   ClientHeight    =   6915
   ClientLeft      =   1095
   ClientTop       =   1245
   ClientWidth     =   9600
   LinkTopic       =   "Form1"
   ScaleHeight     =   6915
   ScaleWidth      =   9600
   Begin MSDataGridLib.DataGrid dbgridempresa 
      Height          =   3690
      Left            =   1245
      TabIndex        =   22
      Top             =   2385
      Visible         =   0   'False
      Width           =   6840
      _ExtentX        =   12065
      _ExtentY        =   6509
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
         DataField       =   "rsocial"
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
         DataField       =   "respon"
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
            ColumnWidth     =   4995,213
         EndProperty
         BeginProperty Column01 
            DividerStyle    =   6
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   4995,213
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dbgridevento 
      Height          =   4305
      Left            =   1875
      TabIndex        =   21
      Top             =   1725
      Visible         =   0   'False
      Width           =   6195
      _ExtentX        =   10927
      _ExtentY        =   7594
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
      Caption         =   "TABELA DE EVENTOS"
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "codeven"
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
            ColumnWidth     =   794,835
         EndProperty
         BeginProperty Column01 
            DividerStyle    =   6
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   4995,213
         EndProperty
      EndProperty
   End
   Begin VB.ComboBox cmbparc 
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
      ItemData        =   "frmpatrocinio.frx":0000
      Left            =   6585
      List            =   "frmpatrocinio.frx":002A
      TabIndex        =   5
      Top             =   2025
      Width           =   1500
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
      Left            =   2550
      Locked          =   -1  'True
      MaxLength       =   40
      TabIndex        =   4
      Top             =   2025
      Width           =   3945
   End
   Begin VB.TextBox txtcodemp 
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
      Left            =   1380
      MaxLength       =   5
      TabIndex        =   3
      Top             =   2025
      Width           =   1065
   End
   Begin VB.TextBox txtevento 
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
      Left            =   4125
      Locked          =   -1  'True
      MaxLength       =   40
      TabIndex        =   2
      Top             =   1380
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
      Left            =   2985
      MaxLength       =   3
      TabIndex        =   1
      Top             =   1380
      Width           =   1050
   End
   Begin lvButton.lvButtons_H cmdlimpa 
      Height          =   690
      Left            =   6465
      TabIndex        =   8
      Top             =   5235
      Width           =   1080
      _ExtentX        =   1905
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
      Image           =   "frmpatrocinio.frx":0055
      ImgSize         =   24
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdfim 
      Height          =   690
      Left            =   5355
      TabIndex        =   9
      Top             =   5235
      Width           =   1080
      _ExtentX        =   1905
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
      Image           =   "frmpatrocinio.frx":30A7
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdexc 
      Height          =   690
      Left            =   4245
      TabIndex        =   10
      Top             =   5235
      Width           =   1080
      _ExtentX        =   1905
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
      Image           =   "frmpatrocinio.frx":33F9
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdalt 
      Height          =   690
      Left            =   3135
      TabIndex        =   11
      Top             =   5235
      Width           =   1080
      _ExtentX        =   1905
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
      Image           =   "frmpatrocinio.frx":644B
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdcad 
      Height          =   690
      Left            =   2025
      TabIndex        =   12
      Top             =   5235
      Width           =   1080
      _ExtentX        =   1905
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
      Image           =   "frmpatrocinio.frx":949D
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin MSMask.MaskEdBox mskdtvcto 
      Height          =   300
      Left            =   1380
      TabIndex        =   0
      Top             =   1380
      Width           =   1455
      _ExtentX        =   2566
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
      Mask            =   "##/##/####"
      PromptChar      =   " "
   End
   Begin MSMask.MaskEdBox mskvapag 
      Height          =   300
      Left            =   1380
      TabIndex        =   6
      Top             =   2670
      Width           =   1350
      _ExtentX        =   2381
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
   Begin MSMask.MaskEdBox mskdtemis 
      Height          =   300
      Left            =   2850
      TabIndex        =   7
      Top             =   2670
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
      Mask            =   "##/##/####"
      PromptChar      =   " "
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data emissão"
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
      Left            =   2850
      TabIndex        =   20
      Top             =   2460
      Width           =   1155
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
      Left            =   1380
      TabIndex        =   19
      Top             =   2460
      Width           =   1155
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Parcelas"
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
      Left            =   6585
      TabIndex        =   18
      Top             =   1815
      Width           =   750
   End
   Begin VB.Label Label5 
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
      Left            =   2550
      TabIndex        =   17
      Top             =   1815
      Width           =   735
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
      Left            =   1380
      TabIndex        =   16
      Top             =   1815
      Width           =   600
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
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
      ForeColor       =   &H00808080&
      Height          =   195
      Left            =   4125
      TabIndex        =   15
      Top             =   1170
      Width           =   615
   End
   Begin VB.Label Label2 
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
      Left            =   2985
      TabIndex        =   14
      Top             =   1170
      Width           =   600
   End
   Begin VB.Label Label1 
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
      ForeColor       =   &H00808080&
      Height          =   195
      Left            =   1380
      TabIndex        =   13
      Top             =   1170
      Width           =   1455
   End
   Begin VB.Image Image1 
      Height          =   6885
      Left            =   0
      Picture         =   "frmpatrocinio.frx":C4EF
      Stretch         =   -1  'True
      Top             =   0
      Width           =   9600
   End
End
Attribute VB_Name = "frmpatrocinio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbarqrec As New ADODB.Recordset
Dim tbeventos As New ADODB.Recordset
Dim tbempresas As New ADODB.Recordset
Dim tbrecibo As New ADODB.Recordset
Dim i  As Integer
Dim wcmcrecb As Double
Dim wdata As Date

Private Sub cmbparc_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskvapag.SetFocus
End Sub

Private Sub cmdalt_Click()
   fechaarqrec
   tbarqrec.Open "select alteraacrecbdtvvapg ('" & Format(mskdtvcto, "yyyy/mm/dd") & "', " _
            & "'" & txtcodigo & "', '" & txtcodemp & "', '" & Replace(mskvapag, ",", ".") & "')", BancoSQL
   limpacampos
End Sub

Private Sub cmdcad_Click()
   fecharecibo
   tbrecibo.Open "select * from pesqrecibo ()", BancoSQL
   If Not tbrecibo.EOF Then
      wcmcrecb = tbrecibo!codmov + 1
   Else
      wcmcrecb = 1
   End If
   For i = 1 To val(cmbparc)
      If i = 1 Then
         wdata = mskdtvcto
      Else
         wdata = Str(Day(CDate(mskdtvcto))) + "/" + Format(wdata + 30, "mm/yyyy")
      End If
      fechaarqrec
      tbarqrec.Open "select inseriarqrec ('" & Format(wdata, "yyyy/mm/dd") & "', " _
               & "'" & wcmcrecb & "', '" & txtcodigo & "', '" & i & "', " _
               & "'" & Format(mskdtemis, "yyyy/mm/dd") & "', '" & Replace(mskvapag, ",", ".") & "', " _
               & "'" & txtcodemp & "')", BancoSQL
      fecharecibo
      tbrecibo.Open "select alterarecibocm ('" & wcmcrecb & "')", BancoSQL
      wcmcrecb = wcmcrecb + 1
   Next
   limpacampos
End Sub

Private Sub cmdexc_Click()
  If MsgBox("Deseja excluir as parcelas" + Chr(13) + _
            "desta data para frente", vbQuestion + vbYesNo, "Atenção") = vbYes Then
     BancoSQL.Execute "delete from acrecb " _
                     & "where to_char(dtvcto, 'yyyy/mm/dd') >= '" & Format(mskdtvcto, "yyyy/mm/dd") & "' and " _
                     & "codcli = '" & txtcodemp & "'"
   End If
   limpacampos
End Sub

Private Sub cmdfim_Click()
   Unload Me
End Sub

Private Sub cmdlimpa_Click()
   limpacampos
End Sub

Private Sub dbgridempresa_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If Not tbempresas.EOF Then
         txtcodemp = Trim(tbempresas!codemp)
         If Not IsNull(tbempresas!rsocial) Then txtempresa = Trim(tbempresas!rsocial)
         dbgridempresa.Visible = False
         txtcodemp.SetFocus
      End If
   End If
End Sub

Private Sub dbgridevento_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If Not tbeventos.EOF Then
         txtcodigo = Trim(tbeventos!codeven)
         If Not IsNull(tbeventos!Descr) Then txtevento = Trim(tbeventos!Descr)
         dbgridevento.Visible = False
         txtcodigo.SetFocus
      End If
   End If
End Sub

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "CADASTRO DE PATROCÍNIOS"
End Sub

Private Sub mskdtemis_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And IsDate(mskdtemis) Then
      mskdtemis = Format(mskdtemis, "dd/mm/yyyy")
      If cmdcad.Enabled Then
         cmdcad.SetFocus
      ElseIf cmdalt.Enabled Then
         cmdalt.SetFocus
      End If
   End If
End Sub

Private Sub mskdtvcto_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And IsDate(mskdtvcto) Then
      mskdtvcto = Format(mskdtvcto, "dd/mm/yyyy")
      txtcodigo.SetFocus
   End If
End Sub

Private Sub mskvapag_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskvapag.MaxLength = 12
      mskdtemis.SetFocus
   End If
End Sub

Private Sub txtcodemp_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If txtcodemp <> "" Then
         fechaempresas
         tbempresas.Open "select * from pesqempcod ('" & txtcodemp & "')", BancoSQL
         If Not tbempresas.EOF Then If Not IsNull(tbempresas!rsocial) Then txtempresa = Trim(tbempresas!rsocial)
         If mskdtvcto <> "  /  /    " Then
            fechaarqrec
            tbarqrec.Open "select * from pesqacrecbcoddtv('" & txtcodemp & "', '" & txtcodemp & "', '" & txtcodigo & "', " _
                     & "'" & Format(mskdtvcto, "yyyy/mm/dd") & "', '" & Format(mskdtvcto, "yyyy/mm/dd") & "')", BancoSQL
            If Not tbarqrec.EOF Then
               If tbarqrec!dtpgto = "11/11/1111" Then
                  mskdtemis.PromptInclude = False
                  If Not IsNull(tbarqrec!dtemis) Then mskdtemis = Format(tbarqrec!dtemis, "dd/mm/yyyy")
                  mskdtemis.PromptInclude = True
                  mskdtvcto.PromptInclude = False
                  If Not IsNull(tbarqrec!dtvcto) Then mskdtvcto = Format(tbarqrec!dtvcto, "dd/mm/yyyy")
                  mskdtvcto.PromptInclude = True
                  mskvapag = tbarqrec!vlrecb
                  If Not IsNull(tbarqrec!parcela) Then cmbparc = tbarqrec!parcela
                  cmbparc.Locked = True
               End If
               cmdcad.Enabled = False
               cmdalt.Enabled = True
               cmdexc.Enabled = True
            Else
               cmdcad.Enabled = True
               cmdalt.Enabled = False
               cmdexc.Enabled = False
            End If
            cmbparc.SetFocus
         End If
      Else
         fechaempresas
         tbempresas.Open "select * from pesqemprazsoc ('')", BancoSQL
         If Not tbempresas.EOF Then
            Set dbgridempresa.DataSource = tbempresas
            dbgridempresa.Visible = True
            dbgridempresa.SetFocus
         End If
      End If
   End If
End Sub

Private Sub txtcodigo_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If txtcodigo <> "" Then
         fechaeventos
         tbeventos.Open "select * from pesqeventocod ('" & txtcodigo & "')", BancoSQL
         If Not tbeventos.EOF Then If Not IsNull(tbeventos!Descr) Then txtevento = Trim(tbeventos!Descr)
         txtcodemp.SetFocus
      Else
         fechaeventos
         tbeventos.Open "select * from pesqeventodesc ('')", BancoSQL
         If Not tbeventos.EOF Then
            Set dbgridevento.DataSource = tbeventos
            dbgridevento.Visible = True
            dbgridevento.SetFocus
         End If
      End If
   End If
End Sub

Private Sub limpacampos()
   txtcodigo = ""
   txtevento = ""
   txtcodemp = ""
   txtempresa = ""
   cmbparc = ""
   cmbparc.Locked = False
   mskvapag.Mask = "            "
   mskvapag.Mask = ""
   mskvapag.MaxLength = 7
   mskdtemis.Mask = "  /  /    "
   mskdtemis.Mask = "##/##/####"
   mskdtvcto.Mask = "  /  /    "
   mskdtvcto.Mask = "##/##/####"
   mskdtvcto.SetFocus
   cmdcad.Enabled = False
   cmdalt.Enabled = False
   cmdexc.Enabled = False
End Sub

Private Sub fechaarqrec()
   On Error GoTo sai
   tbarqrec.Close
sai:
End Sub

Private Sub fechaempresas()
   On Error GoTo sai
   tbempresas.Close
sai:
End Sub

Private Sub fechaeventos()
   On Error GoTo sai
   tbeventos.Close
sai:
End Sub

Private Sub fecharecibo()
   On Error GoTo sai
   tbrecibo.Close
sai:
End Sub
