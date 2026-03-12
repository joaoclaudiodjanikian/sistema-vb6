VERSION 5.00
Object = "{0C8DE9F2-EAFC-44DF-A13F-B5A9B36ED780}#2.0#0"; "lvButton.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmparcdiv 
   ClientHeight    =   6300
   ClientLeft      =   1830
   ClientTop       =   1620
   ClientWidth     =   8790
   LinkTopic       =   "Form1"
   ScaleHeight     =   6300
   ScaleWidth      =   8790
   Begin MSDataGridLib.DataGrid dbgridsocio 
      Height          =   3840
      Left            =   1140
      TabIndex        =   7
      Top             =   1680
      Visible         =   0   'False
      Width           =   6195
      _ExtentX        =   10927
      _ExtentY        =   6773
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
      Caption         =   "TABELA DE SÓCIOS"
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "codsoc"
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
            DividerStyle    =   6
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   1094,74
         EndProperty
         BeginProperty Column01 
            DividerStyle    =   6
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   4004,788
         EndProperty
      EndProperty
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid flexparc 
      Height          =   1875
      Left            =   1230
      TabIndex        =   20
      Top             =   2370
      Visible         =   0   'False
      Width           =   4380
      _ExtentX        =   7726
      _ExtentY        =   3307
      _Version        =   393216
      Cols            =   3
      FixedCols       =   0
      GridLinesFixed  =   1
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _NumberOfBands  =   1
      _Band(0).Cols   =   3
   End
   Begin VB.ComboBox cmbparcela 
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
      ItemData        =   "frmparcdiv.frx":0000
      Left            =   3690
      List            =   "frmparcdiv.frx":0036
      TabIndex        =   3
      Top             =   1935
      Width           =   1365
   End
   Begin lvButton.lvButtons_H cmdcad 
      Height          =   690
      Left            =   1665
      TabIndex        =   14
      Top             =   4815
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
      Image           =   "frmparcdiv.frx":006D
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdalt 
      Height          =   690
      Left            =   2775
      TabIndex        =   13
      Top             =   4815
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
      Image           =   "frmparcdiv.frx":30BF
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdexc 
      Height          =   690
      Left            =   3885
      TabIndex        =   12
      Top             =   4815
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
      Image           =   "frmparcdiv.frx":6111
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdfim 
      Height          =   690
      Left            =   4995
      TabIndex        =   11
      Top             =   4815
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
      Image           =   "frmparcdiv.frx":9163
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdlimpa 
      Height          =   690
      Left            =   6105
      TabIndex        =   10
      Top             =   4815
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
      Image           =   "frmparcdiv.frx":94B5
      ImgSize         =   24
      cBack           =   16777215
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
      Width           =   4290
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
   Begin MSMask.MaskEdBox mskdtvcto 
      Height          =   300
      Left            =   1410
      TabIndex        =   2
      Top             =   1950
      Width           =   1485
      _ExtentX        =   2619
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
   Begin MSMask.MaskEdBox mskmulta 
      Height          =   300
      Left            =   5835
      TabIndex        =   4
      Top             =   1935
      Width           =   990
      _ExtentX        =   1746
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
      Format          =   "##0.00"
      PromptChar      =   " "
   End
   Begin MSMask.MaskEdBox mskdtemis 
      Height          =   300
      Left            =   1410
      TabIndex        =   5
      Top             =   2685
      Width           =   1485
      _ExtentX        =   2619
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
   Begin MSMask.MaskEdBox mskvsd1 
      Height          =   300
      Left            =   5490
      TabIndex        =   6
      Top             =   2685
      Width           =   1335
      _ExtentX        =   2355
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
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Valor mensal"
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
      TabIndex        =   19
      Top             =   2475
      Width           =   1095
   End
   Begin VB.Label Label6 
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
      Left            =   1410
      TabIndex        =   18
      Top             =   2475
      Width           =   1155
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "% multa"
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
      Left            =   5835
      TabIndex        =   17
      Top             =   1725
      Width           =   660
   End
   Begin VB.Label Label4 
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
      Left            =   3690
      TabIndex        =   16
      Top             =   1740
      Width           =   750
   End
   Begin VB.Label Label3 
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
      Left            =   1410
      TabIndex        =   15
      Top             =   1740
      Width           =   1455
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
      TabIndex        =   9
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
      TabIndex        =   8
      Top             =   1080
      Width           =   855
   End
   Begin VB.Image Image1 
      Height          =   6285
      Left            =   0
      Picture         =   "frmparcdiv.frx":C507
      Stretch         =   -1  'True
      Top             =   0
      Width           =   8775
   End
End
Attribute VB_Name = "frmparcdiv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbtitulos As New ADODB.Recordset
Dim tbsocios As New ADODB.Recordset
Dim i, wcodmov As Integer

Private Sub cmbparcela_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskmulta.SetFocus
End Sub

Private Sub cmdalt_Click()
   mskcodsocio.PromptInclude = False
   fechatitulos
   tbtitulos.Open "select altdivparc ('" & mskcodsocio & "', '" & Format(mskdtvcto, "yyyy/mm/dd") & "', " _
            & "'" & cmbparcela & "', '" & Replace(CDbl(mskvsd1), ",", ".") & "', " _
            & "'" & Replace(CDbl(Format(mskmulta, "##0.00")), ",", ".") & "', '" & Format(mskdtemis, "yyyy/mm/dd") & "')", BancoSQL
   mskcodsocio.PromptInclude = True
   limpacampos
End Sub

Private Sub cmdcad_Click()
   fechatitulos
   tbtitulos.Open "select * from pesqdividaordcm ()", BancoSQL
   If Not tbtitulos.EOF Then
      wcodmov = tbtitulos!codmov + 1
   Else
      wcodmov = 1
   End If
   mskcodsocio.PromptInclude = False
   fechatitulos
   tbtitulos.Open "select inseridivparc('" & mskcodsocio & "', '" & Format(mskdtvcto, "yyyy/mm/dd") & "', " _
               & "1, '" & Replace(CDbl(mskvsd1), ",", ".") & "', '" & Replace(Format(CDbl(mskmulta), "##0.00"), ",", ".") & "', " _
               & "'" & Format(mskdtemis, "yyyy/mm/dd") & "', '" & wcodmov & "')", BancoSQL
   For i = 1 To val(cmbparcela) - 1
      fechatitulos
      tbtitulos.Open "select inseridivparc('" & mskcodsocio & "', '" & Format(flexparc.TextMatrix(i, 0), "yyyy/mm/dd") & "', " _
                  & "'" & flexparc.TextMatrix(i, 1) & "', '" & Replace(CDbl(mskvsd1), ",", ".") & "', '" & Replace(CDbl(Format(mskmulta, "##0.00")), ",", ".") & "', " _
                  & "'" & Format(mskdtemis, "yyyy/mm/dd") & "', '" & wcodmov & "')", BancoSQL
   Next
   mskcodsocio.PromptInclude = True
   flexparc.Rows = flexparc.Rows - i
   flexparc.Visible = False
   limpacampos
End Sub

Private Sub cmdexc_Click()
   If MsgBox("Deseja excluir", vbQuestion + vbYesNo, "Atenção") = vbYes Then
      mskcodsocio.PromptInclude = False
      BancoSQL.Execute "delete from divida where codsoc = '" & mskcodsocio & "' and " _
      & "to_char(dtvcto, 'yyyy/mm/dd') = '" & Format(mskdtvcto, "yyyy/mm/dd") & "'"
      mskcodsocio.PromptInclude = True
      limpacampos
   End If
End Sub

Private Sub cmdfim_Click()
   Unload Me
End Sub

Private Sub cmdlimpa_Click()
   limpacampos
End Sub

Private Sub dbgridsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskcodsocio.PromptInclude = False
      mskcodsocio = tbsocios!codsoc
      mskcodsocio.PromptInclude = True
      If Not IsNull(tbsocios!nome) Then txtnome = Trim(tbsocios!nome)
      mskcodsocio.SetFocus
      dbgridsocio.Visible = False
   End If
End Sub
Private Sub flexparc_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyEscape Then
      flexparc.Visible = False
      cmdcad.Enabled = True
   End If
End Sub

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "PARCELAMENTO DE DIVÍDA"
End Sub

Private Sub mskcodsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskcodsocio.PromptInclude = False
      fechasocios
      tbsocios.Open "select * from pesqsoccod ('" & mskcodsocio & "')", BancoSQL
      If Not tbsocios.EOF Then
         If Not IsNull(tbsocios!nome) Then txtnome = Trim(tbsocios!nome)
         mskdtvcto.SetFocus
      End If
      mskcodsocio.PromptInclude = True
   End If
End Sub

Private Sub mskdtemis_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If IsDate(mskdtemis) Then
         mskdtemis = Format(mskdtemis, "dd/mm/yyyy")
         mskvsd1.SetFocus
      End If
   End If
End Sub

Private Sub mskdtvcto_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If IsDate(mskdtvcto) Then
         mskcodsocio.PromptInclude = False
         fechatitulos
         tbtitulos.Open "select * from pesqdivcoddtv ('" & mskcodsocio & "', '" & mskcodsocio & "', " _
                     & "'" & Format(mskdtvcto, "yyyy/mm/dd") & "', '" & Format(mskdtvcto, "yyyy/mm/dd") & "')", BancoSQL
         mskcodsocio.PromptInclude = True
         If Not tbtitulos.EOF Then
            If Not IsNull(tbtitulos!parcela) Then cmbparcela = Trim(tbtitulos!parcela)
            If Not IsNull(tbtitulos!multa) Then mskmulta = Trim(tbtitulos!multa)
            mskdtemis.PromptInclude = False
            If Not IsNull(tbtitulos!dtemis) Then mskdtemis = tbtitulos!dtemis
            mskdtemis.PromptInclude = True
            If Not IsNull(tbtitulos!Valor) Then mskvsd1 = tbtitulos!Valor
            cmdcad.Enabled = False
            cmdalt.Enabled = True
            cmdexc.Enabled = True
         Else
            cmdcad.Enabled = True
            cmdalt.Enabled = False
            cmdexc.Enabled = False
         End If
         cmbparcela.SetFocus
      End If
   End If
End Sub

Private Sub mskmulta_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskdtemis.SetFocus
End Sub

Private Sub mskvsd1_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If val(cmbparcela) > 1 Then
         flexparc.Visible = True
         flexparc.Row = 0
         flexparc.Col = 0
         flexparc.ColWidth(0) = 1200
         flexparc = "Data vcto"
         flexparc.Col = 1
         flexparc.ColWidth(1) = 1200
         flexparc = "Parcelas"
         flexparc.Col = 2
         flexparc.ColWidth(2) = 1200
         flexparc = "valor"
         flexparc.Row = 1
         For i = 2 To val(cmbparcela)
            flexparc.Col = 0
            If Mid(Format(CDate(mskdtvcto) + (30 * (i - 1)), "dd/mm/yyyy"), 1, 2) <> 15 Then
               flexparc = "15/" + Format(CDate(mskdtvcto) + (30 * (i - 1)), "mm/yyyy")
            Else
               flexparc = Format(CDate(mskdtvcto) + (30 * (i - 1)), "dd/mm/yyyy")
            End If
            flexparc.Col = 1
            flexparc = i
            flexparc.Col = 2
            flexparc = Format(mskvsd1, "###,##0.00")
            flexparc.Rows = flexparc.Rows + 1
            flexparc.Row = i
         Next
         flexparc.SetFocus
      End If
   End If
End Sub

Private Sub limpacampos()
   mskcodsocio.Mask = " -    "
   mskcodsocio.Mask = "#-####"
   txtnome = ""
   mskdtvcto.Mask = "  /  /    "
   mskdtvcto.Mask = "##/##/####"
   mskdtemis.Mask = "  /  /    "
   mskdtemis.Mask = "##/##/####"
   mskvsd1.Mask = "            "
   mskvsd1.Mask = ""
   mskmulta.Mask = "      "
   mskmulta.Mask = ""
   cmbparcela = ""
   cmdcad.Enabled = False
   cmdalt.Enabled = False
   cmdexc.Enabled = False
   mskcodsocio.SetFocus
End Sub

Private Sub fechatitulos()
   On Error GoTo sai
   tbtitulos.Close
sai:
End Sub
   
Private Sub fechasocios()
   On Error GoTo sai
   tbsocios.Close
sai:
End Sub
