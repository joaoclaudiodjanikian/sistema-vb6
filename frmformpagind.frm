VERSION 5.00
Object = "{0C8DE9F2-EAFC-44DF-A13F-B5A9B36ED780}#2.0#0"; "lvButton.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmformpagind 
   ClientHeight    =   5445
   ClientLeft      =   2220
   ClientTop       =   2130
   ClientWidth     =   7290
   LinkTopic       =   "Form1"
   ScaleHeight     =   5445
   ScaleWidth      =   7290
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid flexparc 
      Height          =   1935
      Left            =   960
      TabIndex        =   15
      Top             =   2790
      Visible         =   0   'False
      Width           =   5310
      _ExtentX        =   9366
      _ExtentY        =   3413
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
      _Band(0).GridLinesBand=   1
      _Band(0).TextStyleBand=   0
      _Band(0).TextStyleHeader=   0
   End
   Begin MSDataGridLib.DataGrid dbgridsocio 
      Height          =   3150
      Left            =   960
      TabIndex        =   14
      Top             =   1485
      Visible         =   0   'False
      Width           =   5310
      _ExtentX        =   9366
      _ExtentY        =   5556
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
      ItemData        =   "frmformpagind.frx":0000
      Left            =   1095
      List            =   "frmformpagind.frx":0036
      TabIndex        =   5
      Top             =   2385
      Width           =   1770
   End
   Begin VB.ComboBox cmbformpag 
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
      ItemData        =   "frmformpagind.frx":006D
      Left            =   3105
      List            =   "frmformpagind.frx":0083
      TabIndex        =   2
      Top             =   1740
      Width           =   1785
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
      Left            =   2220
      MaxLength       =   40
      TabIndex        =   1
      Top             =   1095
      Width           =   3945
   End
   Begin MSMask.MaskEdBox mskcodsocio 
      Height          =   300
      Left            =   1095
      TabIndex        =   0
      Top             =   1095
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
   Begin MSMask.MaskEdBox mskdtcad 
      Height          =   300
      Left            =   1095
      TabIndex        =   3
      Top             =   1740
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
   Begin MSMask.MaskEdBox mskmulta 
      Height          =   300
      Left            =   5175
      TabIndex        =   4
      Top             =   1740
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
   Begin MSMask.MaskEdBox mskvsd1 
      Height          =   300
      Left            =   4590
      TabIndex        =   6
      Top             =   2385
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
   Begin lvButton.lvButtons_H cmdcad 
      Height          =   690
      Left            =   990
      TabIndex        =   20
      Top             =   4035
      Width           =   1050
      _ExtentX        =   1852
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
      Image           =   "frmformpagind.frx":00C7
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdalt 
      Height          =   690
      Left            =   2055
      TabIndex        =   19
      Top             =   4035
      Width           =   1005
      _ExtentX        =   1773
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
      Image           =   "frmformpagind.frx":3119
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdexc 
      Height          =   690
      Left            =   3075
      TabIndex        =   18
      Top             =   4035
      Width           =   1035
      _ExtentX        =   1826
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
      Image           =   "frmformpagind.frx":616B
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdfim 
      Height          =   690
      Left            =   4125
      TabIndex        =   17
      Top             =   4035
      Width           =   1095
      _ExtentX        =   1931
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
      Image           =   "frmformpagind.frx":91BD
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdlimpa 
      Height          =   690
      Left            =   5235
      TabIndex        =   16
      Top             =   4035
      Width           =   1020
      _ExtentX        =   1799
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
      Image           =   "frmformpagind.frx":950F
      ImgSize         =   24
      cBack           =   16777215
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Valor da parcela"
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
      Left            =   4590
      TabIndex        =   13
      Top             =   2175
      Width           =   1410
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Parcela(s)"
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
      Left            =   1095
      TabIndex        =   12
      Top             =   2175
      Width           =   870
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
      Left            =   5175
      TabIndex        =   11
      Top             =   1530
      Width           =   660
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Forma pagamento"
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
      Left            =   3105
      TabIndex        =   10
      Top             =   1530
      Width           =   1515
   End
   Begin VB.Label Label3 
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
      Left            =   1095
      TabIndex        =   9
      Top             =   1530
      Width           =   1725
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
      Left            =   1095
      TabIndex        =   8
      Top             =   885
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
      Left            =   2220
      TabIndex        =   7
      Top             =   885
      Width           =   495
   End
   Begin VB.Image Image1 
      Height          =   5445
      Left            =   0
      Picture         =   "frmformpagind.frx":C561
      Stretch         =   -1  'True
      Top             =   0
      Width           =   7290
   End
End
Attribute VB_Name = "frmformpagind"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbtitulos As New ADODB.Recordset
Dim tbmenscarn As New ADODB.Recordset
Dim tbrecibo As New ADODB.Recordset
Dim tbsocios As New ADODB.Recordset
Dim i As Integer
Dim wcodmov As Double

Private Sub cmbformpag_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskmulta.SetFocus
End Sub

Private Sub cmbparcela_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskvsd1.SetFocus
End Sub

Private Sub cmdalt_Click()
   Dim wformpag
   mskcodsocio.PromptInclude = False
   If cmbformpag = "Cheque" Then
      wformpag = "C"
   ElseIf cmbformpag = "Dinheiro" Then
      wformpag = "D"
   ElseIf cmbformpag = "Parcelas" Then
      wformpag = "P"
   ElseIf cmbformpag = "Cartão Crédito" Then
      wformpag = "R"
   ElseIf cmbformpag = "Cartão Débito" Then
      wformpag = "T"
   ElseIf cmbformpag = "Pix" Then
      wformpag = "X"
   End If
   fechatitulos
   tbtitulos.Open "select alteramenstitu('" & mskcodsocio & "', " _
               & "1, '1111/11/11', '" & Format(mskdtcad, "yyyy/mm/dd") & "', " _
               & "'1111/11/11', 0, 0, " _
               & "'" & wformpag & "', 0, '" & Replace(Format(mskmulta, "##0.00"), ",", ".") & "', " _
               & "'', 0, 0", BancoSQL
   mskcodsocio.PromptInclude = True
   limpacampos
End Sub

Private Sub cmdcad_Click()
   Dim wformpag
   fecharecibo
   tbrecibo.Open "select * from pesqrecibo()", BancoSQL
   If Not tbrecibo.EOF Then
      wcodmov = tbrecibo!codmov + 1
   Else
      wcodmov = 1
   End If
   mskcodsocio.PromptInclude = False
   If cmbformpag = "Cheque" Then
      wformpag = "C"
   ElseIf cmbformpag = "Dinheiro" Then
      wformpag = "D"
   ElseIf cmbformpag = "Parcelas" Then
      wformpag = "P"
   ElseIf cmbformpag = "Cartão Crédito" Then
      wformpag = "R"
   ElseIf cmbformpag = "Cartão Débito" Then
      wformpag = "T"
   ElseIf cmbformpag = "Pix" Then
      wformpag = "X"
   End If
   fechatitulos
   tbtitulos.Open "select inserimenstitu('" & mskcodsocio & "', " _
               & "1, '1111/11/11', '" & Format(mskdtcad, "yyyy/mm/dd") & "', " _
               & "'1111/11/11', '" & Replace(mskvsd1, ",", ".") & "', '" & wcodmov & "', " _
               & "'" & wformpag & "', 0, '" & Replace(Format(mskmulta, "##0.00"), ",", ".") & "', " _
               & "'', 0, 0)", BancoSQL
   mskcodsocio.PromptInclude = True
   For i = 1 To val(cmbparcela) - 1
      If cmbformpag = "Cheque" Then
         wformpag = "C"
      ElseIf cmbformpag = "Dinheiro" Then
         wformpag = "D"
      ElseIf cmbformpag = "Parcelas" Then
         wformpag = "P"
      ElseIf cmbformpag = "Cartão Crédito" Then
         wformpag = "R"
      ElseIf cmbformpag = "Cartão Débito" Then
         wformpag = "T"
      ElseIf cmbformpag = "Pix" Then
         wformpag = "X"
      End If
      wcodmov = wcodmov + 1
      mskcodsocio.PromptInclude = False
      fechatitulos
      tbtitulos.Open "select inserimenstitu('" & mskcodsocio & "', " _
                  & "'" & flexparc.TextMatrix(i, 1) & "', '1111/11/11', '" & Format(flexparc.TextMatrix(i, 0), "yyyy/mm/dd") & "', " _
                  & "'1111/11/11', '" & Replace(mskvsd1, ",", ".") & "', '" & wcodmov & "', " _
                  & "'" & wformpag & "', 0, '" & Replace(Format(mskmulta, "##0.00"), ",", ".") & "', " _
                  & "'', 0, 0", BancoSQL
      mskcodsocio.PromptInclude = True
   Next
   flexparc.Rows = flexparc.Rows - i
   flexparc.Visible = False
   limpacampos
End Sub

Private Sub cmdexc_Click()
   If MsgBox("Deseja excluir", vbYesNo, "Atenção") = vbYes Then
      mskcodsocio.PromptInclude = False
      BancoSQL.Execute "delete from menstitu where codsoc = " & mskcodsocio & " and to_char(dtvenc, 'yyyy/mm/dd') = '" & Format(mskdtcad, "yyyy/mm/dd") & "'"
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
      If Not tbsocios.EOF Then
         With tbsocios
            mskcodsocio.PromptInclude = False
            If Not IsNull(!codsoc) Then mskcodsocio = !codsoc
            mskcodsocio.PromptInclude = True
            If Not IsNull(!nome) Then txtnome = Trim(!nome)
         End With
      End If
      dbgridsocio.Visible = False
      mskcodsocio.SetFocus
   End If
End Sub

Private Sub flexparc_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyEscape Then flexparc.Visible = False
End Sub

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "FORMA DE PAGAMENTO - INDIVIDUAL"
End Sub

Private Sub mskcodsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskcodsocio.PromptInclude = False
      If mskcodsocio <> "" Then
         fechasocios
         tbsocios.Open "select * from pesqsoccod ('" & mskcodsocio & "')", BancoSQL
         If Not tbsocios.EOF Then If Not IsNull(tbsocios!nome) Then txtnome = Trim(tbsocios!nome)
         fechamenscarn
         tbmenscarn.Open "select * from pesqmenscarncodsoc ('" & mskcodsocio & "')", BancoSQL
         If Not tbmenscarn.EOF Then
            MsgBox "Associado já está pagando mensalidade", vbInformation, "Atenção"
         End If
         mskdtcad.SetFocus
      End If
      mskcodsocio.PromptInclude = True
   ElseIf KeyCode = vbKeyF1 Then
      mskcodsocio.PromptInclude = True
      mskcodsocio.Mask = "      "
      mskcodsocio.Mask = "#-####"
      txtnome.Locked = False
      txtnome = ""
      txtnome.SetFocus
   End If
End Sub

Private Sub mskdtcad_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If mskdtcad <> "  /  /    " And IsDate(mskdtcad) Then
         mskdtcad = Format(mskdtcad, "dd/mm/yyyy")
         mskcodsocio.PromptInclude = False
         fechatitulos
         tbtitulos.Open "select * from pesqmenstitcoddtv ('" & mskcodsocio & "', '" & mskcodsocio & "', '" & Format(mskdtcad, "yyyy/mm/dd") & "', '" & Format(mskdtcad, "yyyy/mm/dd") & "')", BancoSQL
         mskcodsocio.PromptInclude = True
         If Not tbtitulos.EOF Then
            If Not IsNull(tbtitulos!nparc) Then cmbparcela = Trim(tbtitulos!nparc)
            If Not IsNull(tbtitulos!vlparc) Then mskvsd1 = tbtitulos!vlparc
            If Not IsNull(tbtitulos!fpgto) Then
               If tbtitulos!fpgto = "C" Then
                  cmbformpag = "Cheque"
               ElseIf tbtitulos!fpgto = "D" Then
                  cmbformpag = "Dinheiro"
               ElseIf tbtitulos!fpgto = "P" Then
                  cmbformpag = "Parcelas"
               ElseIf tbtitulos!fpgto = "R" Then
                  cmbformpag = "Cartão Crédito"
               ElseIf tbtitulos!fpgto = "T" Then
                  cmbformpag = "Cartão Débito"
               ElseIf tbtitulos!fpgto = "X" Then
                  cmbformpag = "Pix"
               End If
            End If
            If Not IsNull(tbtitulos!pctmult) Then mskmulta = tbtitulos!pctmult
            cmdcad.Enabled = False
            cmdalt.Enabled = True
            cmdexc.Enabled = True
         Else
            cmdcad.Enabled = True
            cmdalt.Enabled = False
            cmdexc.Enabled = False
         End If
         cmbformpag.SetFocus
      Else
         MsgBox "Digite uma data válida", vbInformation, "Atenção"
      End If
   End If
End Sub

Private Sub mskmulta_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then cmbparcela.SetFocus
End Sub

Private Sub mskvsd1_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If val(cmbparcela) > 1 And cmdcad.Enabled Then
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
         flexparc = "Valor"
         flexparc.Row = 1
         For i = 2 To val(cmbparcela)
            flexparc.Col = 0
            If Mid(Format(CDate(mskdtcad) + (30 * (i - 1)), "dd/mm/yyyy"), 1, 2) <> 15 Then
               flexparc = "15/" + Format(CDate(mskdtcad) + (30 * (i - 1)), "mm/yyyy")
            Else
               flexparc = Format(CDate(mskdtcad) + (30 * (i - 1)), "dd/mm/yyyy")
            End If
            flexparc.Col = 1
            flexparc = i
            flexparc.Col = 2
            flexparc = Format(mskvsd1, "###,##0.00")
            flexparc.Rows = flexparc.Rows + 1
            flexparc.Row = i
         Next
         flexparc.SetFocus
      Else
         If cmdcad.Enabled Then
            cmdcad.SetFocus
         Else
            cmdalt.SetFocus
         End If
      End If
   End If
End Sub

Private Sub txtnome_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtnome.Locked = True
      mskcodsocio.PromptInclude = False
      If mskcodsocio = "" Then
         fechasocios
         tbsocios.Open "select * from pesqsocnome ('" & txtnome & "')", BancoSQL
         If Not tbsocios.EOF Then
            Set dbgridsocio.DataSource = tbsocios
            dbgridsocio.Visible = True
            dbgridsocio.SetFocus
         End If
      End If
      mskcodsocio.PromptInclude = True
   End If
End Sub

Private Sub limpacampos()
   mskcodsocio.PromptInclude = True
   mskcodsocio.Mask = " -    "
   mskcodsocio.Mask = "#-####"
   txtnome = ""
   mskdtcad.Mask = "  /  /    "
   mskdtcad.Mask = "##/##/####"
   cmbformpag = ""
   mskmulta = ""
   cmbparcela = ""
   mskvsd1 = ""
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

Private Sub fecharecibo()
   On Error GoTo sai
   tbrecibo.Close
sai:
End Sub

Private Sub fechasocios()
   On Error GoTo sai
   tbsocios.Close
sai:
End Sub

Private Sub fechamenscarn()
   On Error GoTo sai
   tbmenscarn.Close
sai:
End Sub
