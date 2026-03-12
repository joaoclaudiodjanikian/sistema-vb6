VERSION 5.00
Object = "{0C8DE9F2-EAFC-44DF-A13F-B5A9B36ED780}#2.0#0"; "lvButton.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmformpag 
   ClientHeight    =   4635
   ClientLeft      =   3195
   ClientTop       =   2325
   ClientWidth     =   6270
   LinkTopic       =   "Form1"
   ScaleHeight     =   4635
   ScaleWidth      =   6270
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid flexparc 
      Height          =   2805
      Left            =   780
      TabIndex        =   12
      Top             =   1365
      Visible         =   0   'False
      Width           =   4650
      _ExtentX        =   8202
      _ExtentY        =   4948
      _Version        =   393216
      BackColor       =   2295740
      ForeColor       =   16777215
      Cols            =   3
      FixedCols       =   0
      BackColorFixed  =   9116957
      ForeColorFixed  =   16777215
      BackColorBkg    =   16777215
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
      ItemData        =   "frmformpag.frx":0000
      Left            =   2790
      List            =   "frmformpag.frx":0036
      TabIndex        =   1
      Top             =   990
      Width           =   1305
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
      ItemData        =   "frmformpag.frx":006D
      Left            =   885
      List            =   "frmformpag.frx":0083
      TabIndex        =   0
      Top             =   990
      Width           =   1785
   End
   Begin lvButton.lvButtons_H cmdfim 
      Height          =   690
      Left            =   3120
      TabIndex        =   5
      Top             =   3195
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
      Image           =   "frmformpag.frx":00C7
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdcad 
      Height          =   690
      Left            =   1965
      TabIndex        =   6
      Top             =   3195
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
      Image           =   "frmformpag.frx":0419
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin MSMask.MaskEdBox mskmulta 
      Height          =   300
      Left            =   4260
      TabIndex        =   2
      Top             =   990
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
   Begin MSMask.MaskEdBox mskdtcad 
      Height          =   300
      Left            =   885
      TabIndex        =   3
      Top             =   1680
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
   Begin MSMask.MaskEdBox mskvsd1 
      Height          =   300
      Left            =   3675
      TabIndex        =   4
      Top             =   1680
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
   Begin VB.Label Label5 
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
      Left            =   3675
      TabIndex        =   11
      Top             =   1470
      Width           =   1410
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data de cadastro"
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
      Left            =   885
      TabIndex        =   10
      Top             =   1470
      Width           =   1485
   End
   Begin VB.Label Label3 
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
      Left            =   4260
      TabIndex        =   9
      Top             =   780
      Width           =   660
   End
   Begin VB.Label Label2 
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
      Left            =   2790
      TabIndex        =   8
      Top             =   780
      Width           =   870
   End
   Begin VB.Label Label1 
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
      Left            =   885
      TabIndex        =   7
      Top             =   780
      Width           =   1515
   End
   Begin VB.Image Image1 
      Height          =   4635
      Left            =   0
      Picture         =   "frmformpag.frx":346B
      Stretch         =   -1  'True
      Top             =   0
      Width           =   6255
   End
End
Attribute VB_Name = "frmformpag"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbtitulos As New ADODB.Recordset
Dim tbrecibo As New ADODB.Recordset
Dim i As Integer
Dim wcodmov As Double

Private Sub cmbformpag_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then cmbparcela.SetFocus
End Sub

Private Sub cmbparcela_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskmulta.SetFocus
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
   frmcadsocio.mskcodsocio.PromptInclude = False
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
   tbtitulos.Open "select inserimenstitu('" & frmcadsocio.mskcodsocio & "', " _
               & "1, '" & Format(Date, "yyyy/mm/dd") & "', '" & Format(mskdtcad, "yyyy/mm/dd") & "', " _
               & "'1111/11/11', '" & Replace(CDbl(mskvsd1), ",", ".") & "', '" & wcodmov & "', " _
               & "'" & wformpag & "', 0, '" & Replace(CDbl(mskmulta), ",", ".") & "', " _
               & "'', 0, 0)", BancoSQL
   frmcadsocio.mskcodsocio.PromptInclude = True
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
      frmcadsocio.mskcodsocio.PromptInclude = False
      fechatitulos
      tbtitulos.Open "select inserimenstitu('" & frmcadsocio.mskcodsocio & "', " _
                  & "'" & flexparc.TextMatrix(i, 1) & "', '" & Format(Date, "yyyy/mm/dd") & "', '" & Format(flexparc.TextMatrix(i, 0), "yyyy/mm/dd") & "', " _
                  & "'1111/11/11', '" & Replace(CDbl(mskvsd1), ",", ".") & "', '" & wcodmov & "', " _
                  & "'" & wformpag & "', 0, '" & Replace(CDbl(mskmulta), ",", ".") & "', " _
                  & "'', 0, 0)", BancoSQL
      frmcadsocio.mskcodsocio.PromptInclude = True
   Next
   flexparc.Rows = flexparc.Rows - i
   flexparc.Visible = False
   cmdcad.Enabled = False
End Sub

Private Sub cmdfim_Click()
   Unload Me
End Sub

Private Sub flexparc_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyEscape Then
      flexparc.Visible = False
      cmdcad.Enabled = True
   End If
End Sub

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "FORMA DE PAGAMENTO"
End Sub

Private Sub mskdtcad_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskdtcad = Format(mskdtcad, "dd/mm/yyyy")
      mskvsd1.SetFocus
   End If
End Sub

Private Sub mskmulta_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskdtcad.SetFocus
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
         cmdcad.Enabled = True
      End If
   End If
End Sub

Private Sub fecharecibo()
   On Error GoTo sai
   tbrecibo.Close
sai:
End Sub

Private Sub fechatitulos()
   On Error GoTo sai
   tbtitulos.Close
sai:
End Sub
