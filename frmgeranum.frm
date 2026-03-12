VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmgeranum 
   ClientHeight    =   5190
   ClientLeft      =   1005
   ClientTop       =   2205
   ClientWidth     =   9570
   LinkTopic       =   "Form1"
   ScaleHeight     =   5190
   ScaleWidth      =   9570
   Begin VB.Frame Frame1 
      Caption         =   "Cód. Sócio     Data início"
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
      Height          =   1935
      Left            =   6015
      TabIndex        =   46
      Top             =   465
      Width           =   3405
      Begin VB.Frame Frame3 
         Caption         =   "Boleto"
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
         Height          =   915
         Left            =   330
         TabIndex        =   47
         Top             =   900
         Width           =   2610
         Begin VB.TextBox txtboleto 
            BackColor       =   &H00F9F9F9&
            BorderStyle     =   0  'None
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
            Left            =   75
            MaxLength       =   12
            TabIndex        =   49
            Top             =   210
            Width           =   2445
         End
         Begin VB.TextBox txtboleto1 
            BackColor       =   &H00F9F9F9&
            BorderStyle     =   0  'None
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
            Left            =   75
            MaxLength       =   12
            TabIndex        =   48
            Top             =   555
            Width           =   2445
         End
      End
      Begin MSMask.MaskEdBox mskcodsocio 
         Height          =   300
         Left            =   90
         TabIndex        =   50
         Top             =   225
         Width           =   1095
         _ExtentX        =   1931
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
      Begin MSMask.MaskEdBox mskcodsocio1 
         Height          =   300
         Left            =   90
         TabIndex        =   51
         Top             =   570
         Width           =   1095
         _ExtentX        =   1931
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
      Begin MSMask.MaskEdBox mskdtref 
         Height          =   300
         Left            =   1260
         TabIndex        =   52
         Top             =   225
         Width           =   1635
         _ExtentX        =   2884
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
      Begin MSMask.MaskEdBox mskdtref1 
         Height          =   300
         Left            =   1260
         TabIndex        =   53
         Top             =   570
         Width           =   1635
         _ExtentX        =   2884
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
   End
   Begin VB.CommandButton cmdimp 
      Caption         =   "Boletos"
      Height          =   360
      Left            =   7185
      TabIndex        =   45
      Top             =   15
      Width           =   990
   End
   Begin VB.CommandButton cmdteste 
      Caption         =   "Teste"
      Height          =   390
      Left            =   8265
      TabIndex        =   44
      Top             =   0
      Width           =   990
   End
   Begin VB.Frame Frame2 
      Caption         =   "Configuração para boleto"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C00000&
      Height          =   2625
      Left            =   30
      TabIndex        =   10
      Top             =   2460
      Width           =   9405
      Begin VB.Frame Frame4 
         Caption         =   "Local de pagamento"
         Height          =   690
         Left            =   75
         TabIndex        =   41
         Top             =   285
         Width           =   2370
         Begin VB.ComboBox cmbllocal 
            Height          =   315
            ItemData        =   "frmgeranum.frx":0000
            Left            =   105
            List            =   "frmgeranum.frx":0081
            TabIndex        =   43
            Text            =   "Linhas"
            Top             =   285
            Width           =   1110
         End
         Begin VB.ComboBox cmbclocal 
            Height          =   315
            ItemData        =   "frmgeranum.frx":0104
            Left            =   1260
            List            =   "frmgeranum.frx":0200
            TabIndex        =   42
            Text            =   "Colunas"
            Top             =   285
            Width           =   1035
         End
      End
      Begin VB.Frame Frame5 
         Caption         =   "Data de vencimento"
         Height          =   690
         Left            =   2490
         TabIndex        =   38
         Top             =   285
         Width           =   2370
         Begin VB.ComboBox cmbcvcto 
            Height          =   315
            ItemData        =   "frmgeranum.frx":033B
            Left            =   1260
            List            =   "frmgeranum.frx":0437
            TabIndex        =   40
            Text            =   "Colunas"
            Top             =   285
            Width           =   1035
         End
         Begin VB.ComboBox cmblvcto 
            Height          =   315
            ItemData        =   "frmgeranum.frx":0572
            Left            =   105
            List            =   "frmgeranum.frx":05F3
            TabIndex        =   39
            Text            =   "Linhas"
            Top             =   285
            Width           =   1110
         End
      End
      Begin VB.Frame Frame6 
         Caption         =   "Data do documento"
         Height          =   690
         Left            =   4920
         TabIndex        =   35
         Top             =   285
         Width           =   1905
         Begin VB.ComboBox cmbldtdoc 
            Height          =   315
            ItemData        =   "frmgeranum.frx":0676
            Left            =   105
            List            =   "frmgeranum.frx":06F7
            TabIndex        =   37
            Text            =   "Linhas"
            Top             =   285
            Width           =   795
         End
         Begin VB.ComboBox cmbcdtdoc 
            Height          =   315
            ItemData        =   "frmgeranum.frx":077A
            Left            =   960
            List            =   "frmgeranum.frx":0876
            TabIndex        =   36
            Text            =   "Colunas"
            Top             =   285
            Width           =   840
         End
      End
      Begin VB.Frame Frame7 
         Caption         =   "Espécie documento"
         Height          =   690
         Left            =   6900
         TabIndex        =   32
         Top             =   285
         Width           =   2160
         Begin VB.ComboBox cmbcespdoc 
            Height          =   315
            ItemData        =   "frmgeranum.frx":09B1
            Left            =   1095
            List            =   "frmgeranum.frx":0AAD
            TabIndex        =   34
            Text            =   "Colunas"
            Top             =   285
            Width           =   945
         End
         Begin VB.ComboBox cmblespdoc 
            Height          =   315
            ItemData        =   "frmgeranum.frx":0BE8
            Left            =   105
            List            =   "frmgeranum.frx":0C69
            TabIndex        =   33
            Text            =   "Linhas"
            Top             =   285
            Width           =   915
         End
      End
      Begin VB.Frame Frame8 
         Caption         =   "Valor do documento"
         Height          =   690
         Left            =   75
         TabIndex        =   29
         Top             =   1005
         Width           =   2370
         Begin VB.ComboBox cmbcvaldoc 
            Height          =   315
            ItemData        =   "frmgeranum.frx":0CEC
            Left            =   1260
            List            =   "frmgeranum.frx":0DE8
            TabIndex        =   31
            Text            =   "Colunas"
            Top             =   285
            Width           =   1035
         End
         Begin VB.ComboBox cmblvaldoc 
            Height          =   315
            ItemData        =   "frmgeranum.frx":0F23
            Left            =   105
            List            =   "frmgeranum.frx":0FA4
            TabIndex        =   30
            Text            =   "Linhas"
            Top             =   285
            Width           =   1110
         End
      End
      Begin VB.Frame Frame9 
         Caption         =   "Valor do desconto"
         Height          =   690
         Left            =   2490
         TabIndex        =   26
         Top             =   1005
         Width           =   2370
         Begin VB.ComboBox cmblvaldesc 
            Height          =   315
            ItemData        =   "frmgeranum.frx":1027
            Left            =   105
            List            =   "frmgeranum.frx":10A8
            TabIndex        =   28
            Text            =   "Linhas"
            Top             =   285
            Width           =   1110
         End
         Begin VB.ComboBox cmbcvaldesc 
            Height          =   315
            ItemData        =   "frmgeranum.frx":112B
            Left            =   1260
            List            =   "frmgeranum.frx":1227
            TabIndex        =   27
            Text            =   "Colunas"
            Top             =   285
            Width           =   1035
         End
      End
      Begin VB.Frame Frame10 
         Caption         =   "Até "
         Height          =   690
         Left            =   4875
         TabIndex        =   23
         Top             =   1005
         Width           =   1995
         Begin VB.ComboBox cmbcate 
            Height          =   315
            ItemData        =   "frmgeranum.frx":1362
            Left            =   990
            List            =   "frmgeranum.frx":145E
            TabIndex        =   25
            Text            =   "Colunas"
            Top             =   285
            Width           =   900
         End
         Begin VB.ComboBox cmblate 
            Height          =   315
            ItemData        =   "frmgeranum.frx":1599
            Left            =   45
            List            =   "frmgeranum.frx":161A
            TabIndex        =   24
            Text            =   "Linhas"
            Top             =   285
            Width           =   915
         End
      End
      Begin VB.Frame Frame12 
         Caption         =   "Mensagem"
         Height          =   690
         Left            =   825
         TabIndex        =   20
         Top             =   1770
         Width           =   2370
         Begin VB.ComboBox cmblmens 
            Height          =   315
            ItemData        =   "frmgeranum.frx":169D
            Left            =   105
            List            =   "frmgeranum.frx":171E
            TabIndex        =   22
            Text            =   "Linhas"
            Top             =   285
            Width           =   1110
         End
         Begin VB.ComboBox cmbcmens 
            Height          =   315
            ItemData        =   "frmgeranum.frx":17A1
            Left            =   1260
            List            =   "frmgeranum.frx":189D
            TabIndex        =   21
            Text            =   "Colunas"
            Top             =   285
            Width           =   1035
         End
      End
      Begin VB.Frame Frame13 
         Caption         =   "Outros acréscimos"
         Height          =   690
         Left            =   3435
         TabIndex        =   17
         Top             =   1770
         Width           =   2370
         Begin VB.ComboBox cmbcoutacre 
            Height          =   315
            ItemData        =   "frmgeranum.frx":19D8
            Left            =   1260
            List            =   "frmgeranum.frx":1AD4
            TabIndex        =   19
            Text            =   "Colunas"
            Top             =   285
            Width           =   1035
         End
         Begin VB.ComboBox cmbloutacre 
            Height          =   315
            ItemData        =   "frmgeranum.frx":1C0F
            Left            =   105
            List            =   "frmgeranum.frx":1C90
            TabIndex        =   18
            Text            =   "Linhas"
            Top             =   285
            Width           =   1110
         End
      End
      Begin VB.Frame Frame14 
         Caption         =   "Sacado"
         Height          =   690
         Left            =   5955
         TabIndex        =   14
         Top             =   1770
         Width           =   2370
         Begin VB.ComboBox cmblsacado 
            Height          =   315
            ItemData        =   "frmgeranum.frx":1D13
            Left            =   105
            List            =   "frmgeranum.frx":1D94
            TabIndex        =   16
            Text            =   "Linhas"
            Top             =   285
            Width           =   1110
         End
         Begin VB.ComboBox cmbcsacado 
            Height          =   315
            ItemData        =   "frmgeranum.frx":1E17
            Left            =   1260
            List            =   "frmgeranum.frx":1F13
            TabIndex        =   15
            Text            =   "Colunas"
            Top             =   285
            Width           =   1035
         End
      End
      Begin VB.Frame Frame11 
         Caption         =   "Multa % dia"
         Height          =   690
         Left            =   6900
         TabIndex        =   11
         Top             =   1005
         Width           =   2160
         Begin VB.ComboBox cmbcmulta 
            Height          =   315
            ItemData        =   "frmgeranum.frx":204E
            Left            =   1110
            List            =   "frmgeranum.frx":214A
            TabIndex        =   13
            Text            =   "Colunas"
            Top             =   270
            Width           =   915
         End
         Begin VB.ComboBox cmblmulta 
            Height          =   315
            ItemData        =   "frmgeranum.frx":2285
            Left            =   90
            List            =   "frmgeranum.frx":2306
            TabIndex        =   12
            Text            =   "Linhas"
            Top             =   285
            Width           =   915
         End
      End
   End
   Begin VB.Frame Frame16 
      Height          =   1935
      Left            =   30
      TabIndex        =   1
      Top             =   465
      Width           =   5880
      Begin VB.Frame Frame17 
         Caption         =   "Banco"
         Height          =   615
         Left            =   105
         TabIndex        =   8
         Top             =   240
         Width           =   1125
         Begin VB.TextBox txtcodbanco 
            Height          =   285
            Left            =   75
            MaxLength       =   3
            TabIndex        =   9
            Top             =   240
            Width           =   960
         End
      End
      Begin VB.Frame Frame18 
         Caption         =   "Descrição"
         Height          =   615
         Left            =   1320
         TabIndex        =   6
         Top             =   240
         Width           =   4395
         Begin VB.TextBox txtbanco 
            Height          =   285
            Left            =   75
            Locked          =   -1  'True
            TabIndex        =   7
            Top             =   240
            Width           =   4215
         End
      End
      Begin VB.Frame Frame19 
         Caption         =   "Modo de impressão"
         Height          =   825
         Left            =   1275
         TabIndex        =   4
         Top             =   930
         Width           =   2040
         Begin VB.ComboBox cmbimp 
            Height          =   315
            ItemData        =   "frmgeranum.frx":2389
            Left            =   120
            List            =   "frmgeranum.frx":2393
            TabIndex        =   5
            Text            =   "modo impressão"
            Top             =   330
            Width           =   1830
         End
      End
      Begin VB.Frame Frame15 
         Caption         =   "Tam. página"
         Height          =   825
         Left            =   3420
         TabIndex        =   2
         Top             =   930
         Width           =   1320
         Begin VB.ComboBox cmblsaltar 
            Height          =   315
            ItemData        =   "frmgeranum.frx":239D
            Left            =   105
            List            =   "frmgeranum.frx":241E
            TabIndex        =   3
            Text            =   "Linhas"
            Top             =   285
            Width           =   1110
         End
      End
   End
   Begin VB.CommandButton cmdgravar 
      Caption         =   "Gravar "
      Height          =   360
      Left            =   6090
      TabIndex        =   0
      Top             =   15
      Width           =   990
   End
   Begin MSComDlg.CommonDialog comdial 
      Left            =   0
      Top             =   4785
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Image Image1 
      Height          =   5190
      Left            =   0
      Picture         =   "frmgeranum.frx":24A1
      Stretch         =   -1  'True
      Top             =   0
      Width           =   9570
   End
End
Attribute VB_Name = "frmgeranum"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbsocios As New ADODB.Recordset
Dim tbmenscarn As New ADODB.Recordset
Dim tbmenscarn1 As New ADODB.Recordset
Dim tbdivida As New ADODB.Recordset
Dim tbmascara As New ADODB.Recordset
Dim tbboletos As New ADODB.Recordset
Dim tbbancos As New ADODB.Recordset
Dim tbmensal As New ADODB.Recordset
Dim i, j As Double
Dim wboleto
Dim wsoma, wresto As Double
Dim passou As Boolean
Private Sub cmdgravar_Click()
   Set tbboletos = bdcountry.OpenRecordset("select * " _
                        & "from boletos " _
                        & "where codbco = " & txtcodbanco & "")
   If Not tbboletos.EOF Then
      With tbboletos
         .Edit
         !limp = cmbimp
         !llocal = cmbllocal
         !clocal = cmbclocal
         !lvcto = cmblvcto
         !cvcto = cmbcvcto
         !ldtdoc = cmbldtdoc
         !cdtddoc = cmbcdtdoc
         !cespdoc = cmbcespdoc
         !lespdoc = cmblespdoc
         !lvaldoc = cmblvaldoc
         !cvaldoc = cmbcvaldoc
         !lvaldesc = cmblvaldesc
         !cvaldesc = cmbcvaldesc
         !lvaldesc = cmblvaldesc
         !cvaldesc = cmbcvaldesc
         !cate = cmbcate
         !late = cmblate
         !cmulta = cmbcmulta
         !lmulta = cmblmulta
         !lmens = cmblmens
         !cmens = cmbcmens
         !loutacre = cmbloutacre
         !coutacre = cmbcoutacre
         !loutacre = cmbloutacre
         !lsacado = cmblsacado
         !csacado = cmbcsacado
         !lsaltar = cmblsaltar
         .Update
      End With
   Else
      With tbboletos
         .AddNew
         !codbco = txtcodbanco
         !limp = cmbimp
         !llocal = cmbllocal
         !clocal = cmbclocal
         !lvcto = cmblvcto
         !cvcto = cmbcvcto
         !ldtdoc = cmbldtdoc
         !cdtddoc = cmbcdtdoc
         !cespdoc = cmbcespdoc
         !lespdoc = cmblespdoc
         !lvaldoc = cmblvaldoc
         !cvaldoc = cmbcvaldoc
         !lvaldesc = cmblvaldesc
         !cvaldesc = cmbcvaldesc
         !lvaldesc = cmblvaldesc
         !cvaldesc = cmbcvaldesc
         !cate = cmbcate
         !late = cmblate
         !cmulta = cmbcmulta
         !lmulta = cmblmulta
         !lmens = cmblmens
         !cmens = cmbcmens
         !loutacre = cmbloutacre
         !coutacre = cmbcoutacre
         !loutacre = cmbloutacre
         !lsacado = cmblsacado
         !csacado = cmbcsacado
         !lsaltar = cmblsaltar
         .Update
      End With
   End If
End Sub

Private Sub cmdimp_Click()
   If Not tbmenscarn.EOF Then
      impmenscarn
   End If
   If passou Then
      If Not tbmenscarn1.EOF Then
         impmenscarn1
      End If
   End If
End Sub

Private Sub mskcodsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskdtref.SetFocus
End Sub

Private Sub mskcodsocio1_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskdtref1.SetFocus
End Sub

Private Sub mskdtref_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And IsDate(mskdtref) Then mskcodsocio1.SetFocus
End Sub

Private Sub mskdtref1_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And IsDate(mskdtref1) Then
      mskcodsocio.PromptInclude = False
      mskcodsocio1.PromptInclude = False
      Set tbmenscarn = bdcountry.OpenRecordset("select * " _
                                 & "from menscarn " _
                                 & "where codsoc = " & mskcodsocio & " and " _
                                 & "format(dtvcto, 'yyyymmdd') >= " & Format(mskdtref, "yyyymmdd") & " " _
                                 & "order by [codsoc], [dtvcto]")
      If mskcodsocio <> mskcodsocio1 Then
         Set tbmenscarn1 = bdcountry.OpenRecordset("select * " _
                                    & "from menscarn " _
                                    & "where codsoc > " & mskcodsocio & " and " _
                                    & "codsoc <= " & mskcodsocio1 & " and " _
                                    & "format(dtvcto, 'yyyymmdd') >= " & Format(mskdtref1, "yyyymmdd") & " " _
                                    & "order by [codsoc], [dtvcto]")
         passou = True
      Else
         passou = False
      End If
      txtboleto.SetFocus
   End If
End Sub

Private Sub txtboleto_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      wboleto = txtboleto
      txtboleto1.SetFocus
   End If
End Sub

Private Sub txtboleto1_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then cmdteste.SetFocus
End Sub

Private Sub txtcodbanco_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If txtcodbanco <> "" Then
         Set tbbancos = bdcountry.OpenRecordset("select * " _
                              & "from banco " _
                              & "where codbco = " & txtcodbanco & "")
         If Not tbbancos.EOF Then If Not IsNull(tbbancos!nombco) Then txtbanco = tbbancos!nombco
         Set tbboletos = bdcountry.OpenRecordset("select * " _
                                 & "from boletos " _
                                 & "where codbco = " & txtcodbanco & "")
         If Not tbboletos.EOF Then
            cmbimp = tbboletos!limp
            cmbllocal = tbboletos!llocal
            cmbclocal = tbboletos!clocal
            cmblvcto = tbboletos!lvcto
            cmbcvcto = tbboletos!cvcto
            cmbldtdoc = tbboletos!ldtdoc
            cmbcdtdoc = tbboletos!cdtddoc
            cmbcespdoc = tbboletos!cespdoc
            cmblespdoc = tbboletos!lespdoc
            cmblvaldoc = tbboletos!lvaldoc
            cmbcvaldoc = tbboletos!cvaldoc
            cmblvaldesc = tbboletos!lvaldesc
            cmbcvaldesc = tbboletos!cvaldesc
            cmbcate = tbboletos!cate
            cmblate = tbboletos!late
            cmbcmulta = tbboletos!cmulta
            cmblmulta = tbboletos!lmulta
            cmblmens = tbboletos!lmens
            cmbcmens = tbboletos!cmens
            cmbloutacre = tbboletos!loutacre
            cmbcoutacre = tbboletos!coutacre
            cmblsacado = tbboletos!lsacado
            cmbcsacado = tbboletos!csacado
            cmblsaltar = tbboletos!lsaltar
         End If
      End If
   ElseIf KeyCode = vbKeyF2 Then
      bdcountry.Execute "create table boletos " _
                  & "(codbco double, limp double, llocal double, clocal double, lvcto double, cvcto double, " _
                  & "ldtdoc double, cdtddoc double, cespdoc double, lespdoc double,lvaldoc double, " _
                  & "cvaldoc double, lvaldesc double, cvaldesc double, cate double, late double," _
                  & "cmulta double, lmulta double, lmens double, cmens double, loutacre double, " _
                  & "coutacre double, lsacado double, csacado double, lsaltar double)"
   ElseIf KeyCode = vbKeyF8 Then
      bdcountry.Execute "drop table boletos"
   End If
End Sub

Private Sub impmenscarn()
   If Not tbmenscarn.EOF Then
      tbmenscarn.MoveFirst
      Do
         wsoma = 63 + (val(Mid(Trim(Format(wboleto, "0000000")), 1, 1)) * 2) + (val(Mid(Trim(Format(wboleto, "0000000")), 2, 1)) * 7) + _
                      (val(Mid(Trim(Format(wboleto, "0000000")), 3, 1)) * 6) + (val(Mid(Trim(Format(wboleto, "0000000")), 4, 1)) * 5) + _
                      (val(Mid(Trim(Format(wboleto, "0000000")), 5, 1)) * 4) + (val(Mid(Trim(Format(wboleto, "0000000")), 6, 1)) * 3) + _
                      (val(Mid(Trim(Format(wboleto, "0000000")), 7, 1)) * 2)
         wsoma = wsoma - ((Int(wsoma / 11)) * 11)
         If wsoma > 0 Then
            wresto = 11 - wsoma
         Else
            wresto = 0
         End If
         tbmenscarn.Edit
         tbmenscarn!boleto = val(Str(wboleto) + Str(IIf(wresto = 10, 0, wresto)))
         tbmenscarn.Update
         Set tbdivida = bdcountry.OpenRecordset("select * " _
                                    & "from divida " _
                                    & "where codsoc = " & mskcodsocio & " and " _
                                    & "format(dtvcto, 'yyyymmdd') = " & Format(tbmenscarn!dtvcto, "yyyymmdd") & "")
         If Not tbdivida.EOF Then
            tbdivida.Edit
            tbdivida!boleto = val(Str(wboleto) + Str(IIf(wresto = 10, 0, wresto)))
            tbdivida.Update
         End If
         wboleto = Format(Str(val(wboleto) + 1), "0000000")
         tbmenscarn.MoveNext
      Loop Until tbmenscarn.EOF
   End If
End Sub

Private Sub impmenscarn1()
   If Not tbmenscarn1.EOF Then
      tbmenscarn1.MoveFirst
      Do
         wsoma = 63 + (val(Mid(Trim(Format(wboleto, "0000000")), 1, 1)) * 2) + (val(Mid(Trim(Format(wboleto, "0000000")), 2, 1)) * 7) + _
                      (val(Mid(Trim(Format(wboleto, "0000000")), 3, 1)) * 6) + (val(Mid(Trim(Format(wboleto, "0000000")), 4, 1)) * 5) + _
                      (val(Mid(Trim(Format(wboleto, "0000000")), 5, 1)) * 4) + (val(Mid(Trim(Format(wboleto, "0000000")), 6, 1)) * 3) + _
                      (val(Mid(Trim(Format(wboleto, "0000000")), 7, 1)) * 2)
         wsoma = wsoma - ((Int(wsoma / 11)) * 11)
         If wsoma > 0 Then
            wresto = 11 - wsoma
         Else
            wresto = 0
         End If
         tbmenscarn1.Edit
         tbmenscarn1!boleto = val(Str(wboleto) + Str(IIf(wresto = 10, 0, wresto)))
         tbmenscarn1.Update
         Set tbdivida = bdcountry.OpenRecordset("select * " _
                                    & "from divida " _
                                    & "where codsoc = " & mskcodsocio & " and " _
                                    & "format(dtvcto, 'yyyymmdd') = " & Format(tbmenscarn1!dtvcto, "yyyymmdd") & "")
         If Not tbdivida.EOF Then
            tbdivida.Edit
            tbdivida!boleto = val(Str(wboleto) + Str(IIf(wresto = 10, 0, wresto)))
            tbdivida.Update
         End If
         wboleto = Format(Str(val(wboleto) + 1), "0000000")
         If val(wboleto) > val(txtboleto1) Then Exit Do
         tbmenscarn1.MoveNext
      Loop Until tbmenscarn1.EOF
   End If
End Sub
