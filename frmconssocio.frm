VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Begin VB.Form frmconssocio 
   Caption         =   "Consulta sócio - Foto"
   ClientHeight    =   5475
   ClientLeft      =   240
   ClientTop       =   1755
   ClientWidth     =   6585
   LinkTopic       =   "Form1"
   ScaleHeight     =   5475
   ScaleWidth      =   6585
   WindowState     =   2  'Maximized
   Begin MSDBGrid.DBGrid dbgridsocio 
      Bindings        =   "frmconssocio.frx":0000
      Height          =   4125
      Left            =   255
      OleObjectBlob   =   "frmconssocio.frx":0014
      TabIndex        =   0
      Top             =   690
      Visible         =   0   'False
      Width           =   7890
   End
   Begin VB.Data Data3 
      Caption         =   "Data3"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   4350
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   6930
      Visible         =   0   'False
      Width           =   1155
   End
   Begin VB.Frame Frame5 
      Caption         =   "Seq. dep"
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
      Height          =   570
      Left            =   6915
      TabIndex        =   9
      Top             =   90
      Width           =   1215
      Begin MSMask.MaskEdBox mskdep 
         Height          =   285
         Left            =   90
         TabIndex        =   10
         Top             =   225
         Width           =   1050
         _ExtentX        =   1852
         _ExtentY        =   503
         _Version        =   393216
         BackColor       =   192
         ForeColor       =   16777215
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   " "
      End
   End
   Begin VB.Data Data2 
      Caption         =   "Data2"
      Connect         =   "Access"
      DatabaseName    =   ""
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   3060
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   ""
      Top             =   6945
      Visible         =   0   'False
      Width           =   1155
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "Country.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   765
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "SOCIO"
      Top             =   4140
      Visible         =   0   'False
      Width           =   1155
   End
   Begin VB.Frame Frame2 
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
      ForeColor       =   &H00C00000&
      Height          =   570
      Left            =   3270
      TabIndex        =   7
      Top             =   75
      Width           =   3585
      Begin VB.TextBox txtnome 
         BackColor       =   &H000000C0&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   285
         Left            =   105
         MaxLength       =   210
         TabIndex        =   8
         Top             =   210
         Width           =   3405
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Cód. Sócio"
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
      Height          =   570
      Left            =   1950
      TabIndex        =   5
      Top             =   75
      Width           =   1215
      Begin MSMask.MaskEdBox mskcodsocio 
         Height          =   285
         Left            =   90
         TabIndex        =   6
         Top             =   225
         Width           =   1050
         _ExtentX        =   1852
         _ExtentY        =   503
         _Version        =   393216
         BackColor       =   192
         ForeColor       =   16777215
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
   End
   Begin VB.Frame Frame3 
      Caption         =   "Cartão do sócio"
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
      Height          =   570
      Left            =   270
      TabIndex        =   3
      Top             =   90
      Width           =   1560
      Begin MSMask.MaskEdBox mskcartsocio 
         Height          =   300
         Left            =   270
         TabIndex        =   4
         Top             =   225
         Width           =   1050
         _ExtentX        =   1852
         _ExtentY        =   529
         _Version        =   393216
         BackColor       =   192
         ForeColor       =   16777215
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
         Mask            =   "#-#####"
         PromptChar      =   " "
      End
   End
   Begin VB.CommandButton cmdfotos1a8 
      Caption         =   "    Fotos     1 a 8"
      Enabled         =   0   'False
      Height          =   540
      Left            =   2250
      TabIndex        =   2
      Top             =   6030
      Width           =   975
   End
   Begin VB.CommandButton cmdfotos9a16 
      Caption         =   "    Fotos      9 a 16"
      Enabled         =   0   'False
      Height          =   540
      Left            =   2250
      TabIndex        =   1
      Top             =   6645
      Width           =   975
   End
   Begin VB.Image imgtitular 
      Height          =   4050
      Left            =   255
      Picture         =   "frmconssocio.frx":0A0F
      Stretch         =   -1  'True
      Top             =   825
      Width           =   2865
   End
   Begin VB.Image imgdep1 
      Height          =   2670
      Left            =   3255
      Picture         =   "frmconssocio.frx":1EED
      Stretch         =   -1  'True
      Top             =   825
      Width           =   2085
   End
   Begin VB.Image imgdep2 
      Height          =   2670
      Left            =   5460
      Picture         =   "frmconssocio.frx":33CB
      Stretch         =   -1  'True
      Top             =   825
      Width           =   2085
   End
   Begin VB.Image imgdep3 
      Height          =   2670
      Left            =   7665
      Picture         =   "frmconssocio.frx":48A9
      Stretch         =   -1  'True
      Top             =   825
      Width           =   2085
   End
   Begin VB.Image imgdep4 
      Height          =   2670
      Left            =   9855
      Picture         =   "frmconssocio.frx":5D87
      Stretch         =   -1  'True
      Top             =   825
      Width           =   2085
   End
   Begin VB.Image imgdep5 
      Height          =   2670
      Left            =   3255
      Picture         =   "frmconssocio.frx":7265
      Stretch         =   -1  'True
      Top             =   4110
      Width           =   2085
   End
   Begin VB.Image imgdep6 
      Height          =   2670
      Left            =   5460
      Picture         =   "frmconssocio.frx":8743
      Stretch         =   -1  'True
      Top             =   4110
      Width           =   2085
   End
   Begin VB.Image imgdep7 
      Height          =   2670
      Left            =   7665
      Picture         =   "frmconssocio.frx":9C21
      Stretch         =   -1  'True
      Top             =   4110
      Width           =   2085
   End
   Begin VB.Image imgdep8 
      Height          =   2670
      Left            =   9855
      Picture         =   "frmconssocio.frx":B0FF
      Stretch         =   -1  'True
      Top             =   4110
      Width           =   2085
   End
   Begin VB.Label lblpend 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   67.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   60
      TabIndex        =   20
      Top             =   7365
      Visible         =   0   'False
      Width           =   11865
   End
   Begin VB.Label lbldep1 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   3240
      TabIndex        =   19
      Top             =   3540
      Width           =   2130
      WordWrap        =   -1  'True
   End
   Begin VB.Label lbldep2 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   5445
      TabIndex        =   18
      Top             =   3525
      Width           =   2130
      WordWrap        =   -1  'True
   End
   Begin VB.Label lbldep3 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   7620
      TabIndex        =   17
      Top             =   3555
      Width           =   2130
      WordWrap        =   -1  'True
   End
   Begin VB.Label lbldep4 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   9825
      TabIndex        =   16
      Top             =   3540
      Width           =   2130
      WordWrap        =   -1  'True
   End
   Begin VB.Label lbldep5 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   3225
      TabIndex        =   15
      Top             =   6810
      Width           =   2130
      WordWrap        =   -1  'True
   End
   Begin VB.Label lbldep6 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   5430
      TabIndex        =   14
      Top             =   6795
      Width           =   2130
      WordWrap        =   -1  'True
   End
   Begin VB.Label lbldep7 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   7605
      TabIndex        =   13
      Top             =   6825
      Width           =   2130
      WordWrap        =   -1  'True
   End
   Begin VB.Label lbldep8 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   9810
      TabIndex        =   12
      Top             =   6810
      Width           =   2130
      WordWrap        =   -1  'True
   End
   Begin VB.Label lbltitular 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   525
      Left            =   255
      TabIndex        =   11
      Top             =   4935
      Width           =   2805
      WordWrap        =   -1  'True
   End
End
Attribute VB_Name = "frmconssocio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbsocios As Recordset
Dim tbmenscarn As Recordset
Dim tbdivida As Recordset
Dim tbmenstit As Recordset
Dim tbmensal As Recordset
Dim tbdepend As Recordset
Dim tbsemcart As Recordset
Dim tbsocinad As Recordset
Dim i As Integer
Dim passou1 As Boolean, passou2 As Boolean, passou3 As Boolean, passou4 As Boolean, passou5 As Boolean, passou6 As Boolean, passou7 As Boolean, wapertou1 As Boolean, wnenhum As Boolean

Private Sub cmdfotos1a8_Click()
   wapertou1 = True
   wnenhum = False
   imgdep1 = LoadPicture("aguia.jpg")
   imgdep2 = LoadPicture("aguia.jpg")
   imgdep3 = LoadPicture("aguia.jpg")
   imgdep4 = LoadPicture("aguia.jpg")
   imgdep5 = LoadPicture("aguia.jpg")
   imgdep6 = LoadPicture("aguia.jpg")
   imgdep7 = LoadPicture("aguia.jpg")
   imgdep8 = LoadPicture("aguia.jpg")
   lbldep1 = ""
   lbldep2 = ""
   lbldep3 = ""
   lbldep4 = ""
   lbldep5 = ""
   lbldep6 = ""
   lbldep7 = ""
   lbldep8 = ""
   mostradep
End Sub

Private Sub cmdfotos9a16_Click()
   wapertou1 = False
   wnenhum = False
   imgdep1 = LoadPicture("aguia.jpg")
   imgdep2 = LoadPicture("aguia.jpg")
   imgdep3 = LoadPicture("aguia.jpg")
   imgdep4 = LoadPicture("aguia.jpg")
   imgdep5 = LoadPicture("aguia.jpg")
   imgdep6 = LoadPicture("aguia.jpg")
   imgdep7 = LoadPicture("aguia.jpg")
   imgdep8 = LoadPicture("aguia.jpg")
   lbldep1 = ""
   lbldep2 = ""
   lbldep3 = ""
   lbldep4 = ""
   lbldep5 = ""
   lbldep6 = ""
   lbldep7 = ""
   lbldep8 = ""
   mostradep
End Sub

Private Sub dbgridsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskcartsocio.PromptInclude = False
      mskcartsocio = tbsocios!codsoc
      mskcartsocio.PromptInclude = True
      dbgridsocio.Visible = False
      verifsocio
   End If
End Sub

Private Sub mskcartsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And mskcartsocio <> " -     " Then
      verifsocio
   ElseIf KeyCode = vbKeyF1 Then
      mskcodsocio.Mask = "      "
      mskcodsocio.Mask = "#-####"
      txtnome = ""
      txtnome.SetFocus
   ElseIf KeyCode = vbKeyEscape Then
      mskcodsocio.Mask = "      "
      mskcodsocio.Mask = "#-####"
      txtnome = ""
      cmdfotos1a8.Enabled = False
      cmdfotos9a16.Enabled = False
      lblpend.Visible = False
      imgtitular.Visible = True
      imgdep1.Visible = True
      imgdep2.Visible = True
      imgdep3.Visible = True
      imgdep4.Visible = True
      imgdep5.Visible = True
      imgdep6.Visible = True
      imgdep7.Visible = True
      imgdep8.Visible = True
      imgtitular = LoadPicture("aguia.jpg")
      imgdep1 = LoadPicture("aguia.jpg")
      imgdep2 = LoadPicture("aguia.jpg")
      imgdep3 = LoadPicture("aguia.jpg")
      imgdep4 = LoadPicture("aguia.jpg")
      imgdep5 = LoadPicture("aguia.jpg")
      imgdep6 = LoadPicture("aguia.jpg")
      imgdep7 = LoadPicture("aguia.jpg")
      imgdep8 = LoadPicture("aguia.jpg")
      lbltitular = ""
      lbldep1 = ""
      lbldep2 = ""
      lbldep3 = ""
      lbldep4 = ""
      lbldep5 = ""
      lbldep6 = ""
      lbldep7 = ""
      lbldep8 = ""
   End If
End Sub

Private Sub txtnome_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If mskcodsocio = " -    " Or mskcodsocio = "" Then
         Set tbsocios = bdcountry.OpenRecordset("select * " _
                           & "from socio " _
                           & "where nome like '*" & txtnome & "*' " _
                           & "order by [nome]")
         If Not tbsocios.EOF Then
            Set Data1.Recordset = tbsocios
            dbgridsocio.Visible = True
            dbgridsocio.SetFocus
         End If
      End If
   End If
End Sub

Private Sub mostratit()
   On Error GoTo errotit
   mskcodsocio.PromptInclude = False
   imgtitular.Picture = LoadPicture(mskcodsocio + ".jpg")
   Exit Sub
errotit:
End Sub

Private Sub mostradep()
   mskcodsocio.PromptInclude = False
   Set tbdepend = bdcountry.OpenRecordset("select * " _
                           & "from depend " _
                           & "where codsoc = " & mskcodsocio & "")
   If Not tbdepend.EOF Then
      tbdepend.MoveLast
      If tbdepend.RecordCount = 1 Then
         imgdep2.Visible = False
         imgdep3.Visible = False
         imgdep4.Visible = False
         imgdep5.Visible = False
         imgdep6.Visible = False
         imgdep7.Visible = False
         imgdep8.Visible = False
      ElseIf tbdepend.RecordCount = 2 Then
         imgdep3.Visible = False
         imgdep4.Visible = False
         imgdep5.Visible = False
         imgdep6.Visible = False
         imgdep7.Visible = False
         imgdep8.Visible = False
      ElseIf tbdepend.RecordCount = 3 Then
         imgdep4.Visible = False
         imgdep5.Visible = False
         imgdep6.Visible = False
         imgdep7.Visible = False
         imgdep8.Visible = False
      ElseIf tbdepend.RecordCount = 4 Then
         imgdep5.Visible = False
         imgdep6.Visible = False
         imgdep7.Visible = False
         imgdep8.Visible = False
      ElseIf tbdepend.RecordCount = 5 Then
         imgdep6.Visible = False
         imgdep7.Visible = False
         imgdep8.Visible = False
      ElseIf tbdepend.RecordCount = 6 Then
         imgdep7.Visible = False
         imgdep8.Visible = False
      ElseIf tbdepend.RecordCount = 7 Then
         imgdep8.Visible = False
      Else
         imgdep1.Visible = True
         imgdep2.Visible = True
         imgdep3.Visible = True
         imgdep4.Visible = True
         imgdep5.Visible = True
         imgdep6.Visible = True
         imgdep7.Visible = True
         imgdep8.Visible = True
      End If
   Else
      imgdep1.Visible = False
      imgdep2.Visible = False
      imgdep3.Visible = False
      imgdep4.Visible = False
      imgdep5.Visible = False
      imgdep6.Visible = False
      imgdep7.Visible = False
      imgdep8.Visible = False
   End If
   Set tbdepend = bdcountry.OpenRecordset("select * " _
                           & "from depend " _
                           & "where codsoc = " & mskcodsocio & " " _
                           & "order by [seqdep]")
   If Not tbdepend.EOF Then
      passou1 = False
      passou2 = False
      passou3 = False
      passou4 = False
      passou5 = False
      passou6 = False
      passou7 = False
      Do
         If wapertou1 = True And wnenhum = False Then
            mostrade1a8
         ElseIf wapertou1 = False And wnenhum = False Then
            mostrade9a16
         Else
            mostrade1a8
         End If
         tbdepend.MoveNext
      Loop Until tbdepend.EOF
   End If
End Sub

Private Sub mostradep1()
   On Error GoTo errodep1
   mskcodsocio.PromptInclude = False
   imgdep1 = LoadPicture(mskcodsocio + Trim(Str(tbdepend!seqdep)) + ".jpg")
   Exit Sub
errodep1:
End Sub

Private Sub mostradep2()
   On Error GoTo errodep2
   mskcodsocio.PromptInclude = False
   imgdep2 = LoadPicture(mskcodsocio + Trim(Str(tbdepend!seqdep)) + ".jpg")
   Exit Sub
errodep2:
End Sub
Private Sub mostradep3()
   On Error GoTo errodep3
   mskcodsocio.PromptInclude = False
   imgdep3 = LoadPicture(mskcodsocio + Trim(Str(tbdepend!seqdep)) + ".jpg")
   Exit Sub
errodep3:
End Sub
Private Sub mostradep4()
   On Error GoTo errodep4
   mskcodsocio.PromptInclude = False
   imgdep4 = LoadPicture(mskcodsocio + Trim(Str(tbdepend!seqdep)) + ".jpg")
   Exit Sub
errodep4:
End Sub
Private Sub mostradep5()
   On Error GoTo errodep5
   mskcodsocio.PromptInclude = False
   imgdep5 = LoadPicture(mskcodsocio + Trim(Str(tbdepend!seqdep)) + ".jpg")
   Exit Sub
errodep5:
End Sub
Private Sub mostradep6()
   On Error GoTo errodep6
   mskcodsocio.PromptInclude = False
   imgdep6 = LoadPicture(mskcodsocio + Trim(Str(tbdepend!seqdep)) + ".jpg")
   Exit Sub
errodep6:
End Sub
Private Sub mostradep7()
   On Error GoTo errodep7
   mskcodsocio.PromptInclude = False
   imgdep7 = LoadPicture(mskcodsocio + Trim(Str(tbdepend!seqdep)) + ".jpg")
   Exit Sub
errodep7:
End Sub
Private Sub mostradep8()
   On Error GoTo errodep8
   mskcodsocio.PromptInclude = False
   imgdep8 = LoadPicture(mskcodsocio + Trim(Str(tbdepend!seqdep)) + ".jpg")
   Exit Sub
errodep8:
End Sub

Private Sub verificasocio()
   mskcodsocio.PromptInclude = False
   mskcodsocio = tbsocios!codsoc
   If Not IsNull(tbsocios!nome) Then txtnome = tbsocios!nome
   Set tbmenscarn = bdcountry.OpenRecordset("select * " _
                           & "from menscarn " _
                           & "where codsoc = " & mskcodsocio & " and " _
                           & "isnull(dtpgto) and " _
                           & "format(dtvcto, 'yyyymm') < " & Format(Date, "yyyymm") & "")
   Set tbdivida = bdcountry.OpenRecordset("select * " _
                           & "from divida " _
                           & "where codsoc = " & mskcodsocio & " and " _
                           & "isnull(dtpgto) and " _
                           & "format(dtvcto, 'yyyymm') < " & Format(Date, "yyyymm") & "")
   Set tbmenstit = bdcountry.OpenRecordset("select * " _
                           & "from menstitu " _
                           & "where codsoc = " & mskcodsocio & " and " _
                           & "isnull(dtpgto) and " _
                           & "format(dtvenc, 'yyyymm') < " & Format(Date, "yyyymm") & "")
   If Not tbmenscarn.EOF Or Not tbdivida.EOF Or Not tbmenstit.EOF Then
      If Not tbmenscarn.EOF Then
         tbmenscarn.MoveLast
         If tbmenscarn.RecordCount > 1 Then
            lblpend.Visible = True
            lblpend.BackColor = &H0&
            mostratit
            lbltitular = tbsocios!nome
            Exit Sub
         Else
            lblpend.Visible = True
            lblpend.BackColor = &HFF&
         End If
      End If
      If Not tbdivida.EOF Then
         tbdivida.MoveLast
         If tbdivida.RecordCount > 1 Then
            lblpend.Visible = True
            lblpend.BackColor = &H0&
            mostratit
            lbltitular = tbsocios!nome
            Exit Sub
         Else
            lblpend.Visible = True
            lblpend.BackColor = &HFF&
         End If
      End If
      If Not tbmenstit.EOF Then
         tbmenstit.MoveLast
         If tbmenstit.RecordCount > 1 Then
            lblpend.Visible = True
            lblpend.BackColor = &H0&
            mostratit
            lbltitular = tbsocios!nome
            Exit Sub
         Else
            lblpend.Visible = True
            lblpend.BackColor = &HFF&
         End If
      End If
   Else
      lblpend.Visible = True
      lblpend.BackColor = &HFFFFFF
   End If
   mostratit
   lbltitular = tbsocios!nome
End Sub

Private Sub verifsocio()
      lblpend.Visible = False
      imgtitular.Visible = True
      imgdep1.Visible = True
      imgdep2.Visible = True
      imgdep3.Visible = True
      imgdep4.Visible = True
      imgdep5.Visible = True
      imgdep6.Visible = True
      imgdep7.Visible = True
      imgdep8.Visible = True
      imgtitular = LoadPicture("aguia.jpg")
      imgdep1 = LoadPicture("aguia.jpg")
      imgdep2 = LoadPicture("aguia.jpg")
      imgdep3 = LoadPicture("aguia.jpg")
      imgdep4 = LoadPicture("aguia.jpg")
      imgdep5 = LoadPicture("aguia.jpg")
      imgdep6 = LoadPicture("aguia.jpg")
      imgdep7 = LoadPicture("aguia.jpg")
      imgdep8 = LoadPicture("aguia.jpg")
      lbltitular = ""
      lbldep1 = ""
      lbldep2 = ""
      lbldep3 = ""
      lbldep4 = ""
      lbldep5 = ""
      lbldep6 = ""
      lbldep7 = ""
      lbldep8 = ""
      txtnome = ""
      If txtnome = "" Then
         mskcartsocio.PromptInclude = False
         Set tbsocios = bdcountry.OpenRecordset("select * " _
                                 & "from socio " _
                                 & "where codsoc = " & mskcartsocio & "")
         mskcartsocio.PromptInclude = True
         If Not tbsocios.EOF Then
            cmdfotos1a8.Enabled = True
            cmdfotos9a16.Enabled = True
            verificasocio
            wnenhum = True
            mostradep
            mskcodsocio.PromptInclude = True
            mskdep = ""
            mskcartsocio.Mask = " -     "
            mskcartsocio.Mask = "#-#####"
         Else
            mskcartsocio.PromptInclude = False
            Set tbdepend = bdcountry.OpenRecordset("Select * " _
                                    & "from depend " _
                                    & "where codsoc = " & Mid(mskcartsocio, 1, 5) & " and " _
                                    & "seqdep = " & Mid(mskcartsocio, 6, 1) & "")
            If Not tbdepend.EOF Then
               Set tbsocios = bdcountry.OpenRecordset("select * " _
                                       & "from socio " _
                                       & "where codsoc = " & Mid(mskcartsocio, 1, 5) & "")
               mskcartsocio.PromptInclude = True
               If Not tbsocios.EOF Then
                  lbltitular = ""
                  lbldep1 = ""
                  lbldep2 = ""
                  lbldep3 = ""
                  lbldep4 = ""
                  lbldep5 = ""
                  lbldep6 = ""
                  lbldep7 = ""
                  lbldep8 = ""
                  verificasocio
                  If tbdepend!seqdep = 1 Then
                     mostradep1
                     lbldep1 = tbdepend!nome
                  ElseIf tbdepend!seqdep = 2 Then
                     mostradep2
                     lbldep2 = tbdepend!nome
                  ElseIf tbdepend!seqdep = 3 Then
                     mostradep3
                     lbldep3 = tbdepend!nome
                  ElseIf tbdepend!seqdep = 4 Then
                     mostradep4
                     lbldep4 = tbdepend!nome
                  ElseIf tbdepend!seqdep = 5 Then
                     mostradep5
                     lbldep5 = tbdepend!nome
                  ElseIf tbdepend!seqdep = 6 Then
                     mostradep6
                     lbldep6 = tbdepend!nome
                  ElseIf tbdepend!seqdep = 7 Then
                     mostradep7
                     lbldep7 = tbdepend!nome
                  ElseIf tbdepend!seqdep = 8 Then
                     mostradep8
                     lbldep8 = tbdepend!nome
                  End If
                  mskcodsocio.PromptInclude = True
                  mskdep = ""
                  mskcartsocio.Mask = " -     "
                  mskcartsocio.Mask = "#-#####"
               End If
            End If
         End If
      End If
End Sub

Private Sub mostrade1a8()
   If tbdepend!seqdep = 1 Then
      passou1 = True
      mostradep1
      lbldep1 = tbdepend!nome
   ElseIf tbdepend!seqdep = 2 Then
      If passou1 = True Then
         passou2 = True
         mostradep2
         lbldep2 = tbdepend!nome
      Else
         passou1 = True
         mostradep1
         lbldep1 = tbdepend!nome
      End If
   ElseIf tbdepend!seqdep = 3 Then
      If passou1 = True And passou2 = True Then
         passou3 = True
         mostradep3
         lbldep3 = tbdepend!nome
      ElseIf passou1 = False Then
         passou1 = True
         mostradep1
         lbldep1 = tbdepend!nome
      ElseIf passou2 = False Then
         passou2 = True
         mostradep2
         lbldep2 = tbdepend!nome
      End If
   ElseIf tbdepend!seqdep = 4 Then
      If passou1 = True And passou2 = True And passou3 = True Then
         passou4 = True
         mostradep4
         lbldep4 = tbdepend!nome
      ElseIf passou1 = False Then
         passou1 = True
         mostradep1
         lbldep1 = tbdepend!nome
      ElseIf passou2 = False Then
         passou2 = True
         mostradep2
         lbldep2 = tbdepend!nome
      ElseIf passou3 = False Then
         passou3 = True
         mostradep3
         lbldep3 = tbdepend!nome
      End If
   ElseIf tbdepend!seqdep = 5 Then
      If passou1 = True And passou2 = True And passou3 = True And passou4 = True Then
         passou5 = True
         mostradep5
         lbldep5 = tbdepend!nome
      ElseIf passou1 = False Then
         passou1 = True
         mostradep1
         lbldep1 = tbdepend!nome
      ElseIf passou2 = False Then
         passou2 = True
         mostradep2
         lbldep2 = tbdepend!nome
      ElseIf passou3 = False Then
         passou3 = True
         mostradep3
         lbldep3 = tbdepend!nome
      ElseIf passou4 = False Then
         passou4 = True
         mostradep4
         lbldep4 = tbdepend!nome
      End If
   ElseIf tbdepend!seqdep = 6 Then
      If passou1 = True And passou2 = True And passou3 = True And passou4 = True And passou5 = True Then
         passou6 = True
         mostradep6
         lbldep6 = tbdepend!nome
      ElseIf passou1 = False Then
         passou1 = True
         mostradep1
         lbldep1 = tbdepend!nome
      ElseIf passou2 = False Then
         passou2 = True
         mostradep2
         lbldep2 = tbdepend!nome
      ElseIf passou3 = False Then
         passou3 = True
         mostradep3
         lbldep3 = tbdepend!nome
      ElseIf passou4 = False Then
         passou4 = True
         mostradep4
         lbldep4 = tbdepend!nome
      ElseIf passou5 = False Then
         passou5 = True
         mostradep5
         lbldep5 = tbdepend!nome
      End If
   ElseIf tbdepend!seqdep = 7 Then
      If passou1 = True And passou2 = True And passou3 = True And passou4 = True And passou5 = True And passou6 = True Then
         passou7 = True
         mostradep7
         lbldep7 = tbdepend!nome
      ElseIf passou1 = False Then
         passou1 = True
         mostradep1
         lbldep1 = tbdepend!nome
      ElseIf passou2 = False Then
         passou2 = True
         mostradep2
         lbldep2 = tbdepend!nome
      ElseIf passou3 = False Then
         passou3 = True
         mostradep3
         lbldep3 = tbdepend!nome
      ElseIf passou4 = False Then
         passou4 = True
         mostradep4
         lbldep4 = tbdepend!nome
      ElseIf passou5 = False Then
         passou5 = True
         mostradep5
         lbldep5 = tbdepend!nome
      ElseIf passou6 = False Then
         passou6 = True
         mostradep6
         lbldep6 = tbdepend!nome
      End If
   ElseIf tbdepend!seqdep = 8 Then
      If passou1 = True And passou2 = True And passou3 = True And passou4 = True And passou5 = True And passou6 = True And passou7 = True Then
         mostradep8
         lbldep8 = tbdepend!nome
      ElseIf passou1 = False Then
         passou1 = True
         mostradep1
         lbldep1 = tbdepend!nome
      ElseIf passou2 = False Then
         passou2 = True
         mostradep2
         lbldep2 = tbdepend!nome
      ElseIf passou3 = False Then
         passou3 = True
         mostradep3
         lbldep3 = tbdepend!nome
      ElseIf passou4 = False Then
         passou4 = True
         mostradep4
         lbldep4 = tbdepend!nome
      ElseIf passou5 = False Then
         passou5 = True
         mostradep5
         lbldep5 = tbdepend!nome
      ElseIf passou6 = False Then
         passou6 = True
         mostradep6
         lbldep6 = tbdepend!nome
      ElseIf passou7 = False Then
         passou7 = True
         mostradep7
         lbldep7 = tbdepend!nome
      End If
   End If
End Sub

Private Sub mostrade9a16()
   If tbdepend!seqdep = 9 Then
      passou1 = True
      mostradep1
      lbldep1 = tbdepend!nome
   ElseIf tbdepend!seqdep = 10 Then
      If passou1 = True Then
         passou2 = True
         mostradep2
         lbldep2 = tbdepend!nome
      Else
         passou1 = True
         mostradep1
         lbldep1 = tbdepend!nome
      End If
   ElseIf tbdepend!seqdep = 11 Then
      If passou1 = True And passou2 = True Then
         passou3 = True
         mostradep3
         lbldep3 = tbdepend!nome
      ElseIf passou1 = False Then
         passou1 = True
         mostradep1
         lbldep1 = tbdepend!nome
      ElseIf passou2 = False Then
         passou2 = True
         mostradep2
         lbldep2 = tbdepend!nome
      End If
   ElseIf tbdepend!seqdep = 12 Then
      If passou1 = True And passou2 = True And passou3 = True Then
         passou4 = True
         mostradep4
         lbldep4 = tbdepend!nome
      ElseIf passou1 = False Then
         passou1 = True
         mostradep1
         lbldep1 = tbdepend!nome
      ElseIf passou2 = False Then
         passou2 = True
         mostradep2
         lbldep2 = tbdepend!nome
      ElseIf passou3 = False Then
         passou3 = True
         mostradep3
         lbldep3 = tbdepend!nome
      End If
   ElseIf tbdepend!seqdep = 13 Then
      If passou1 = True And passou2 = True And passou3 = True And passou4 = True Then
         passou5 = True
         mostradep5
         lbldep5 = tbdepend!nome
      ElseIf passou1 = False Then
         passou1 = True
         mostradep1
         lbldep1 = tbdepend!nome
      ElseIf passou2 = False Then
         passou2 = True
         mostradep2
         lbldep2 = tbdepend!nome
      ElseIf passou3 = False Then
         passou3 = True
         mostradep3
         lbldep3 = tbdepend!nome
      ElseIf passou4 = False Then
         passou4 = True
         mostradep4
         lbldep4 = tbdepend!nome
      End If
   ElseIf tbdepend!seqdep = 14 Then
      If passou1 = True And passou2 = True And passou3 = True And passou4 = True And passou5 = True Then
         passou6 = True
         mostradep6
         lbldep6 = tbdepend!nome
      ElseIf passou1 = False Then
         passou1 = True
         mostradep1
         lbldep1 = tbdepend!nome
      ElseIf passou2 = False Then
         passou2 = True
         mostradep2
         lbldep2 = tbdepend!nome
      ElseIf passou3 = False Then
         passou3 = True
         mostradep3
         lbldep3 = tbdepend!nome
      ElseIf passou4 = False Then
         passou4 = True
         mostradep4
         lbldep4 = tbdepend!nome
      ElseIf passou5 = False Then
         passou5 = True
         mostradep5
         lbldep5 = tbdepend!nome
      End If
   ElseIf tbdepend!seqdep = 15 Then
      If passou1 = True And passou2 = True And passou3 = True And passou4 = True And passou5 = True And passou6 = True Then
         passou7 = True
         mostradep7
         lbldep7 = tbdepend!nome
      ElseIf passou1 = False Then
         passou1 = True
         mostradep1
         lbldep1 = tbdepend!nome
      ElseIf passou2 = False Then
         passou2 = True
         mostradep2
         lbldep2 = tbdepend!nome
      ElseIf passou3 = False Then
         passou3 = True
         mostradep3
         lbldep3 = tbdepend!nome
      ElseIf passou4 = False Then
         passou4 = True
         mostradep4
         lbldep4 = tbdepend!nome
      ElseIf passou5 = False Then
         passou5 = True
         mostradep5
         lbldep5 = tbdepend!nome
      ElseIf passou6 = False Then
         passou6 = True
         mostradep6
         lbldep6 = tbdepend!nome
      End If
   ElseIf tbdepend!seqdep = 16 Then
      If passou1 = True And passou2 = True And passou3 = True And passou4 = True And passou5 = True And passou6 = True And passou7 = True Then
         mostradep8
         lbldep8 = tbdepend!nome
      ElseIf passou1 = False Then
         passou1 = True
         mostradep1
         lbldep1 = tbdepend!nome
      ElseIf passou2 = False Then
         passou2 = True
         mostradep2
         lbldep2 = tbdepend!nome
      ElseIf passou3 = False Then
         passou3 = True
         mostradep3
         lbldep3 = tbdepend!nome
      ElseIf passou4 = False Then
         passou4 = True
         mostradep4
         lbldep4 = tbdepend!nome
      ElseIf passou5 = False Then
         passou5 = True
         mostradep5
         lbldep5 = tbdepend!nome
      ElseIf passou6 = False Then
         passou6 = True
         mostradep6
         lbldep6 = tbdepend!nome
      ElseIf passou7 = False Then
         passou7 = True
         mostradep7
         lbldep7 = tbdepend!nome
      End If
   End If
End Sub
