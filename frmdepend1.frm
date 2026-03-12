VERSION 5.00
Object = "{0C8DE9F2-EAFC-44DF-A13F-B5A9B36ED780}#2.0#0"; "lvButton.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmdepend1 
   ClientHeight    =   5865
   ClientLeft      =   2115
   ClientTop       =   2520
   ClientWidth     =   7890
   LinkTopic       =   "Form1"
   ScaleHeight     =   5865
   ScaleWidth      =   7890
   Begin MSDataGridLib.DataGrid dbgriddep 
      Height          =   3135
      Left            =   975
      TabIndex        =   7
      Top             =   2130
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
   Begin VB.ComboBox cmbsexo 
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
      ItemData        =   "frmdepend1.frx":0000
      Left            =   1110
      List            =   "frmdepend1.frx":000A
      TabIndex        =   4
      Top             =   2355
      Width           =   1485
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
      Left            =   2235
      MaxLength       =   40
      TabIndex        =   1
      Top             =   1155
      Width           =   4290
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
      Left            =   2220
      MaxLength       =   30
      TabIndex        =   3
      Top             =   1755
      Width           =   4305
   End
   Begin VB.ComboBox cmbdep 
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
      ItemData        =   "frmdepend1.frx":0023
      Left            =   2850
      List            =   "frmdepend1.frx":002D
      TabIndex        =   5
      Top             =   2355
      Width           =   1635
   End
   Begin MSMask.MaskEdBox mskcodsocio 
      Height          =   300
      Left            =   1110
      TabIndex        =   0
      Top             =   1155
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
   Begin MSMask.MaskEdBox mskdep 
      Height          =   300
      Left            =   1110
      TabIndex        =   2
      Top             =   1755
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
   Begin MSMask.MaskEdBox mskdtnasc 
      Height          =   300
      Left            =   4755
      TabIndex        =   6
      Top             =   2355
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
   Begin lvButton.lvButtons_H cmdlimpa 
      Height          =   675
      Left            =   5550
      TabIndex        =   8
      Top             =   4440
      Width           =   1065
      _ExtentX        =   1879
      _ExtentY        =   1191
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
      Image           =   "frmdepend1.frx":0042
      ImgSize         =   24
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdfim 
      Height          =   675
      Left            =   4440
      TabIndex        =   9
      Top             =   4440
      Width           =   1065
      _ExtentX        =   1879
      _ExtentY        =   1191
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
      Image           =   "frmdepend1.frx":3094
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdexc 
      Height          =   675
      Left            =   3330
      TabIndex        =   10
      Top             =   4440
      Width           =   1065
      _ExtentX        =   1879
      _ExtentY        =   1191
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
      Image           =   "frmdepend1.frx":33E6
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdalt 
      Height          =   675
      Left            =   2220
      TabIndex        =   11
      Top             =   4440
      Width           =   1065
      _ExtentX        =   1879
      _ExtentY        =   1191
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
      Image           =   "frmdepend1.frx":6438
      ImgSize         =   24
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin lvButton.lvButtons_H cmdcad 
      Height          =   675
      Left            =   1110
      TabIndex        =   12
      Top             =   4440
      Width           =   1065
      _ExtentX        =   1879
      _ExtentY        =   1191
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
      Image           =   "frmdepend1.frx":948A
      Enabled         =   0   'False
      cBack           =   16777215
   End
   Begin VB.Image Image2 
      BorderStyle     =   1  'Fixed Single
      Height          =   1380
      Left            =   5340
      Picture         =   "frmdepend1.frx":C4DC
      Stretch         =   -1  'True
      Top             =   2910
      Width           =   1215
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Sexo"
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
      Left            =   1110
      TabIndex        =   19
      Top             =   2145
      Width           =   435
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
      Left            =   2235
      TabIndex        =   18
      Top             =   945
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
      Left            =   1110
      TabIndex        =   17
      Top             =   945
      Width           =   855
   End
   Begin VB.Label Label4 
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
      Left            =   1110
      TabIndex        =   16
      Top             =   1545
      Width           =   720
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
      Left            =   2220
      TabIndex        =   15
      Top             =   1545
      Width           =   495
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo dependente"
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
      TabIndex        =   14
      Top             =   2145
      Width           =   1455
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data nascimento"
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
      Left            =   4755
      TabIndex        =   13
      Top             =   2145
      Width           =   1440
   End
   Begin VB.Image Image1 
      Height          =   5865
      Left            =   0
      Picture         =   "frmdepend1.frx":D9BA
      Stretch         =   -1  'True
      Top             =   0
      Width           =   7890
   End
End
Attribute VB_Name = "frmdepend1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbsocio As New ADODB.Recordset
Dim tbdepend As New ADODB.Recordset
Dim pesquisa As Boolean

Private Sub cmbdep_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskdtnasc.SetFocus
End Sub

Private Sub cmbsexo_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then cmbdep.SetFocus
End Sub

Private Sub cmdalt_Click()
   Dim wsexo, wtipodep, wdtnasc
   If cmbsexo = "Masculino" Then
      wsexo = "M"
   ElseIf cmbsexo = "Feminino" Then
      wsexo = "F"
   End If
   If cmbdep = "Cônjuge" Then
      wtipodep = "C"
   ElseIf cmbdep = "Outros" Then
      wtipodep = "O"
   End If
   If mskdtnasc = "  /  /    " Then
      wdtnasc = "11/11/1111"
   Else
      wdtnasc = mskdtnasc
   End If
   fechadepend
   tbdepend.Open "select alteradep ('" & mskcodsocio & "', '" & mskdep & "', " _
               & "'" & txtnomedep & "', '" & wsexo & "', '" & wtipodep & "', " _
               & "'" & Format(wdtnasc, "yyyy/mm/dd") & "')", BancoSQL
   limpacampos
End Sub

Private Sub cmdcad_Click()
   Dim wsexo, wtipodep, wdtnasc
   If cmbsexo = "Masculino" Then
      wsexo = "M"
   ElseIf cmbsexo = "Feminino" Then
      wsexo = "F"
   End If
   If cmbdep = "Cônjuge" Then
      wtipodep = "C"
   ElseIf cmbdep = "Outros" Then
      wtipodep = "O"
   End If
   If mskdtnasc = "  /  /    " Then
      wdtnasc = "11/11/1111"
   Else
      wdtnasc = mskdtnasc
   End If
   fechadepend
   tbdepend.Open "select inseridep ('" & mskcodsocio & "', '" & mskdep & "', " _
               & "'" & txtnomedep & "', '" & wsexo & "', '" & wtipodep & "', " _
               & "'" & Format(wdtnasc, "yyyy/mm/dd") & "')", BancoSQL
   limpacampos
End Sub

Private Sub cmdexc_Click()
   If MsgBox("Exclui o registro agora", vbQuestion + vbYesNo, "Atenção") = vbYes Then
      BancoSQL.Execute "delete from depend where codsoc = " & mskcodsocio & " and seqdep = " & mskdep & ""
      limpacampos
   End If
End Sub

Private Sub cmdfim_Click()
   Unload Me
End Sub

Private Sub cmdlimpa_Click()
   limpacampos
End Sub

Private Sub dbgriddep_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If Not tbdepend.EOF Then
         With tbdepend
            If pesquisa = True Then
               fechasocio
               tbsocio.Open "select * from pesqsoccod ('" & tbdepend!codsoc & "')", BancoSQL
               If Not tbsocio.EOF Then
                  mskcodsocio.PromptInclude = False
                  If Not IsNull(tbsocio!codsoc) Then mskcodsocio = Trim(tbsocio!codsoc)
                  mskcodsocio.PromptInclude = True
                  If Not IsNull(tbsocio!nome) Then txtnome = Trim(tbsocio!nome)
               End If
            End If
            mskdep.PromptInclude = False
            If Not IsNull(!seqdep) Then mskdep = Trim(!seqdep)
            mskdep.PromptInclude = True
            If Not IsNull(!nome) Then txtnomedep = Trim(!nome)
            If !sexo = "M" Then
               cmbsexo = "Masculino"
            ElseIf !sexo = "F" Then
               cmbsexo = "Feminino"
            End If
            If !tipodep = "C" Then
               cmbdep = "Cônjuge"
            ElseIf !tipodep = "O" Then
               cmbdep = "Outros"
            End If
            mskdtnasc.PromptInclude = False
            If Not IsNull(!dtnasc) And !dtnasc <> "11/11/1111" Then mskdtnasc = Format(!dtnasc, "dd/mm/yyyy")
            mskdtnasc.PromptInclude = True
            On Error GoTo erro1
            Image2.Picture = LoadPicture(Trim(mskcodsocio) + Trim(mskdep) + ".jpg")
            GoTo pula
erro1:
            Image2.Picture = LoadPicture("aguia.jpg")
         End With
      End If
pula:
      dbgriddep.Visible = False
      mskdep.SetFocus
   End If
End Sub

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "CADASTRO DE DEPENDENTES"
   mskcodsocio.PromptInclude = False
   mskcodsocio = frmcadsocio.mskcodsocio
   mskcodsocio.PromptInclude = True
   txtnome = frmcadsocio.txtnome
   mskdep.SetFocus
End Sub

Private Sub Form_Unload(Cancel As Integer)
   frmformpag.Show
End Sub

Private Sub mskcodsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskcodsocio.PromptInclude = False
      If mskcodsocio <> "" Then
         fechasocio
         tbsocio.Open "select * from pesqsoccod ('" & mskcodsocio & "')", BancoSQL
         If Not tbsocio.EOF Then If Not IsNull(tbsocio!nome) Then txtnome = Trim(tbsocio!nome)
         mskdep.SetFocus
      End If
   End If
End Sub

Private Sub mskdep_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If mskdep <> "  " Then
         mskcodsocio.PromptInclude = False
         fechadepend
         tbdepend.Open "select * from pesqdepcodseq ('" & mskcodsocio & "', '" & mskdep & "')", BancoSQL
         If Not tbdepend.EOF Then
            With tbdepend
               If Not IsNull(!nome) Then txtnomedep = Trim(!nome)
               If !sexo = "M" Then
                  cmbsexo = "Masculino"
               ElseIf !sexo = "F" Then
                  cmbsexo = "Feminino"
               End If
               If !tipodep = "C" Then
                  cmbdep = "Cônjuge"
               ElseIf !tipodep = "O" Then
                  cmbdep = "Outros"
               End If
               mskdtnasc.PromptInclude = False
               If Not IsNull(!dtnasc) And !dtnasc <> "11/11/1111" Then mskdtnasc = Format(!dtnasc, "dd/mm/yyyy")
               mskdtnasc.PromptInclude = True
               On Error GoTo erro2
               Image2.Picture = LoadPicture(Trim(mskcodsocio) + Trim(mskdep) + ".jpg")
               GoTo pula
erro2:
               Image2.Picture = LoadPicture("aguia.jpg")
            End With
pula:
            cmdcad.Enabled = False
            cmdalt.Enabled = True
            cmdexc.Enabled = True
         Else
            cmdcad.Enabled = True
            cmdalt.Enabled = False
            cmdexc.Enabled = False
         End If
         txtnomedep.SetFocus
      End If
   End If
End Sub

Private Sub mskdtnasc_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If IsDate(mskdtnasc) Or mskdtnasc = "  /  /    " Then
         mskdtnasc = Format(mskdtnasc, "dd/mm/yyyy")
         If cmdcad.Enabled Then
            cmdcad.SetFocus
         Else
            cmdalt.SetFocus
         End If
      End If
   End If
End Sub

Private Sub txtnomedep_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If mskdep = "  " And mskcodsocio <> " -    " Then
         pesquisa = False
         fechadepend
         tbdepend.Open "select * from pesqdepnomecod ('" & txtnomedep & "', '" & mskcodsocio & "')", BancoSQL
         If Not tbdepend.EOF Then
            Set dbgriddep.DataSource = tbdepend
            dbgriddep.Visible = True
            dbgriddep.SetFocus
         End If
      ElseIf mskdep = "  " And mskcodsocio = " -    " Then
         pesquisa = True
         fechadepend
         tbdepend.Open "select * from pesqdepnome ('" & txtnomedep & "')", BancoSQL
         If Not tbdepend.EOF Then
            Set dbgriddep.DataSource = tbdepend
            dbgriddep.Visible = True
            dbgriddep.SetFocus
         End If
      Else
         cmbsexo.SetFocus
      End If
   End If
End Sub

Private Sub limpacampos()
   mskcodsocio.PromptInclude = True
   mskcodsocio.Mask = " -    "
   mskcodsocio.Mask = "#-####"
   mskdep.PromptInclude = True
   mskdep.Mask = "  "
   mskdep.Mask = "##"
   txtnomedep = ""
   txtnome = ""
   cmbsexo = ""
   cmbdep = ""
   mskdtnasc.Mask = "          "
   mskdtnasc.Mask = "##/##/####"
   Image2.Picture = LoadPicture("aguia.jpg")
   cmdcad.Enabled = False
   cmdalt.Enabled = False
   cmdexc.Enabled = False
   mskcodsocio.SetFocus
End Sub

Private Sub fechadepend()
   On Error GoTo sai
   tbdepend.Close
sai:
End Sub

Private Sub fechasocio()
   On Error GoTo sai
   tbsocio.Close
sai:
End Sub

