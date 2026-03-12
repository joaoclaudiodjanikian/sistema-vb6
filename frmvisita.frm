VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form frmvisita 
   ClientHeight    =   6435
   ClientLeft      =   720
   ClientTop       =   1995
   ClientWidth     =   10410
   LinkTopic       =   "Form1"
   ScaleHeight     =   6435
   ScaleWidth      =   10410
   Begin MSDataGridLib.DataGrid dbgridvisita 
      Height          =   3705
      Left            =   1335
      TabIndex        =   12
      Top             =   1740
      Visible         =   0   'False
      Width           =   7380
      _ExtentX        =   13018
      _ExtentY        =   6535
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
      Caption         =   "TABELA DE VISITANTES"
      ColumnCount     =   3
      BeginProperty Column00 
         DataField       =   "codvis"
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
      BeginProperty Column02 
         DataField       =   "dtcad"
         Caption         =   "DATA"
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
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   5204,977
         EndProperty
         BeginProperty Column02 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dbgridsocio 
      Height          =   3420
      Left            =   1425
      TabIndex        =   13
      Top             =   2280
      Visible         =   0   'False
      Width           =   7290
      _ExtentX        =   12859
      _ExtentY        =   6033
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
         MarqueeStyle    =   2
         AllowFocus      =   0   'False
         AllowRowSizing  =   0   'False
         AllowSizing     =   0   'False
         BeginProperty Column00 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   1395,213
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   5295,118
         EndProperty
      EndProperty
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
      Left            =   4530
      MaxLength       =   30
      TabIndex        =   6
      Top             =   2685
      Width           =   2880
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
      Left            =   3360
      MaxLength       =   2
      TabIndex        =   5
      Top             =   2685
      Width           =   555
   End
   Begin VB.TextBox txtvisita 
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
      Left            =   3225
      MaxLength       =   40
      TabIndex        =   1
      Top             =   1365
      Width           =   3945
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
      Left            =   2790
      Locked          =   -1  'True
      MaxLength       =   40
      TabIndex        =   3
      Top             =   1965
      Width           =   5490
   End
   Begin VB.CommandButton cmdcad 
      Caption         =   "Cadastra"
      Height          =   690
      Left            =   2325
      Picture         =   "frmvisita.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   4275
      Width           =   735
   End
   Begin VB.CommandButton cmdalt 
      Caption         =   "Altera"
      Height          =   690
      Left            =   3150
      Picture         =   "frmvisita.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   4275
      Width           =   750
   End
   Begin VB.CommandButton cmdexc 
      Caption         =   "Exclui"
      Height          =   690
      Left            =   4005
      Picture         =   "frmvisita.frx":0884
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   4275
      Width           =   750
   End
   Begin VB.CommandButton cmdlimpa 
      Caption         =   "Limpa"
      Height          =   690
      Left            =   4860
      Picture         =   "frmvisita.frx":0CC6
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   4260
      Width           =   750
   End
   Begin VB.CommandButton cmdfim 
      Caption         =   "Menu"
      Height          =   690
      Left            =   5715
      Picture         =   "frmvisita.frx":1108
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   4260
      Width           =   750
   End
   Begin MSMask.MaskEdBox mskcodsocio 
      Height          =   300
      Left            =   1560
      TabIndex        =   2
      Top             =   1965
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
   Begin MSMask.MaskEdBox mskvisita 
      Height          =   300
      Left            =   1560
      TabIndex        =   0
      Top             =   1365
      Width           =   1050
      _ExtentX        =   1852
      _ExtentY        =   529
      _Version        =   393216
      Appearance      =   0
      BackColor       =   16382457
      ForeColor       =   10509827
      MaxLength       =   5
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Mask            =   "#####"
      PromptChar      =   " "
   End
   Begin MSMask.MaskEdBox mskdtvisita 
      Height          =   300
      Left            =   1560
      TabIndex        =   4
      Top             =   2685
      Width           =   1350
      _ExtentX        =   2381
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
   Begin VB.Label Label5 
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
      Left            =   4530
      TabIndex        =   20
      Top             =   2475
      Width           =   600
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "U.F."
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
      Left            =   3360
      TabIndex        =   19
      Top             =   2475
      Width           =   375
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data da visita"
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
      Left            =   1560
      TabIndex        =   18
      Top             =   2475
      Width           =   1200
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Visitante"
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
      Left            =   3225
      TabIndex        =   17
      Top             =   1155
      Width           =   750
   End
   Begin VB.Label Label1 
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
      Left            =   1560
      TabIndex        =   16
      Top             =   1155
      Width           =   600
   End
   Begin VB.Label Label12 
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
      Left            =   2790
      TabIndex        =   15
      Top             =   1755
      Width           =   495
   End
   Begin VB.Label Label11 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Sócio"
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
      Left            =   1560
      TabIndex        =   14
      Top             =   1755
      Width           =   495
   End
   Begin VB.Image Image2 
      Height          =   1380
      Left            =   7500
      Stretch         =   -1  'True
      Top             =   4200
      Width           =   1215
   End
   Begin VB.Image Image1 
      Height          =   6420
      Left            =   0
      Picture         =   "frmvisita.frx":154A
      Stretch         =   -1  'True
      Top             =   0
      Width           =   10395
   End
End
Attribute VB_Name = "frmvisita"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbvisita As New ADODB.Recordset
Dim tbsocio As New ADODB.Recordset

Private Sub cmdalt_Click()
   Dim wdtvisita
   mskcodsocio.PromptInclude = False
   If IsDate(mskdtvisita) Then
      wdtvisita = mskdtvisita
   Else
      wdtvisita = "11/11/1111"
   End If
   BancoSQL.Execute "update visita set " _
               & "nome = '" & txtvisita & "', codsoc = '" & mskcodsocio & "', " _
               & "dtcad = '" & Format(wdtvisita, "yyyy/mm/dd") & "', uf = '" & txtuf & "', " _
               & "cidade = '" & txtcidade & "' where codvis = '" & mskvisita & "'"
   mskcodsocio.PromptInclude = True
   limpacampos
End Sub

Private Sub cmdcad_Click()
   Dim wdtvisita
   mskcodsocio.PromptInclude = False
   If IsDate(mskdtvisita) Then
      wdtvisita = mskdtvisita
   Else
      wdtvisita = "11/11/1111"
   End If
   BancoSQL.Execute "insert into visita (codvis, nome, codsoc, dtcad, uf, cidade) " _
               & "values ('" & mskvisita & "', '" & txtvisita & "', '" & mskcodsocio & "', " _
               & "'" & Format(wdtvisita, "yyyy/mm/dd") & "', '" & txtuf & "','" & txtcidade & "')"
   mskcodsocio.PromptInclude = True
   limpacampos
End Sub

Private Sub cmdexc_Click()
   If MsgBox("Exclui o registro agora", vbQuestion + vbYesNo, "Atenção") = vbYes Then
      BancoSQL.Execute "delete from visita where codvis = '" & mskvisita & "'"
      limpacampos
   End If
End Sub

Private Sub cmdfim_Click()
   Unload Me
End Sub

Private Sub cmdlimpa_Click()
   limpacampos
End Sub

Private Sub dbgridvisita_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      dbgridvisita.Visible = False
      mskvisita.SetFocus
   End If
End Sub

Private Sub bdgridsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If Not tbsocio.EOF Then
         With tbsocio
            mskcodsocio.PromptInclude = False
            mskcodsocio = Trim(!codsoc)
            mskcodsocio.PromptInclude = True
            txtnome = Trim(!nome)
         End With
      End If
      dbgridsocio.Visible = False
      mskdtvisita.SetFocus
   End If
End Sub

Private Sub mskcodsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskcodsocio.PromptInclude = False
      If mskcodsocio <> "" Then
         fechasocio
         tbsocio.Open "select * from pesqsoccod ('" & mskcodsocio & "')", BancoSQL
         If Not tbsocio.EOF Then If Not IsNull(tbsocio!nome) Then txtnome = Trim(tbsocio!nome)
      End If
      mskcodsocio.PromptInclude = True
      mskdtvisita.SetFocus
   ElseIf KeyCode = vbKeyF1 Then
      mskcodsocio.Mask = " -    "
      mskcodsocio.Mask = "#-####"
      txtnome = ""
      txtnome.SetFocus
   End If
End Sub

Private Sub mskdtvisita_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskdtvisita = Format(mskdtvisita, "dd/mm/yyyy")
      txtuf.SetFocus
   End If
End Sub

Private Sub mskvisita_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskvisita.PromptInclude = False
      If mskvisita <> "" Then
         fechavisita
         tbvisita.Open "select * from pesqvisitacod ('" & mskvisita & "')", BancoSQL
         If Not tbvisita.EOF Then
            With tbvisita
               If Not IsNull(!nome) Then txtvisita = Trim(!nome)
               mskcodsocio.PromptInclude = False
               mskcodsocio = Trim(!codsoc)
               fechasocio
               tbsocio.Open "select * from pesqsoccod ('" & mskcodsocio & "')", BancoSQL
               mskcodsocio.PromptInclude = True
               If Not tbsocio.EOF Then If Not IsNull(tbsocio!nome) Then txtnome = Trim(tbsocio!nome)
               If Not IsNull(!dtcad) And !dtcad <> "11/11/1111" Then
                  mskdtvisita.PromptInclude = False
                  mskdtvisita = Format(!dtcad, "dd/mm/yyyy")
                  mskdtvisita.PromptInclude = True
               End If
               If Not IsNull(!cidade) Then txtcidade = Trim(!cidade)
               If Not IsNull(!uf) Then txtuf = Trim(!uf)
               On Error GoTo erro1
               Image2.Picture = LoadPicture("c:\visitantes\" + mskvisita + ".jpg")
               GoTo pula
erro1:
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
         txtvisita.SetFocus
      Else
         mskcodsocio.PromptInclude = False
         If mskcodsocio <> "" Then
            fechavisita
            tbvisita.Open "select * from pesqvisitacodsoc ('" & mskcodsocio & "')", BancoSQL
            If Not tbvisita.EOF Then
               Set dbgridvisita.DataSource = tbvisita
               dbgridvisita.Visible = True
               dbgridvisita.SetFocus
            End If
         End If
         mskcodsocio.PromptInclude = True
      End If
   ElseIf KeyCode = vbKeyF5 Then
      fechavisita
      tbvisita.Open "select * from pesqvisitaordcod ()", BancoSQL
      If Not tbvisita.EOF Then
         mskvisita.PromptInclude = False
         mskvisita = tbvisita!codvis + 1
         mskvisita.PromptInclude = True
      Else
         mskvisita = 1
      End If
   End If
End Sub

Private Sub txtcidade_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtcidade = Format(txtcidade, ">")
      If cmdcad.Enabled Then
         cmdcad.SetFocus
      Else
         cmdalt.SetFocus
      End If
   End If
End Sub

Private Sub txtnome_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskcodsocio.PromptInclude = False
      If mskcodsocio = "" Then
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

Private Sub limpacampos()
   mskvisita.Mask = "     "
   mskvisita.Mask = "#####"
   txtvisita = ""
   mskcodsocio.Mask = " -    "
   mskcodsocio.Mask = "#-####"
   txtnome = ""
   mskdtvisita.Mask = "  /  /    "
   mskdtvisita.Mask = "##/##/####"
   txtcidade = ""
   txtuf = ""
   Image2.Picture = LoadPicture("aguia.jpg")
   cmdcad.Enabled = False
   cmdalt.Enabled = False
   cmdexc.Enabled = False
   mskvisita.SetFocus
End Sub

Private Sub txtuf_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtuf = Format(txtuf, ">")
      txtcidade.SetFocus
   End If
End Sub

Private Sub txtvisita_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtvisita = Format(txtvisita, ">")
      mskcodsocio.SetFocus
   End If
End Sub

Private Sub fechasocio()
   On Error GoTo sai
   tbsocio.Close
sai:
End Sub

Private Sub fechavisita()
   On Error GoTo sai
   tbvisita.Close
sai:
End Sub
