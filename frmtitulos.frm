VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmtitulos 
   ClientHeight    =   5865
   ClientLeft      =   1155
   ClientTop       =   2520
   ClientWidth     =   8385
   LinkTopic       =   "Form1"
   ScaleHeight     =   5865
   ScaleWidth      =   8385
   Begin MSDataGridLib.DataGrid dbgridtitulos 
      Height          =   3375
      Left            =   1200
      TabIndex        =   2
      Top             =   1785
      Visible         =   0   'False
      Width           =   5955
      _ExtentX        =   10504
      _ExtentY        =   5953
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
      Caption         =   "TABELA DE TITULOS"
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "codtit"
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
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
         EndProperty
         BeginProperty Column01 
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   3899,906
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton cmdfim 
      Caption         =   "Menu"
      Height          =   690
      Left            =   5325
      Picture         =   "frmtitulos.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   4380
      Width           =   750
   End
   Begin VB.CommandButton cmdlimpa 
      Caption         =   "Limpa"
      Height          =   690
      Left            =   4470
      Picture         =   "frmtitulos.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   4380
      Width           =   750
   End
   Begin VB.CommandButton cmdexc 
      Caption         =   "Exclui"
      Height          =   690
      Left            =   3615
      Picture         =   "frmtitulos.frx":0884
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   4395
      Width           =   750
   End
   Begin VB.CommandButton cmdalt 
      Caption         =   "Altera"
      Height          =   690
      Left            =   2760
      Picture         =   "frmtitulos.frx":0CC6
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   4395
      Width           =   750
   End
   Begin VB.CommandButton cmdcad 
      Caption         =   "Cadastra"
      Height          =   690
      Left            =   1935
      Picture         =   "frmtitulos.frx":1108
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   4395
      Width           =   735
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
      Left            =   1380
      MaxLength       =   3
      TabIndex        =   0
      Top             =   1425
      Width           =   1050
   End
   Begin VB.TextBox txtdescricao 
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
      Left            =   3195
      MaxLength       =   30
      TabIndex        =   1
      Top             =   1440
      Width           =   3945
   End
   Begin VB.Label Label13 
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
      Left            =   1365
      TabIndex        =   9
      Top             =   1215
      Width           =   600
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Descrição"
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
      Left            =   3195
      TabIndex        =   8
      Top             =   1215
      Width           =   870
   End
   Begin VB.Image Image1 
      Height          =   5865
      Left            =   0
      Picture         =   "frmtitulos.frx":154A
      Stretch         =   -1  'True
      Top             =   0
      Width           =   8385
   End
End
Attribute VB_Name = "frmtitulos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbtitulo As New ADODB.Recordset

Private Sub cmdalt_Click()
   BancoSQL.Execute "update titulo set descr = '" & txtdescricao & "' where codtit = '" & txtcodigo & "'"
   limpacampos
End Sub

Private Sub cmdcad_Click()
   BancoSQL.Execute "insert into titulo (codtit, descr) values ('" & txtcodigo & "', '" & txtdescricao & "')"
   limpacampos
End Sub

Private Sub cmdexc_Click()
   If MsgBox("Exclui o registro agora", vbQuestion + vbYesNo, "Atenção") = vbYes Then
      BancoSQL.Execute "delete from titulo where codtit = '" & txtcodigo & "'"
      limpacampos
   End If
End Sub

Private Sub cmdfim_Click()
   Unload Me
End Sub

Private Sub cmdlimpa_Click()
   limpacampos
End Sub

Private Sub dbgridtitulos_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If Not tbtitulo.EOF Then
         With tbtitulo
            If Not IsNull(!codtit) Then txtcodigo = Trim(!codtit)
            If Not IsNull(!Descr) Then txtdescricao = Trim(!Descr)
         End With
      End If
      dbgridtitulos.Visible = False
      txtcodigo.SetFocus
   End If
End Sub

Private Sub txtcodigo_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If txtcodigo <> "" Then
         fechatitulo
         tbtitulo.Open "select * from pesqtitulocod ('" & txtcodigo & "')", BancoSQL
         If Not tbtitulo.EOF Then
            With tbtitulo
               If Not IsNull(!Descr) Then txtdescricao = Trim(!Descr)
            End With
            cmdcad.Enabled = False
            cmdalt.Enabled = True
            cmdexc.Enabled = True
         Else
            cmdcad.Enabled = True
            cmdalt.Enabled = False
            cmdexc.Enabled = False
         End If
         txtdescricao.SetFocus
      End If
   ElseIf KeyCode = vbKeyF1 Then
      txtcodigo = ""
      txtdescricao = ""
      txtdescricao.SetFocus
   End If
End Sub

Private Sub limpacampos()
   txtcodigo = ""
   txtdescricao = ""
   txtcodigo.SetFocus
End Sub

Private Sub txtdescricao_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If txtcodigo = "" Then
         fechatitulo
         tbtitulo.Open "select * from pesqtitulodesc ('" & txtdescricao & "')", BancoSQL
         If Not tbtitulo.EOF Then
            Set dbgridtitulos.DataSource = tbtitulo
            dbgridtitulos.Visible = True
            dbgridtitulos.SetFocus
         End If
      Else
         txtdescricao = Format(txtdescricao, ">")
         If cmdcad.Enabled Then
            cmdcad.SetFocus
         Else
            cmdalt.SetFocus
         End If
      End If
   End If
End Sub

Private Sub fechatitulo()
   On Error GoTo sai
   tbtitulo.Close
sai:
End Sub
