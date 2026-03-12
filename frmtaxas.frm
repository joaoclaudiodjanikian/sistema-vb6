VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form frmtaxas 
   ClientHeight    =   5880
   ClientLeft      =   1185
   ClientTop       =   1905
   ClientWidth     =   8400
   LinkTopic       =   "Form1"
   ScaleHeight     =   5880
   ScaleWidth      =   8400
   Begin MSDataGridLib.DataGrid dbgridtaxas 
      Height          =   3375
      Left            =   1245
      TabIndex        =   13
      Top             =   1755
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
      Caption         =   "TABELA DE TAXAS"
      ColumnCount     =   4
      BeginProperty Column00 
         DataField       =   "codtax"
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
      BeginProperty Column02 
         DataField       =   "valor"
         Caption         =   "VALOR"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   1
            Format          =   "###,##0.00"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column03 
         DataField       =   "reserv"
         Caption         =   "RESERVA"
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
         BeginProperty Column02 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   1995,024
         EndProperty
         BeginProperty Column03 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
         EndProperty
      EndProperty
   End
   Begin VB.TextBox txtvalor 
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
      Left            =   3990
      MaxLength       =   12
      TabIndex        =   3
      Top             =   2370
      Width           =   2280
   End
   Begin VB.ComboBox cmbreserva 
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
      ItemData        =   "frmtaxas.frx":0000
      Left            =   1380
      List            =   "frmtaxas.frx":000A
      TabIndex        =   2
      Top             =   2370
      Width           =   1935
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
   Begin VB.CommandButton cmdcad 
      Caption         =   "Cadastra"
      Height          =   690
      Left            =   1935
      Picture         =   "frmtaxas.frx":0018
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   4395
      Width           =   735
   End
   Begin VB.CommandButton cmdalt 
      Caption         =   "Altera"
      Height          =   690
      Left            =   2760
      Picture         =   "frmtaxas.frx":045A
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   4395
      Width           =   750
   End
   Begin VB.CommandButton cmdexc 
      Caption         =   "Exclui"
      Height          =   690
      Left            =   3615
      Picture         =   "frmtaxas.frx":089C
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   4395
      Width           =   750
   End
   Begin VB.CommandButton cmdlimpa 
      Caption         =   "Limpa"
      Height          =   690
      Left            =   4470
      Picture         =   "frmtaxas.frx":0CDE
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   4380
      Width           =   750
   End
   Begin VB.CommandButton cmdfim 
      Caption         =   "Menu"
      Height          =   690
      Left            =   5325
      Picture         =   "frmtaxas.frx":1120
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   4380
      Width           =   750
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Valor"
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
      Left            =   3990
      TabIndex        =   12
      Top             =   2160
      Width           =   450
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Reserva"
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
      TabIndex        =   11
      Top             =   2160
      Width           =   720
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
      TabIndex        =   10
      Top             =   1215
      Width           =   870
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
   Begin VB.Image Image1 
      Height          =   5865
      Left            =   0
      Picture         =   "frmtaxas.frx":1562
      Stretch         =   -1  'True
      Top             =   0
      Width           =   8385
   End
End
Attribute VB_Name = "frmtaxas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbtaxas As New ADODB.Recordset

Private Sub cmbreserva_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then txtvalor.SetFocus
End Sub

Private Sub cmdalt_Click()
   Dim wreserv
   If cmbreserva = "Sim" Then
      wreserv = "S"
   ElseIf cmbreserva = "Não" Then
      wreserv = "N"
   End If
   BancoSQL.Execute "update taxas set descr = '" & txtdescricao & "', valor = '" & Replace(CDbl(txtvalor), ",", ".") & "', " _
            & "reserv = '" & wreserv & "' where codtax = '" & txtcodigo & "'"
   limpacampos
End Sub

Private Sub cmdcad_Click()
   Dim wreserv
   If cmbreserva = "Sim" Then
      wreserv = "S"
   ElseIf cmbreserva = "Não" Then
      wreserv = "N"
   End If
   BancoSQL.Execute "insert into taxas (codtax, descr, valor, reserv) values ('" & txtcodigo & "', '" & txtdescricao & "', '" & Replace(CDbl(txtvalor), ",", ".") & "', " _
            & "'" & wreserv & "')"
   limpacampos
End Sub

Private Sub cmdexc_Click()
   If MsgBox("Exclui o registro agora", vbQuestion + vbYesNo, "Atenção") = vbYes Then
      BancoSQL.Execute "delete from taxas where codtax = '" & txtcodigo & "'"
      limpacampos
   End If
End Sub

Private Sub cmdfim_Click()
   Unload Me
End Sub

Private Sub cmdlimpa_Click()
   limpacampos
End Sub

Private Sub dbgridtaxas_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If Not tbtaxas.EOF Then
         With tbtaxas
            If Not IsNull(!codtax) Then txtcodigo = Trim(!codtax)
            If Not IsNull(!Descr) Then txtdescricao = Trim(!Descr)
            If Not IsNull(!Valor) Then txtvalor = Format(!Valor, "###,##0.00")
            If Not IsNull(!reserv) Then
               If !reserv = "S" Then
                  cmbreserva = "Sim"
               Else
                  cmbreserva = "Não"
               End If
            End If
         End With
      End If
      dbgridtaxas.Visible = False
      txtcodigo.SetFocus
   End If
End Sub

Private Sub txtcodigo_GotFocus()
   cmdcad.Enabled = False
   cmdalt.Enabled = False
   cmdexc.Enabled = False
End Sub

Private Sub txtcodigo_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If txtcodigo <> "" Then
         fechataxas
         tbtaxas.Open "select * from pesqtaxacod ('" & txtcodigo & "')", BancoSQL
         If Not tbtaxas.EOF Then
            With tbtaxas
               If Not IsNull(!Descr) Then txtdescricao = Trim(!Descr)
               If Not IsNull(!Valor) Then txtvalor = Format(!Valor, "###,##0.00")
               If Not IsNull(!reserv) Then
                  If !reserv = "S" Then
                     cmbreserva = "Sim"
                  Else
                     cmbreserva = "Não"
                  End If
               End If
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
   txtvalor = ""
   cmbreserva = ""
   txtcodigo.SetFocus
End Sub

Private Sub txtdescricao_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If txtcodigo = "" Then
         fechataxas
         tbtaxas.Open "select * from pesqtaxadesc ('" & txtdescricao & "')", BancoSQL
         If Not tbtaxas.EOF Then
            Set dbgridtaxas.DataSource = tbtaxas
            dbgridtaxas.Visible = True
            dbgridtaxas.SetFocus
         End If
      Else
         txtdescricao = Format(txtdescricao, ">")
         cmbreserva.SetFocus
      End If
   End If
End Sub


Private Sub txtvalor_GotFocus()
   txtvalor = Format(txtvalor, "###,##0.00")
End Sub

Private Sub txtvalor_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      txtvalor = Format(txtvalor, "###,##0.00")
      If cmdcad.Enabled Then
         cmdcad.SetFocus
      Else
         cmdalt.SetFocus
      End If
   End If
End Sub

Private Sub fechataxas()
   On Error GoTo sai
   tbtaxas.Close
sai:
End Sub
