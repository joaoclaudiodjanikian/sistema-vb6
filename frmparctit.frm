VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{00028C01-0000-0000-0000-000000000046}#1.0#0"; "DBGRID32.OCX"
Begin VB.Form frmparctit 
   BorderStyle     =   4  'Fixed ToolWindow
   ClientHeight    =   3915
   ClientLeft      =   240
   ClientTop       =   1545
   ClientWidth     =   6585
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3915
   ScaleWidth      =   6585
   ShowInTaskbar   =   0   'False
   WindowState     =   2  'Maximized
   Begin MSDBGrid.DBGrid dbgridevento 
      Bindings        =   "frmparctit.frx":0000
      Height          =   2640
      Left            =   615
      OleObjectBlob   =   "frmparctit.frx":0014
      TabIndex        =   7
      Top             =   750
      Visible         =   0   'False
      Width           =   6765
   End
   Begin VB.Frame Frame2 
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
      Left            =   2010
      TabIndex        =   19
      Top             =   135
      Width           =   1215
      Begin MSMask.MaskEdBox mskcodsocio 
         Height          =   285
         Left            =   90
         TabIndex        =   1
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
   Begin VB.Frame Frame1 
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
      ForeColor       =   &H00C00000&
      Height          =   570
      Left            =   2100
      TabIndex        =   18
      Top             =   765
      Width           =   1140
      Begin MSMask.MaskEdBox mskmulta 
         Height          =   330
         Left            =   75
         TabIndex        =   4
         Top             =   195
         Width           =   990
         _ExtentX        =   1746
         _ExtentY        =   582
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
         Format          =   "##0.00"
         PromptChar      =   " "
      End
   End
   Begin VB.Data Data1 
      Caption         =   "Data1"
      Connect         =   "Access"
      DatabaseName    =   "country.mdb"
      DefaultCursorType=   0  'DefaultCursor
      DefaultType     =   2  'UseODBC
      Exclusive       =   0   'False
      Height          =   345
      Left            =   240
      Options         =   0
      ReadOnly        =   0   'False
      RecordsetType   =   1  'Dynaset
      RecordSource    =   "SOCIO"
      Top             =   3360
      Visible         =   0   'False
      Width           =   1155
   End
   Begin VB.CommandButton cmdfim 
      Caption         =   "Menu"
      Height          =   690
      Left            =   5025
      Picture         =   "frmparctit.frx":0A0C
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   1545
      Width           =   750
   End
   Begin VB.CommandButton cmdlimpa 
      Caption         =   "Limpa"
      Height          =   690
      Left            =   4170
      Picture         =   "frmparctit.frx":0E4E
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   1545
      Width           =   750
   End
   Begin VB.CommandButton cmdexc 
      Caption         =   "Exclui"
      Enabled         =   0   'False
      Height          =   690
      Left            =   3315
      Picture         =   "frmparctit.frx":1290
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   1560
      Width           =   750
   End
   Begin VB.CommandButton cmdcad 
      Caption         =   "Cadastra"
      Enabled         =   0   'False
      Height          =   690
      Left            =   1635
      Picture         =   "frmparctit.frx":16D2
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   1560
      Width           =   735
   End
   Begin VB.Frame Frame5 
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
      ForeColor       =   &H00C00000&
      Height          =   570
      Left            =   3255
      TabIndex        =   13
      Top             =   135
      Width           =   4125
      Begin VB.TextBox txtsocio 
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
         Left            =   75
         Locked          =   -1  'True
         MaxLength       =   40
         TabIndex        =   2
         Top             =   210
         Width           =   3945
      End
   End
   Begin VB.Frame Frame3 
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
      ForeColor       =   &H00C00000&
      Height          =   570
      Left            =   30
      TabIndex        =   12
      Top             =   765
      Width           =   1635
      Begin VB.ComboBox cmbparc 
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
         Height          =   315
         ItemData        =   "frmparctit.frx":1B14
         Left            =   60
         List            =   "frmparctit.frx":1B3E
         TabIndex        =   3
         Top             =   210
         Width           =   1500
      End
   End
   Begin VB.Frame Frame8 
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
      ForeColor       =   &H00C00000&
      Height          =   585
      Left            =   5835
      TabIndex        =   11
      Top             =   765
      Width           =   1545
      Begin MSMask.MaskEdBox mskvapag 
         Height          =   285
         Left            =   90
         TabIndex        =   6
         Top             =   210
         Width           =   1350
         _ExtentX        =   2381
         _ExtentY        =   503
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
         Format          =   "$#,##0.00;($#,##0.00)"
         PromptChar      =   " "
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "Data 1º vencimento"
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
      Left            =   3570
      TabIndex        =   10
      Top             =   765
      Width           =   1965
      Begin MSMask.MaskEdBox mskdtvcto 
         Height          =   285
         Left            =   75
         TabIndex        =   5
         Top             =   225
         Width           =   1770
         _ExtentX        =   3122
         _ExtentY        =   503
         _Version        =   393216
         BackColor       =   192
         ForeColor       =   16777215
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
   End
   Begin VB.Frame Frame7 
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
      ForeColor       =   &H00C00000&
      Height          =   570
      Left            =   15
      TabIndex        =   9
      Top             =   135
      Width           =   1965
      Begin MSMask.MaskEdBox mskdtemis 
         Height          =   285
         Left            =   75
         TabIndex        =   0
         Top             =   225
         Width           =   1770
         _ExtentX        =   3122
         _ExtentY        =   503
         _Version        =   393216
         BackColor       =   192
         ForeColor       =   16777215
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
   End
   Begin VB.CommandButton cmdalt 
      Caption         =   "Altera"
      Enabled         =   0   'False
      Height          =   690
      Left            =   2460
      Picture         =   "frmparctit.frx":1B69
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   1560
      Width           =   750
   End
   Begin VB.Image Image1 
      Height          =   6915
      Left            =   0
      Picture         =   "frmparctit.frx":1FAB
      Stretch         =   -1  'True
      Top             =   0
      Width           =   9600
   End
End
Attribute VB_Name = "frmparctit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbmenstit As Recordset
Dim tbsocio As Recordset
Dim tbrecibo As Recordset
Dim i  As Integer
Dim wcmcrecb As Double
Dim wdata As Date

Private Sub cmbparc_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskvapag.SetFocus
End Sub

Private Sub cmdalt_Click()
   For i = 1 To val(cmbparc)
      tbmenstit.Edit
      If i = 1 Then
         tbmenstit!dtvenc = mskdtvcto
         wdata = mskdtvcto
      Else
         wdata = Str(Day(CDate(mskdtvcto))) + "/" + Format(wdata + 30, "mm/yyyy")
         tbmenstit!dtvenc = wdata
      End If
      tbmenstit!vlparc = mskvapag
      tbmenstit!pctmult = mskmulta
      tbmenstit.Update
   Next
   limpacampos
End Sub

Private Sub cmdcad_Click()
   Set tbrecibo = bdcountry.OpenRecordset("select * " _
                              & "from recibo")
   If Not tbrecibo.EOF Then
      wcmcrecb = tbrecibo!codmov + 1
   Else
      wcmcrecb = 1
   End If
   For i = 1 To val(cmbparc)
      tbmenstit.AddNew
      If i = 1 Then
         tbmenstit!dtvenc = mskdtvcto
         wdata = mskdtvcto
      Else
         wdata = Str(Day(CDate(mskdtvcto))) + "/" + Format(wdata + 30, "mm/yyyy")
         tbmenstit!dtvenc = wdata
      End If
      tbmenstit!codmov = wcmcrecb
      tbmenstit!dtemis = mskdtemis
      tbmenstit!vlparc = mskvapag
      tbmenstit!codsoc = mskcodsocio
      tbmenstit!pctmult = mskmulta
      tbmenstit.Update
      wcmcrecb = wcmcrecb + 1
   Next
   limpacampos
End Sub

Private Sub cmdexc_Click()
   If MsgBox("Deseja excluir as parcelas", vbQuestion + vbYesNo, "Atenção") = vbYes Then
      bdcountry.Execute "delete * from menstitu " _
                     & "where codmov >= " & tbpatrocinio!cmcrecb & " and " _
                     & "codmov <= " & tbpatrocinio!cmcrecb + val(cmbparc) - 1 & ""
   End If
   limpacampos
End Sub

Private Sub cmdfim_Click()
   Unload Me
End Sub

Private Sub cmdlimpa_Click()
   limpacampos
End Sub

Private Sub dbgridempresa_KeyPress(KeyAscii As Integer)
   If KeyAscii = 27 Then
      KeyAscii = 0
      If Not tbempresas.EOF Then
         txtcodemp = tbempresas!codemp
         If Not IsNull(tbempresas!rsocial) Then txtempresa = tbempresas!rsocial
         dbgridempresa.Visible = False
         txtcodemp.SetFocus
      End If
   End If
End Sub

Private Sub dbgridevento_KeyPress(KeyAscii As Integer)
   If KeyAscii = 27 Then
      KeyAscii = 0
      If Not tbeventos.EOF Then
         txtcodigo = tbeventos!codeven
         If Not IsNull(tbeventos!Descr) Then txtevento = tbeventos!Descr
         dbgridevento.Visible = False
         txtcodigo.SetFocus
      End If
   End If
End Sub

Private Sub mskdtemis_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And IsDate(mskdtemis) Then
      mskdtemis = Format(mskdtemis, "dd/mm/yyyy")
      mskdtvcto.SetFocus
   End If
End Sub

Private Sub mskdtvcto_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And IsDate(mskdtvcto) Then
      mskdtvcto = Format(mskdtvcto, "dd/mm/yyyy")
      If cmdcad.Enabled Then
         cmdcad.SetFocus
      ElseIf cmdalt.Enabled Then
         cmdalt.SetFocus
      End If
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
      Set tbempresas = bdcountry.OpenRecordset("select * " _
                              & "from empresas " _
                              & "where codemp = " & txtcodemp & "")
      If Not tbempresas.EOF Then If Not IsNull(tbempresas!rsocial) Then txtempresa = tbempresas!rsocial
      mskanoref.PromptInclude = False
      If mskanoref <> "" Then
         Set tbpatrocinio = bdcountry.OpenRecordset("select * " _
                                    & "from patrocin " _
                                    & "where anoexerc = " & mskanoref & " and " _
                                    & "codeven = " & txtcodigo & " and " _
                                    & "codemp = " & txtcodemp & "")
         If Not tbpatrocinio.EOF Then
            With tbpatrocinio
               If Not IsNull(!qtparc) Then cmbparc = !qtparc
               cmbparc.Locked = True
               Set tbarqrec = bdcountry.OpenRecordset("select * " _
                                       & "from acrecb " _
                                       & "where codmov = " & !cmcrecb & "")
               If Not tbarqrec.EOF Then
                  If IsNull(tbarqrec!dtpgto) Then
                     mskdtemis.PromptInclude = False
                     If Not IsNull(tbarqrec!dtemis) Then mskdtemis = Format(tbarqrec!dtemis, "dd/mm/yyyy")
                     mskdtemis.PromptInclude = True
                     mskdtvcto.PromptInclude = False
                     If Not IsNull(tbarqrec!dtvcto) Then mskdtvcto = Format(tbarqrec!dtvcto, "dd/mm/yyyy")
                     mskdtvcto.PromptInclude = True
                     mskvapag = tbarqrec!vlrecb
                  Else
                     MsgBox "Não posso autorizar alteração, " + Chr(13) + _
                           "primeira parcela paga", vbCritical, "Atenção"
                  End If
               End If
            End With
            cmdcad.Enabled = False
            cmdalt.Enabled = True
            cmdexc.Enabled = True
         Else
            Set tbarqrec = bdcountry.OpenRecordset("select * " _
                                    & "from acrecb")
            cmdcad.Enabled = True
            cmdalt.Enabled = False
            cmdexc.Enabled = False
         End If
         cmbparc.SetFocus
      End If
   ElseIf KeyCode = vbKeyF1 Then
      Set tbempresas = bdcountry.OpenRecordset("select * " _
                              & "from empresas " _
                              & "order by [rsocial]")
      If Not tbempresas.EOF Then
         Set Data2.Recordset = tbempresas
         dbgridempresa.Visible = True
         dbgridempresa.SetFocus
      End If
   End If
End Sub

Private Sub txtcodigo_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      Set tbeventos = bdcountry.OpenRecordset("select * " _
                              & "from eventos " _
                              & "where codeven = " & txtcodigo & "")
      If Not tbeventos.EOF Then If Not IsNull(tbeventos!Descr) Then txtevento = tbeventos!Descr
      txtcodemp.SetFocus
   ElseIf KeyCode = vbKeyF1 Then
      Set tbeventos = bdcountry.OpenRecordset("select * " _
                              & "from eventos " _
                              & "order by [descr]")
      If Not tbeventos.EOF Then
         Set Data1.Recordset = tbeventos
         dbgridevento.Visible = True
         dbgridevento.SetFocus
      End If
   End If
End Sub

Private Sub limpacampos()
   mskanoref.Mask = "    "
   mskanoref.Mask = "####"
   txtcodigo = ""
   txtevento = ""
   txtcodemp = ""
   txtempresa = ""
   cmbparc = ""
   mskvapag.Mask = "            "
   mskvapag.Mask = ""
   mskvapag.MaxLength = 7
   mskdtemis.Mask = "  /  /    "
   mskdtemis.Mask = "##/##/####"
   mskdtvcto.Mask = "  /  /    "
   mskdtvcto.Mask = "##/##/####"
   cmdcad.Enabled = False
   cmdalt.Enabled = False
   cmdexc.Enabled = False
   mskanoref.SetFocus
End Sub



