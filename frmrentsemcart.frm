VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{D2618305-B2BB-11D2-925E-444553540000}#1.5#0"; "ReportX.ocx"
Begin VB.Form frmrentsemcart 
   Caption         =   "Entrada do sócio sem carteirinha."
   ClientHeight    =   6900
   ClientLeft      =   1110
   ClientTop       =   1590
   ClientWidth     =   9585
   LinkTopic       =   "Form1"
   ScaleHeight     =   12.171
   ScaleMode       =   7  'Centimeter
   ScaleWidth      =   16.907
   Begin MSMask.MaskEdBox mskdtini 
      Height          =   360
      Left            =   3855
      TabIndex        =   15
      Top             =   2745
      Width           =   1635
      _ExtentX        =   2884
      _ExtentY        =   635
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
   Begin MSMask.MaskEdBox mskdtfim 
      Height          =   360
      Left            =   3855
      TabIndex        =   16
      Top             =   3615
      Width           =   1635
      _ExtentX        =   2884
      _ExtentY        =   635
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
   Begin ReportX.ReportSection rptdetentsemcart 
      Height          =   300
      Left            =   840
      Top             =   7020
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   529
      Begin ReportX.ReportField ReportField4 
         Height          =   240
         Left            =   1410
         TabIndex        =   0
         Top             =   30
         Width           =   750
         _ExtentX        =   1323
         _ExtentY        =   423
         Campo           =   "coddep"
         Formato         =   "0"
         Caption         =   ""
         TipoCampo       =   5
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField3 
         Height          =   240
         Left            =   8520
         TabIndex        =   1
         Top             =   30
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   423
         Campo           =   "data"
         Formato         =   "dd/mm/yyyy"
         Caption         =   ""
         TipoCampo       =   2
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField2 
         Height          =   240
         Left            =   2190
         TabIndex        =   2
         Top             =   30
         Width           =   6135
         _ExtentX        =   10821
         _ExtentY        =   423
         Campo           =   "nomesoc"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField1 
         Height          =   240
         Left            =   585
         TabIndex        =   3
         Top             =   30
         Width           =   795
         _ExtentX        =   1402
         _ExtentY        =   423
         Campo           =   "codsoc"
         Formato         =   "#-####"
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField5 
         Height          =   240
         Left            =   9990
         TabIndex        =   14
         Top             =   30
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   423
         Campo           =   "horas"
         Formato         =   "hh:mm:ss"
         Caption         =   ""
         TipoCampo       =   2
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
   End
   Begin ReportX.ReportSection rptcabentsemcart 
      Height          =   2025
      Left            =   825
      Top             =   4995
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   3572
      Tipo            =   2
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Hora"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   10410
         TabIndex        =   13
         Top             =   1770
         Width           =   480
      End
      Begin VB.Label lblperiodo 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   6090
         TabIndex        =   12
         Top             =   1095
         Width           =   135
      End
      Begin VB.Line Line1 
         BorderWidth     =   2
         X1              =   0
         X2              =   11900
         Y1              =   1995
         Y2              =   1995
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Relatório de sócio com entrada no clube sem carteirinha"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   0
         TabIndex        =   10
         Top             =   435
         Width           =   11895
      End
      Begin VB.Label lblhora 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   10395
         TabIndex        =   9
         Top             =   1215
         Width           =   120
      End
      Begin VB.Label lbldata 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   675
         TabIndex        =   8
         Top             =   1215
         Width           =   120
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "* * *  L I N S   C O U N T R Y   C L U B  * * *"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   0
         TabIndex        =   7
         Top             =   105
         Width           =   11895
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sócio"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   615
         TabIndex        =   6
         Top             =   1755
         Width           =   600
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Dt entrada"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   8565
         TabIndex        =   5
         Top             =   1755
         Width           =   1200
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Depend."
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   1365
         TabIndex        =   4
         Top             =   1755
         Width           =   840
      End
   End
   Begin ReportX.ReportMain rptentsemcart 
      Height          =   480
      Left            =   210
      TabIndex        =   11
      Top             =   4890
      Visible         =   0   'False
      Width           =   480
      _ExtentX        =   847
      _ExtentY        =   847
      Pagina          =   9
      Divisao         =   1
      Regua           =   -1  'True
      Escala          =   7
      Titulo          =   ""
      UserPapelAtual  =   0   'False
      Registrado      =   0   'False
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data 1"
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
      Left            =   3855
      TabIndex        =   18
      Top             =   2535
      Width           =   585
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data 2"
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
      Left            =   3855
      TabIndex        =   17
      Top             =   3405
      Width           =   585
   End
   Begin VB.Image Image1 
      Height          =   6900
      Left            =   0
      Picture         =   "frmrentsemcart.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   9600
   End
End
Attribute VB_Name = "frmrentsemcart"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbsemcart As New ADODB.Recordset
Dim tbsocios As New ADODB.Recordset
Dim tbdepend As New ADODB.Recordset

Private Sub mskdtfim_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If IsDate(mskdtfim) And CDate(mskdtfim) >= CDate(mskdtini) Then
         fechasemcart
         tbsemcart.Open "select * from pesqsemcart ('" & Format(mskdtini, "yyyymmdd") & "', '" & Format(mskdtfim, "yyyymmdd") & "')", BancoSQL
         If Not tbsemcart.EOF Then
            Set rptentsemcart.Recordset = tbsemcart
            lblhora = Format(Now, "hh:mm:ss")
            lbldata = Format(Now, "dd/mm/yyyy")
            lblperiodo = "Período: " + Format(mskdtini, "dd/mm/yyyy") + " à " + Format(mskdtfim, "dd/mm/yyyy")
            rptentsemcart.Ativar
         End If
      End If
   End If
End Sub

Private Sub mskdtini_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If IsDate(mskdtini) Then mskdtfim.SetFocus
   End If
End Sub

Private Sub rptentsemcart_FormulaCampo(ByVal Campo As String, Valor As Variant)
   Select Case Campo
      Case "nomesoc"
         If tbsemcart!coddep > 0 Then
            fechadepend
            tbdepend.Open "select * from pesqdepcodseq ('" & tbsemcart!codsoc & "', '" & tbsemcart!coddep & "')", BancoSQL
            If Not tbdepend.EOF Then
               Valor = Trim(tbdepend!nome)
            End If
         Else
            fechasocios
            tbsocios.Open "select * from pesqsoccod ('" & tbsemcart!codsoc & "')", BancoSQL
            If Not tbsocios.EOF Then
               Valor = tbsocios!nome
            End If
         End If
   End Select
End Sub

Private Sub fechasemcart()
   On Error GoTo sai
   tbsemcart.Close
sai:
End Sub

Private Sub fechadepend()
   On Error GoTo sai
   tbdepend.Close
sai:
End Sub

Private Sub fechasocios()
   On Error GoTo sai
   tbsocios.Close
sai:
End Sub
