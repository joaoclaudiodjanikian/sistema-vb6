VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{D2618305-B2BB-11D2-925E-444553540000}#1.4#0"; "ReportX.ocx"
Begin VB.Form frmrelcomcob 
   ClientHeight    =   6900
   ClientLeft      =   330
   ClientTop       =   1545
   ClientWidth     =   9600
   LinkTopic       =   "Form1"
   ScaleHeight     =   12.171
   ScaleMode       =   7  'Centimeter
   ScaleWidth      =   16.933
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
      Left            =   3495
      Locked          =   -1  'True
      MaxLength       =   40
      TabIndex        =   1
      Top             =   2970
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
      Left            =   2280
      TabIndex        =   0
      Top             =   2970
      Width           =   1050
   End
   Begin ReportX.ReportSection rptrdpsocpend 
      Height          =   315
      Left            =   9690
      Top             =   3495
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   556
      Tipo            =   7
      Begin ReportX.ReportField rptparc 
         Height          =   240
         Left            =   7980
         TabIndex        =   28
         Top             =   30
         Visible         =   0   'False
         Width           =   2445
         _ExtentX        =   4313
         _ExtentY        =   423
         Campo           =   "totparcela"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField rptvaltot 
         Height          =   240
         Left            =   3765
         TabIndex        =   27
         Top             =   30
         Visible         =   0   'False
         Width           =   1905
         _ExtentX        =   3360
         _ExtentY        =   423
         Campo           =   "valtot"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField rpttotsoc 
         Height          =   240
         Left            =   600
         TabIndex        =   26
         Top             =   30
         Visible         =   0   'False
         Width           =   2355
         _ExtentX        =   4154
         _ExtentY        =   423
         Campo           =   "totsoc"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField22 
         Height          =   240
         Left            =   5730
         TabIndex        =   3
         Top             =   30
         Width           =   1740
         _ExtentX        =   3069
         _ExtentY        =   423
         Campo           =   "wtotal"
         Formato         =   "###,##0.00"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField8 
         Height          =   240
         Left            =   3000
         TabIndex        =   24
         Top             =   30
         Width           =   720
         _ExtentX        =   1270
         _ExtentY        =   423
         Campo           =   "qtotsoc"
         Formato         =   "0"
         Caption         =   ""
         TipoCampo       =   5
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField9 
         Height          =   240
         Left            =   10470
         TabIndex        =   25
         Top             =   30
         Width           =   600
         _ExtentX        =   1058
         _ExtentY        =   423
         Campo           =   "wtotparc"
         Formato         =   "0"
         Caption         =   ""
         TipoCampo       =   5
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
   End
   Begin ReportX.ReportSection rptcabsocpend 
      Height          =   2445
      Left            =   9690
      Top             =   675
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   4313
      Tipo            =   2
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "VALOR COMISSÃO"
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
         Left            =   9135
         TabIndex        =   16
         Top             =   2145
         Width           =   1680
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "COMISSÃO"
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
         Left            =   7635
         TabIndex        =   15
         Top             =   2145
         Width           =   960
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "SÓCIOS"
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
         Left            =   3150
         TabIndex        =   14
         Top             =   2145
         Width           =   720
      End
      Begin VB.Label lblcobrador 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Cobrador: "
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   -30
         TabIndex        =   13
         Top             =   1590
         Width           =   12195
      End
      Begin VB.Line Line3 
         BorderStyle     =   3  'Dot
         X1              =   0
         X2              =   12200
         Y1              =   1935
         Y2              =   1935
      End
      Begin VB.Line Line2 
         BorderStyle     =   3  'Dot
         X1              =   0
         X2              =   12200
         Y1              =   1500
         Y2              =   1500
      End
      Begin VB.Line Line1 
         BorderWidth     =   2
         X1              =   -15
         X2              =   12185
         Y1              =   2415
         Y2              =   2415
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Relatório de comissão liberada - Data ref:"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   0
         TabIndex        =   11
         Top             =   735
         Width           =   12195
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
         Left            =   9840
         TabIndex        =   10
         Top             =   960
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
         TabIndex        =   9
         Top             =   960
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
         Left            =   2235
         TabIndex        =   8
         Top             =   435
         Width           =   7785
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "T/C"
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
         Left            =   645
         TabIndex        =   7
         Top             =   2145
         Width           =   360
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "MESES_COBRADOS"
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
         Left            =   1200
         TabIndex        =   6
         Top             =   2145
         Width           =   1680
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DATA PAGAMENTO"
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
         Left            =   4230
         TabIndex        =   5
         Top             =   2145
         Width           =   1680
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "VALOR PAGO"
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
         Left            =   6225
         TabIndex        =   4
         Top             =   2145
         Width           =   1200
      End
   End
   Begin ReportX.ReportSection rptdetsocpend 
      Height          =   330
      Left            =   9705
      Top             =   3135
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   582
      Begin ReportX.ReportField ReportField6 
         Height          =   240
         Left            =   7635
         TabIndex        =   22
         Top             =   30
         Width           =   1005
         _ExtentX        =   1773
         _ExtentY        =   423
         Campo           =   "perct"
         Formato         =   "##0.00"
         Caption         =   ""
         TipoCampo       =   6
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField5 
         Height          =   240
         Left            =   6135
         TabIndex        =   21
         Top             =   30
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   423
         Campo           =   "vlpgto"
         Formato         =   "#,##0.00"
         Caption         =   ""
         TipoCampo       =   6
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField3 
         Height          =   240
         Left            =   3105
         TabIndex        =   19
         Top             =   30
         Width           =   840
         _ExtentX        =   1482
         _ExtentY        =   423
         Campo           =   "codsoc"
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField2 
         Height          =   240
         Left            =   1200
         TabIndex        =   18
         Top             =   30
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   423
         Campo           =   "dtvcto"
         Formato         =   "dd/mm/yyyy"
         Caption         =   ""
         TipoCampo       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField1 
         Height          =   240
         Left            =   645
         TabIndex        =   17
         Top             =   30
         Width           =   345
         _ExtentX        =   609
         _ExtentY        =   423
         Campo           =   "tipmov"
         Caption         =   ""
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField4 
         Height          =   240
         Left            =   4215
         TabIndex        =   20
         Top             =   30
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   423
         Campo           =   "dtpgto"
         Formato         =   "dd/mm/yyyy"
         Caption         =   ""
         TipoCampo       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField7 
         Height          =   240
         Left            =   9150
         TabIndex        =   23
         Top             =   30
         Width           =   1650
         _ExtentX        =   2910
         _ExtentY        =   423
         Campo           =   "vlcomis"
         Formato         =   "#,##0.00"
         Caption         =   ""
         TipoCampo       =   6
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "%"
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
         Left            =   8685
         TabIndex        =   29
         Top             =   30
         Width           =   120
      End
   End
   Begin ReportX.ReportMain rptrelcomcob 
      Height          =   480
      Left            =   255
      TabIndex        =   12
      Top             =   4905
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
   Begin MSMask.MaskEdBox mskdtref 
      Height          =   300
      Left            =   3855
      TabIndex        =   2
      Top             =   3750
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
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data Referência"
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
      TabIndex        =   32
      Top             =   3540
      Width           =   1410
   End
   Begin VB.Label Label8 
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
      Left            =   3495
      TabIndex        =   31
      Top             =   2760
      Width           =   495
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
      Left            =   2280
      TabIndex        =   30
      Top             =   2760
      Width           =   600
   End
   Begin VB.Image Image1 
      Height          =   6900
      Left            =   0
      Picture         =   "frmrelcomcob.frx":0000
      Stretch         =   -1  'True
      Top             =   -15
      Width           =   9600
   End
End
Attribute VB_Name = "frmrelcomcob"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbarqmov As New ADODB.Recordset
Dim tbcobrador As New ADODB.Recordset
Dim wtotsoc, wtot, wtotparc As Double
Dim wcodsoc As Double

Private Sub mskdtref_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And IsDate(mskdtref) Then
      mskdtref = Format(mskdtref, "dd/mm/yyyy")
      fechaarqmov
      tbarqmov.Open "select * from pesqcomisdtlibcodcob ('" & Format(mskdtref, "yyyy/mm/dd") & "', " _
                      & "'" & txtcodigo & "')", BancoSQL
      If Not tbarqmov.EOF Then
         tbarqmov.MoveFirst
         Set rptrelcomcob.Recordset = tbarqmov
         Label2 = Label2 + " " + Format(mskdtref, "dd/mm/yyyy")
         lbldata = "Data: " + Format(Now, "dd/mm/yyyy")
         lblhora = "Hora: " + Format(Time, "hh:mm:ss")
         lblcobrador = "COBRADOR:" + " " + txtcodigo + " - " + txtnome
         wtotsoc = 0
         wtot = 0
         wtotparc = 0
         wcodsoc = 0
         rptrelcomcob.Ativar
      End If
   End If
End Sub

Private Sub rptrelcomcob_FormulaCampo(ByVal Campo As String, Valor As Variant)
   If Not tbarqmov.EOF Then
      tbarqmov.MoveNext
      If tbarqmov.EOF Then
         Select Case Campo
            Case "totsoc"
               Valor = "Total de sócios ==>"
            Case "qtotsoc"
               Valor = wtotsoc
            Case "valtot"
               Valor = "Valor total ==>"
            Case "wtotal"
               Valor = wtot
            Case "totparcela"
               Valor = "Qtde de parcelas ==>"
            Case "wtotparc"
               Valor = wtotparc
         End Select
      End If
      tbarqmov.MovePrevious
   End If
End Sub

Private Sub rptrelcomcob_ImprimiuRegistro(Cancelar As Boolean)
   If wcodsoc <> tbarqmov!codsoc Then
      wcodsoc = tbarqmov!codsoc
      wtotsoc = wtotsoc + 1
   End If
   wtot = wtot + tbarqmov!vlcomis
   wtotparc = wtotparc + 1
End Sub

Private Sub txtcodigo_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If txtcodigo <> "" Then
         fechacobrador
         tbcobrador.Open "select * from pesqcobradcod ('" & txtcodigo & "')", BancoSQL
         If Not tbcobrador.EOF Then txtnome = Trim(tbcobrador!nome)
         mskdtref.SetFocus
      End If
   End If
End Sub

Private Sub fechaarqmov()
   On Error GoTo sai
   tbarqmov.Close
sai:
End Sub

Private Sub fechacobrador()
   On Error GoTo sai
   tbcobrador.Close
sai:
End Sub
