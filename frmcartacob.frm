VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{D2618305-B2BB-11D2-925E-444553540000}#1.5#0"; "ReportX.ocx"
Begin VB.Form frmcartacob 
   Caption         =   "Carta de cobrança"
   ClientHeight    =   2085
   ClientLeft      =   4380
   ClientTop       =   4065
   ClientWidth     =   3735
   LinkTopic       =   "Form1"
   ScaleHeight     =   3.678
   ScaleMode       =   7  'Centimeter
   ScaleWidth      =   6.588
   Begin ReportX.ReportSection ReportSection1 
      Height          =   12795
      Left            =   5985
      Top             =   120
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   22569
      Ordem           =   1
      Begin ReportX.ReportField ReportField18 
         Height          =   240
         Left            =   5940
         TabIndex        =   3
         Top             =   5520
         Width           =   960
         _ExtentX        =   1693
         _ExtentY        =   423
         Campo           =   "codsoc"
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
      Begin ReportX.ReportField ReportField17 
         Height          =   240
         Left            =   4050
         TabIndex        =   4
         Top             =   4275
         Width           =   4020
         _ExtentX        =   7091
         _ExtentY        =   423
         Campo           =   "nomesoc"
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
      Begin ReportX.ReportField ReportField16 
         Height          =   240
         Left            =   4050
         TabIndex        =   5
         Top             =   3960
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   423
         Campo           =   "sexo"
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
      Begin ReportX.ReportField ReportField4 
         Height          =   240
         Left            =   8580
         TabIndex        =   6
         Top             =   7620
         Width           =   885
         _ExtentX        =   1561
         _ExtentY        =   423
         Campo           =   "mes1"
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
      Begin ReportX.ReportField ReportField3 
         Height          =   240
         Left            =   10320
         TabIndex        =   7
         Top             =   3060
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   423
         Campo           =   "ano"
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
      Begin ReportX.ReportField ReportField2 
         Height          =   240
         Left            =   8775
         TabIndex        =   8
         Top             =   3060
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   423
         Campo           =   "mes"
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
      Begin ReportX.ReportField ReportField1 
         Height          =   240
         Left            =   8070
         TabIndex        =   9
         Top             =   3060
         Width           =   300
         _ExtentX        =   529
         _ExtentY        =   423
         Campo           =   "dia"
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
      Begin ReportX.ReportField ReportField5 
         Height          =   240
         Left            =   9720
         TabIndex        =   10
         Top             =   7620
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   423
         Campo           =   "mes2"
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
      Begin ReportX.ReportField ReportField6 
         Height          =   240
         Left            =   1215
         TabIndex        =   11
         Top             =   6915
         Width           =   2745
         _ExtentX        =   4842
         _ExtentY        =   423
         Campo           =   "prezado"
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
      Begin ReportX.ReportField ReportField7 
         Height          =   240
         Left            =   3780
         TabIndex        =   31
         Top             =   7620
         Width           =   4755
         _ExtentX        =   8387
         _ExtentY        =   423
         Campo           =   "consta"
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
      Begin ReportX.ReportField ReportField8 
         Height          =   240
         Left            =   9495
         TabIndex        =   32
         Top             =   7620
         Width           =   195
         _ExtentX        =   344
         _ExtentY        =   423
         Campo           =   "e"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   2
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
         Left            =   4050
         TabIndex        =   33
         Top             =   4575
         Width           =   2475
         _ExtentX        =   4366
         _ExtentY        =   423
         Campo           =   "cidadeuf"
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
      Begin ReportX.ReportField ReportField10 
         Height          =   240
         Left            =   6735
         TabIndex        =   34
         Top             =   4575
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   423
         Campo           =   "cep"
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
      Begin ReportX.ReportField ReportField11 
         Height          =   240
         Left            =   4050
         TabIndex        =   35
         Top             =   4875
         Width           =   4020
         _ExtentX        =   7091
         _ExtentY        =   423
         Campo           =   "endereco"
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
      Begin ReportX.ReportField ReportField13 
         Height          =   240
         Left            =   4050
         TabIndex        =   36
         Top             =   5175
         Width           =   4020
         _ExtentX        =   7091
         _ExtentY        =   423
         Campo           =   "bairro"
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
      Begin VB.Label Label26 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Lins Country Club"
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
         Left            =   4710
         TabIndex        =   30
         Top             =   12015
         Width           =   2040
      End
      Begin VB.Label Label25 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DEPARTAMENTO DE COBRANÇA"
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
         Left            =   4260
         TabIndex        =   29
         Top             =   11790
         Width           =   2880
      End
      Begin VB.Label Label24 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Atenciosamente,"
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
         Left            =   4875
         TabIndex        =   28
         Top             =   10320
         Width           =   1800
      End
      Begin VB.Label Label17 
         BackStyle       =   0  'Transparent
         Caption         =   $"frmcartacob.frx":0000
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   1215
         TabIndex        =   27
         Top             =   7875
         Width           =   9570
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "D.D. Associado:"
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
         Left            =   4050
         TabIndex        =   26
         Top             =   5520
         Width           =   1800
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "de"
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
         Left            =   10005
         TabIndex        =   25
         Top             =   3060
         Width           =   240
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "de"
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
         Left            =   8460
         TabIndex        =   24
         Top             =   3060
         Width           =   240
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Lins,"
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
         Left            =   7440
         TabIndex        =   23
         Top             =   3060
         Width           =   600
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "16.400-395  -  LINS-SP"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   165
         Left            =   1095
         TabIndex        =   22
         Top             =   3600
         Width           =   1650
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "CAIXA POSTAL 21 - Fone/Fax: 3533-8033"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   165
         Left            =   660
         TabIndex        =   21
         Top             =   3450
         Width           =   2775
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "RODOVIA MARECHAL RONDON KM 444"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   165
         Left            =   855
         TabIndex        =   20
         Top             =   3300
         Width           =   2250
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "CNPJ 44.530.327/0001-40"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   165
         Left            =   1140
         TabIndex        =   19
         Top             =   3150
         Width           =   1725
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "SECRETARIA E SEDE SOCIAL"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   165
         Left            =   1080
         TabIndex        =   18
         Top             =   3000
         Width           =   1800
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "e-mail:linscountryclub@hotmail.com"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   165
         Left            =   675
         TabIndex        =   17
         Top             =   2850
         Width           =   2550
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "58 ANOS DE LAZER E DIVERSÃO"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   165
         Left            =   975
         TabIndex        =   16
         Top             =   2700
         Width           =   2025
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "LINS COUNTRY CLUB"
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
         Left            =   975
         TabIndex        =   15
         Top             =   2490
         Width           =   2040
      End
      Begin VB.Image Image2 
         Height          =   1890
         Left            =   720
         Picture         =   "frmcartacob.frx":00C8
         Stretch         =   -1  'True
         Top             =   555
         Width           =   2550
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "do Lins Country Club"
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
         Left            =   7020
         TabIndex        =   14
         Top             =   5520
         Width           =   2400
      End
      Begin VB.Label Label18 
         BackStyle       =   0  'Transparent
         Caption         =   "                      Se o  pagamento  já  estiver  sido  efetuado,  por  favor desconsiderar este aviso."
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   1200
         TabIndex        =   13
         Top             =   8580
         Width           =   9570
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label19 
         BackStyle       =   0  'Transparent
         Caption         =   "                      Certos de sua atenção aproveitamos o ensejo  para  exter- narmos as nossas cordiais saudações."
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   480
         Left            =   1200
         TabIndex        =   12
         Top             =   9240
         Width           =   9570
         WordWrap        =   -1  'True
      End
   End
   Begin VB.Frame Frame1 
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
      Height          =   765
      Left            =   915
      TabIndex        =   0
      Top             =   675
      Width           =   1890
      Begin MSMask.MaskEdBox mskdtref 
         Height          =   360
         Left            =   120
         TabIndex        =   1
         Top             =   270
         Width           =   1635
         _ExtentX        =   2884
         _ExtentY        =   635
         _Version        =   393216
         BorderStyle     =   0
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
   Begin ReportX.ReportMain rptnotpend 
      Height          =   480
      Left            =   420
      TabIndex        =   2
      Top             =   4980
      Visible         =   0   'False
      Width           =   480
      _ExtentX        =   847
      _ExtentY        =   847
      Pagina          =   9
      Divisao         =   1
      Regua           =   -1  'True
      Escala          =   7
      Titulo          =   ""
      PaginaReal      =   -1  'True
      Registrado      =   0   'False
   End
   Begin VB.Image Image1 
      Height          =   2070
      Left            =   0
      Picture         =   "frmcartacob.frx":5725
      Stretch         =   -1  'True
      Top             =   0
      Width           =   3735
   End
End
Attribute VB_Name = "frmcartacob"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbmenscarn As New ADODB.Recordset
Dim tbmenscarn1 As New ADODB.Recordset
Dim tbdivida As New ADODB.Recordset
Dim tbdivida1 As New ADODB.Recordset
Dim tbmenstit As New ADODB.Recordset
Dim tbmenstit1 As New ADODB.Recordset
Dim tbsocio As New ADODB.Recordset
Dim tbmensal As New ADODB.Recordset
Dim tbrolsoc As New ADODB.Recordset
Dim tbrol As New ADODB.Recordset
Dim wsoc As Double

Private Sub mskdtref_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And IsDate(mskdtref) Then
      BancoSQL.Execute "create table rolsoc" + Trim(wnome) + _
            "(codsoc numeric, dtvcto1 date, dtvcto2 date, dtvcto3 date, dtvcto4 date, dtvcto5 date, dtvcto6 date, dtvcto7 date, dtvcto8 date, dtvcto9 date, dtvcto10 date, dtvcto11 date, dtvcto12 date, valor12 numeric, tipo1 character(1), tipo2 character(1), tipo3 character(1), tipo4 character(1), tipo5 character(1), tipo6 character(1), tipo7 character(1), tipo8 character(1), tipo9 character(1), tipo10 character(1), tipo11 character(1), tipo12 character(1))"
      BancoSQL.Execute "create table rol" + Trim(wnome) + _
                  "(codsoc numeric, dtvcto date, tipo character(1))"
      fechamenscarn
      tbmenscarn.Open "select * from pesqmenscarndtvcto ('" & Format(CDate(mskdtref) - 30, "yyyymm") + "15" & "')", BancoSQL
      fechadivida
      tbdivida.Open "select * from pesqdivdtvcto ('" & Format(CDate(mskdtref) - 30, "yyyymm") + "15" & "')", BancoSQL
      fechamenstit
      tbmenstit.Open "select * from pesqmenstitdtvcto ('" & Format(CDate(mskdtref) - 30, "yyyymm") + "15" & "')", BancoSQL
      fecharol
      tbrol.Open "select * " _
               & "from rol" + Trim(wnome), BancoSQL
      If Not tbmenscarn.EOF Then
         wsoc = 0
         Do
            If wsoc <> tbmenscarn!codsoc Then
               wsoc = tbmenscarn!codsoc
               If DateDiff("m", tbmenscarn!dtvcto, CDate(mskdtref)) < 3 And _
                  DateDiff("m", tbmenscarn!dtvcto, CDate(mskdtref)) > 0 Then
                  Do While Not tbmenscarn.EOF
                     If wsoc = tbmenscarn!codsoc Then
                        BancoSQL.Execute "insert into rol" + Trim(wnome) _
                        & " (codsoc, dtvcto, tipo) values ('" & tbmenscarn!codsoc & "', " _
                        & "'" & Format(tbmenscarn!dtvcto, "yyyy/mm/dd") & "', 'C')"
                     Else
                        Exit Do
                     End If
                     tbmenscarn.MoveNext
                  Loop
               Else
                  tbmenscarn.MoveNext
               End If
            Else
               tbmenscarn.MoveNext
            End If
         Loop Until tbmenscarn.EOF
      End If
      If Not tbdivida.EOF Then
         wsoc = 0
         Do
            If wsoc <> tbdivida!codsoc Then
               wsoc = tbdivida!codsoc
               If DateDiff("m", tbdivida!dtvcto, CDate(mskdtref)) < 3 And _
                  DateDiff("m", tbdivida!dtvcto, CDate(mskdtref)) > 0 Then
                  Do While Not tbdivida.EOF
                     If wsoc = tbdivida!codsoc Then
                        BancoSQL.Execute "insert into rol" + Trim(wnome) _
                        & " (codsoc, dtvcto, tipo) values ('" & tbdivida!codsoc & "', " _
                        & "'" & Format(tbdivida!dtvcto, "yyyy/mm/dd") & "', 'C')"
                     Else
                        Exit Do
                     End If
                     tbdivida.MoveNext
                  Loop
               Else
                  tbdivida.MoveNext
               End If
            Else
               tbdivida.MoveNext
            End If
         Loop Until tbdivida.EOF
      End If
      If Not tbmenstit.EOF Then
         wsoc = 0
         Do
            If wsoc <> tbmenstit!codsoc Then
               wsoc = tbmenstit!codsoc
               If DateDiff("m", tbmenstit!dtvenc, CDate(mskdtref)) < 3 And _
                  DateDiff("m", tbmenstit!dtvenc, CDate(mskdtref)) > 0 Then
                  Do While Not tbmenstit.EOF
                     If wsoc = tbmenstit!codsoc Then
                        BancoSQL.Execute "insert into rol" + Trim(wnome) _
                        & " (codsoc, dtvcto, tipo) values ('" & tbmenstit!codsoc & "', " _
                        & "'" & Format(tbmenstit!dtvenc, "yyyy/mm/dd") & "', 'T')"
                     Else
                        Exit Do
                     End If
                     tbmenstit.MoveNext
                  Loop
               Else
                  tbmenstit.MoveNext
               End If
            Else
               tbmenstit.MoveNext
            End If
         Loop Until tbmenstit.EOF
      End If
      fecharol
      tbrol.Open "select * " _
            & "from rol" + Trim(wnome) + _
             " order by codsoc, dtvcto", BancoSQL
      If Not tbrol.EOF Then
         Do
            fecharolsoc
            tbrolsoc.Open "select * " _
                     & "from rolsoc" + Trim(wnome) + _
                      " where codsoc = " & tbrol!codsoc & "", BancoSQL
            If tbrolsoc.EOF Then
               BancoSQL.Execute "insert into rolsoc" + Trim(wnome) + _
                               " (codsoc, dtvcto1, tipo1) values ('" & tbrol!codsoc & "', " _
                              & "'" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', '" & tbrol!Tipo & "')"
            Else
               With tbrolsoc
                  If IsNull(!dtvcto2) Then
                     BancoSQL.Execute "update rolsoc" + Trim(wnome) + _
                               " set dtvcto2 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "tipo2 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto3) Then
                     BancoSQL.Execute "update rolsoc" + Trim(wnome) + _
                               " set dtvcto3 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "tipo3 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto4) Then
                     BancoSQL.Execute "update rolsoc" + Trim(wnome) + _
                               " set dtvcto4 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "tipo4 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto5) Then
                     BancoSQL.Execute "update rolsoc" + Trim(wnome) + _
                               " set dtvcto5 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "tipo5 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto6) Then
                     BancoSQL.Execute "update rolsoc" + Trim(wnome) + _
                               " set dtvcto6 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "tipo6 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto7) Then
                     BancoSQL.Execute "update rolsoc" + Trim(wnome) + _
                               " set dtvcto7 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "tipo7 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto8) Then
                     BancoSQL.Execute "update rolsoc" + Trim(wnome) + _
                               " set dtvcto8 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "tipo8 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto9) Then
                     BancoSQL.Execute "update rolsoc" + Trim(wnome) + _
                               " set dtvcto9 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "tipo9 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto10) Then
                     BancoSQL.Execute "update rolsoc" + Trim(wnome) + _
                               " set dtvcto10 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "tipo10 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto11) Then
                     BancoSQL.Execute "update rolsoc" + Trim(wnome) + _
                               " set dtvcto11 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "tipo11 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto12) Then
                     BancoSQL.Execute "update rolsoc" + Trim(wnome) + _
                               " set dtvcto12 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "tipo12 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  End If
               End With
            End If
            tbrol.MoveNext
         Loop Until tbrol.EOF
      End If
      fecharolsoc
      tbrolsoc.Open "select * " _
               & "from rolsoc" + Trim(wnome) + _
                " where to_char(dtvcto1, 'yyyymmdd') <> '" & Format("1111/11/11", "yyyymmdd") & "' and " _
               & "dtvcto3 is null", BancoSQL
      If Not tbrolsoc.EOF Then
         Set rptnotpend.Recordset = tbrolsoc
         rptnotpend.Ativar
      End If
      tbrolsoc.Close
      tbrol.Close
      BancoSQL.Execute "drop table rolsoc" + Trim(wnome)
      BancoSQL.Execute "drop table rol" + Trim(wnome)
   ElseIf KeyCode = vbKeyF2 Then
      On Error GoTo pula
      BancoSQL.Execute "drop table rolsoc" + Trim(wnome)
pula:
   ElseIf KeyCode = vbKeyF3 Then
      On Error GoTo pula1
      BancoSQL.Execute "drop table rol" + Trim(wnome)
pula1:
   End If
End Sub

Private Sub rptnotpend_FormulaCampo(ByVal Campo As String, Valor As Variant)
   Select Case Campo
      Case "dia"
         Valor = Day(Date)
      Case "mes"
         If Month(Date) = 1 Then
            Valor = "janeiro"
         ElseIf Month(Date) = 2 Then
            Valor = "fevereiro"
         ElseIf Month(Date) = 3 Then
            Valor = "março"
         ElseIf Month(Date) = 4 Then
            Valor = "abril"
         ElseIf Month(Date) = 5 Then
            Valor = "maio"
         ElseIf Month(Date) = 6 Then
            Valor = "junho"
         ElseIf Month(Date) = 7 Then
            Valor = "julho"
         ElseIf Month(Date) = 8 Then
            Valor = "agosto"
         ElseIf Month(Date) = 9 Then
            Valor = "setembro"
         ElseIf Month(Date) = 10 Then
            Valor = "outubro"
         ElseIf Month(Date) = 11 Then
            Valor = "novembro"
         ElseIf Month(Date) = 12 Then
            Valor = "dezembro"
         End If
      Case "ano"
         Valor = Format(Date, "yyyy")
      Case "consta"
         If tbrolsoc!dtvcto2 <> "11/11/1111" Then
            Valor = "Consta em nossos registros, os meses de"
         Else
            Valor = "Consta em nossos  registros, o  mês  de"
         End If
      Case "mes1"
         Valor = Format(tbrolsoc!dtvcto1, "mm/yyyy")
      Case "e"
         If tbrolsoc!dtvcto2 <> "11/11/1111" Then Valor = "e"
      Case "mes2"
         If tbrolsoc!dtvcto2 <> "11/11/1111" Then Valor = Format(tbrolsoc!dtvcto2, "mm/yyyy") + ","
      Case "sexo"
         fechasocio
         tbsocio.Open "select * from pesqsoccod ('" & tbrolsoc!codsoc & "')", BancoSQL
         If Not tbsocio.EOF Then
            If tbsocio!sexo = "M" Then
               Valor = "Ilmo. Sr."
            ElseIf tbsocio!sexo = "F" Then
               Valor = "Ilma. Sra."
            End If
         End If
      Case "nomesoc"
         Valor = tbsocio!nome
      Case "cidadeuf"
         Valor = tbsocio!cidade + " - " + tbsocio!uf
      Case "cep"
         Valor = tbsocio!cep
      Case "endereco"
         Valor = tbsocio!endereco
      Case "bairro"
         Valor = tbsocio!bairro
      Case "codsoc"
         Valor = Format(tbsocio!codsoc, "#-####")
      Case "prezado"
         If tbsocio!sexo = "M" Then
            Valor = "Prezado associado"
         ElseIf tbsocio!sexo = "F" Then
            Valor = "Prezada associada"
         End If
   End Select
End Sub

Private Sub fechamenscarn()
   On Error GoTo sai
   tbmenscarn.Close
sai:
End Sub

Private Sub fechadivida()
   On Error GoTo sai
   tbdivida.Close
sai:
End Sub

Private Sub fechamenstit()
   On Error GoTo sai
   tbmenstit.Close
sai:
End Sub

Private Sub fecharol()
   On Error GoTo sai
   tbrol.Close
sai:
End Sub

Private Sub fecharolsoc()
   On Error GoTo sai
   tbrolsoc.Close
sai:
End Sub

Private Sub fechasocio()
   On Error GoTo sai
   tbsocio.Close
sai:
End Sub
