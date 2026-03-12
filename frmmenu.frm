VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{D2618305-B2BB-11D2-925E-444553540000}#1.5#0"; "ReportX.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmmenu 
   Caption         =   "MENU PRINCIPAL - LINS COUNTRY CLUB"
   ClientHeight    =   3915
   ClientLeft      =   3840
   ClientTop       =   2775
   ClientWidth     =   6585
   LinkTopic       =   "Form1"
   ScaleHeight     =   6.906
   ScaleMode       =   7  'Centimeter
   ScaleWidth      =   11.615
   WindowState     =   2  'Maximized
   Begin VB.Frame Frame4 
      Height          =   1035
      Left            =   735
      TabIndex        =   11
      Top             =   375
      Visible         =   0   'False
      Width           =   9585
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
         Height          =   285
         Left            =   1425
         MaxLength       =   210
         TabIndex        =   12
         Top             =   525
         Width           =   4770
      End
      Begin MSMask.MaskEdBox mskcodsocio 
         Height          =   285
         Left            =   150
         TabIndex        =   13
         Top             =   525
         Width           =   1050
         _ExtentX        =   1852
         _ExtentY        =   503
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
      Begin MSMask.MaskEdBox mskdata1 
         Height          =   375
         Left            =   6375
         TabIndex        =   14
         Top             =   450
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16382457
         ForeColor       =   10509827
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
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
      Begin MSMask.MaskEdBox mskdata2 
         Height          =   375
         Left            =   7935
         TabIndex        =   18
         Top             =   450
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         Appearance      =   0
         BackColor       =   16382457
         ForeColor       =   10509827
         MaxLength       =   10
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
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
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         ForeColor       =   &H00808080&
         Height          =   195
         Left            =   135
         TabIndex        =   17
         Top             =   315
         Width           =   945
      End
      Begin VB.Label Label6 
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
         Left            =   1425
         TabIndex        =   16
         Top             =   315
         Width           =   495
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Entrada no clube"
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
         Left            =   7170
         TabIndex        =   15
         Top             =   240
         Width           =   1470
      End
   End
   Begin VB.TextBox txtcodmov 
      BorderStyle     =   0  'None
      Height          =   495
      Left            =   7035
      TabIndex        =   10
      Top             =   45
      Visible         =   0   'False
      Width           =   2160
   End
   Begin MSComDlg.CommonDialog cmdlg1 
      Left            =   480
      Top             =   2565
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Frame Frame3 
      Caption         =   "Arquivo a enviar"
      Height          =   645
      Left            =   4335
      TabIndex        =   8
      Top             =   45
      Visible         =   0   'False
      Width           =   2505
      Begin MSMask.MaskEdBox txtarq 
         Height          =   315
         Left            =   120
         TabIndex        =   9
         Top             =   225
         Width           =   2205
         _ExtentX        =   3889
         _ExtentY        =   556
         _Version        =   393216
         PromptChar      =   " "
      End
   End
   Begin VB.Frame Frame1 
      Height          =   2970
      Left            =   4515
      TabIndex        =   0
      Top             =   2925
      Width           =   3090
      Begin VB.Frame Frame2 
         Caption         =   "Senha de acesso"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   735
         Left            =   30
         TabIndex        =   1
         Top             =   2190
         Width           =   2970
         Begin VB.TextBox txtsenha 
            Height          =   375
            IMEMode         =   3  'DISABLE
            Left            =   120
            MaxLength       =   6
            PasswordChar    =   "*"
            TabIndex        =   2
            Top             =   240
            Width           =   2745
         End
      End
      Begin VB.Image Image3 
         Height          =   2025
         Left            =   45
         Picture         =   "frmmenu.frx":0000
         Stretch         =   -1  'True
         Top             =   120
         Width           =   2925
      End
   End
   Begin MSComctlLib.StatusBar statusmenu 
      Height          =   375
      Left            =   0
      TabIndex        =   3
      Top             =   7920
      Width           =   12000
      _ExtentX        =   21167
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   7
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   1
            Object.Width           =   2469
            MinWidth        =   2469
            TextSave        =   "27/10/2025"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Object.Width           =   1764
            MinWidth        =   1764
            TextSave        =   "09:06"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   11465
            MinWidth        =   11465
            Text            =   "MENU PRINCIPAL"
            TextSave        =   "MENU PRINCIPAL"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Bevel           =   0
            Object.Visible         =   0   'False
            Object.Width           =   1764
            MinWidth        =   1764
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   1
            Alignment       =   1
            Object.Width           =   1764
            MinWidth        =   1764
            TextSave        =   "CAPS"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   3
            Alignment       =   1
            Enabled         =   0   'False
            Object.Width           =   1764
            MinWidth        =   1764
            TextSave        =   "INS"
         EndProperty
         BeginProperty Panel7 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   2
            Alignment       =   1
            Object.Width           =   1764
            MinWidth        =   1764
            TextSave        =   "NUM"
         EndProperty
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
   End
   Begin ReportX.ReportSection rptdetentsemcart 
      Height          =   300
      Left            =   7905
      Top             =   4290
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   529
      Begin ReportX.ReportField ReportField3 
         Height          =   240
         Left            =   8520
         TabIndex        =   19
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
      Begin ReportX.ReportField ReportField5 
         Height          =   240
         Left            =   9990
         TabIndex        =   20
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
      Left            =   7890
      Top             =   2265
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   3572
      Tipo            =   2
      Begin ReportX.ReportField ReportField2 
         Height          =   240
         Left            =   1560
         TabIndex        =   29
         Top             =   975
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
         Left            =   780
         TabIndex        =   30
         Top             =   990
         Width           =   705
         _ExtentX        =   1244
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
      Begin ReportX.ReportField ReportField4 
         Height          =   240
         Left            =   9780
         TabIndex        =   31
         Top             =   975
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   423
         Campo           =   "total"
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
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total:"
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
         Left            =   8910
         TabIndex        =   32
         Top             =   1020
         Width           =   720
      End
      Begin VB.Label Label12 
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
         TabIndex        =   27
         Top             =   1755
         Width           =   1200
      End
      Begin VB.Label Label10 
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
         Left            =   -45
         TabIndex        =   26
         Top             =   75
         Width           =   11895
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
         TabIndex        =   25
         Top             =   1215
         Width           =   120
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
         TabIndex        =   24
         Top             =   1215
         Width           =   120
      End
      Begin VB.Label Label9 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Relatório de sócio com entrada no clube"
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
         Left            =   3600
         TabIndex        =   23
         Top             =   435
         Width           =   4695
      End
      Begin VB.Line Line1 
         BorderWidth     =   2
         X1              =   0
         X2              =   11900
         Y1              =   1995
         Y2              =   1995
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
         TabIndex        =   22
         Top             =   1095
         Width           =   135
      End
      Begin VB.Label Label8 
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
         TabIndex        =   21
         Top             =   1770
         Width           =   480
      End
   End
   Begin ReportX.ReportMain rptentsemcart 
      Height          =   480
      Left            =   570
      TabIndex        =   28
      Top             =   2265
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
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Email: joaoclaudiodjanikian@gmail.com"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00400000&
      Height          =   180
      Left            =   7980
      TabIndex        =   7
      Top             =   7725
      Width           =   2940
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Celular: (14) 9773-8428"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00400000&
      Height          =   180
      Left            =   5565
      TabIndex        =   6
      Top             =   7725
      Width           =   1770
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "João Cláudio Djanikian"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00400000&
      Height          =   180
      Left            =   3225
      TabIndex        =   5
      Top             =   7725
      Width           =   1680
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "DESENVOLVIDO POR:"
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00400000&
      Height          =   180
      Left            =   1410
      TabIndex        =   4
      Top             =   7725
      Width           =   1635
   End
   Begin VB.Image Image1 
      Height          =   8295
      Left            =   0
      Picture         =   "frmmenu.frx":450FE
      Stretch         =   -1  'True
      Top             =   -15
      Width           =   12000
   End
   Begin VB.Menu mnucad 
      Caption         =   "&Cadastros"
      Begin VB.Menu mnucadsoc 
         Caption         =   "&Sócios"
      End
      Begin VB.Menu mnucaddep 
         Caption         =   "&Dependentes"
      End
      Begin VB.Menu mnucadban 
         Caption         =   "&Bancos"
      End
      Begin VB.Menu mnutit 
         Caption         =   "&Títulos"
      End
      Begin VB.Menu mnutaxas 
         Caption         =   "&Taxas"
      End
      Begin VB.Menu mnuvisita 
         Caption         =   "&Visitantes"
      End
      Begin VB.Menu mnucobrad 
         Caption         =   "&Cobrador"
      End
      Begin VB.Menu mnuempresa 
         Caption         =   "&Empresa"
      End
      Begin VB.Menu mnuevento 
         Caption         =   "&Evento"
      End
      Begin VB.Menu mnupatr 
         Caption         =   "&Patrocínios"
      End
      Begin VB.Menu mnuparcdiv 
         Caption         =   "&Parcelamento de dívidas"
      End
      Begin VB.Menu mnuperccomis 
         Caption         =   "&Percentual de comissão"
      End
      Begin VB.Menu mnupagtit 
         Caption         =   "&Pagamento de títulos"
      End
      Begin VB.Menu mnusenha 
         Caption         =   "&Senhas"
      End
      Begin VB.Menu mnucadbaba 
         Caption         =   "&Babás"
      End
      Begin VB.Menu mnususpsoc 
         Caption         =   "&Suspensão de sócios"
         Begin VB.Menu mnususpclube 
            Caption         =   "&Clube"
         End
         Begin VB.Menu mnususpquiosque 
            Caption         =   "&Quiosque"
         End
         Begin VB.Menu mnususpmatesp 
            Caption         =   "&Material Esportivo"
         End
      End
      Begin VB.Menu mnucadquiosques 
         Caption         =   "&Quiosques"
      End
   End
   Begin VB.Menu mnucons 
      Caption         =   "&Consultas"
      Begin VB.Menu mnusocpend 
         Caption         =   "&Entrada e pendência de sócios"
      End
      Begin VB.Menu mnuretcart 
         Caption         =   "&Retirada de carteirinha"
      End
      Begin VB.Menu mnusocexc 
         Caption         =   "&Sócios excluídos"
      End
      Begin VB.Menu mnuentsocport 
         Caption         =   "&Entrada de sócios (Portaria)"
      End
      Begin VB.Menu mnusocclub 
         Caption         =   "&Sócio no clube"
      End
      Begin VB.Menu mnuentbabas 
         Caption         =   "Entrada de &Babás"
      End
   End
   Begin VB.Menu mnumovimento 
      Caption         =   "&Movimentos"
      Begin VB.Menu mnurecdiv 
         Caption         =   "&Recebimentos diversos"
      End
      Begin VB.Menu mnulibcheq 
         Caption         =   "&Libera cheques"
      End
      Begin VB.Menu mnulibcom 
         Caption         =   "&Libera comissões"
      End
      Begin VB.Menu mnumenucarne 
         Caption         =   "&Menu de carnês"
         Begin VB.Menu mnutabmens 
            Caption         =   "&Tabela de mensalidades"
         End
         Begin VB.Menu mnuproccarne 
            Caption         =   "&Processa carnês"
         End
         Begin VB.Menu mnugernum 
            Caption         =   "&Gera numeros para os carnês"
            Visible         =   0   'False
         End
         Begin VB.Menu mnumenscarne 
            Caption         =   "&Mensagem no carnê"
         End
         Begin VB.Menu mnumensdiv 
            Caption         =   "&Mensagem no carnê dívida"
         End
         Begin VB.Menu mnumenspatroc 
            Caption         =   "&Mensagem patrocinador"
         End
         Begin VB.Menu mnucadbol 
            Caption         =   "&Cadastro de boleto"
         End
         Begin VB.Menu mnumencarntitulo 
            Caption         =   "&Mensagem carnê título"
         End
      End
      Begin VB.Menu mnubaixa 
         Caption         =   "&Menu de baixas"
         Begin VB.Menu mnucarnbalc 
            Caption         =   "&Carnês balcão"
         End
         Begin VB.Menu mnutitbalc 
            Caption         =   "&Títulos Balcão"
         End
         Begin VB.Menu mnudivbalc 
            Caption         =   "&Dívidas Balcão"
         End
         Begin VB.Menu mnucarnbanco 
            Caption         =   "&Carnês banco"
         End
         Begin VB.Menu mnumovpatri 
            Caption         =   "&Patrocínios"
         End
         Begin VB.Menu mnubbrasil 
            Caption         =   "&BBrasil"
         End
         Begin VB.Menu mnutitbanco 
            Caption         =   "&Títulos banco"
         End
         Begin VB.Menu mnubxautbrad 
            Caption         =   "&Baixa automática Bradesco"
         End
      End
      Begin VB.Menu mnusalvarqrcode 
         Caption         =   "&Salvar qrcode"
      End
   End
   Begin VB.Menu mnurelat 
      Caption         =   "&Relatórios"
      Begin VB.Menu mnuresumpend 
         Caption         =   "&Resumo das pendências"
      End
      Begin VB.Menu mnuassoc 
         Caption         =   "&Associado"
         Begin VB.Menu mnusocativ 
            Caption         =   "&Ativos"
         End
         Begin VB.Menu mnurelpenddir 
            Caption         =   "&Pendentes (Diretoria)"
         End
         Begin VB.Menu mnurelpendport 
            Caption         =   "&Pendentes (portaria)"
         End
         Begin VB.Menu mnurelvot 
            Caption         =   "&Votação"
         End
         Begin VB.Menu mnursocend 
            Caption         =   "&Endereço"
         End
         Begin VB.Menu mnusoccancel 
            Caption         =   "&Cancelados"
         End
         Begin VB.Menu mnurentsemcart 
            Caption         =   "&Entrada sem carteirinha"
         End
         Begin VB.Menu mnupagsocper 
            Caption         =   "&Pagamento por período"
         End
         Begin VB.Menu mnurentclubpend 
            Caption         =   "&Entrada no clube com pendência"
         End
         Begin VB.Menu mnuimptxsoc 
            Caption         =   "&Taxas diversas"
         End
         Begin VB.Menu mnurclicat 
            Caption         =   "&Categoria"
         End
      End
      Begin VB.Menu mnurelcomlib 
         Caption         =   "&Comissão liberada"
      End
      Begin VB.Menu mnurelcaixa 
         Caption         =   "&Caixa"
      End
      Begin VB.Menu mnunotpend 
         Caption         =   "&Notificação de pendências"
      End
      Begin VB.Menu mnucartacob 
         Caption         =   "&Carta de Cobrança"
      End
      Begin VB.Menu mnudep25 
         Caption         =   "&Dependentes com 25 anos de idade"
      End
      Begin VB.Menu mnurpendpat 
         Caption         =   "&Pendências de patrocinadores"
      End
      Begin VB.Menu mnupendcob 
         Caption         =   "&Pendência de associado (Cobrador)"
      End
      Begin VB.Menu mnubolmens 
         Caption         =   "&Boletos de mensalidades"
      End
      Begin VB.Menu mnuboltit 
         Caption         =   "&Boletos de títulos"
      End
      Begin VB.Menu mnubolpat 
         Caption         =   "&Boletos de patrocínios"
      End
      Begin VB.Menu mnuboldiv 
         Caption         =   "&Boletos de acordo"
      End
      Begin VB.Menu mnuetq 
         Caption         =   "&Etiquetas"
      End
      Begin VB.Menu mnuetqaniv 
         Caption         =   "&Etiquetas de aniversariantes"
      End
      Begin VB.Menu mnuetqdtcad 
         Caption         =   "&Etiquetas de data cadastro"
      End
      Begin VB.Menu mnubxbanco 
         Caption         =   "&Baixas pelo banco"
      End
      Begin VB.Menu mnuressoc 
         Caption         =   "&Resumo quadro de sócios"
      End
      Begin VB.Menu mnutitsemuso 
         Caption         =   "&Títulos não usados"
      End
      Begin VB.Menu mnurautorizapiscina 
         Caption         =   "&Autorização piscina"
      End
      Begin VB.Menu mnuautcarnaval 
         Caption         =   "&Autorização carnaval"
      End
   End
   Begin VB.Menu mnudebaut 
      Caption         =   "&Débito automático (Bradesco)"
      Begin VB.Menu mnurecdados 
         Caption         =   "&Receber dados"
      End
      Begin VB.Menu mnugerdadosdeb 
         Caption         =   "&Gerar dados para débito"
      End
      Begin VB.Menu mnucopdiv 
         Caption         =   "&Gerar dados para débito de divida"
      End
      Begin VB.Menu mnucomsaisoc 
         Caption         =   "&Comunicar a saída do sócio"
      End
   End
   Begin VB.Menu mnudebautcaixa 
      Caption         =   "&Débito automático (Caixa)"
      Begin VB.Menu mnurecdadcaixa 
         Caption         =   "&Receber dados"
      End
      Begin VB.Menu mnugerdaddebcaixa 
         Caption         =   "&Gerar dados para débito"
      End
      Begin VB.Menu mnugerdaddebdivcaixa 
         Caption         =   "&Gerar dados para débito de divida"
      End
      Begin VB.Menu mnucomsaisoccaixa 
         Caption         =   "&Comunicar a saída do sócio"
      End
   End
   Begin VB.Menu mnuimpcart 
      Caption         =   "&Impressão de Cartões"
   End
   Begin VB.Menu mnucopdad 
      Caption         =   "&copiar dados"
      Visible         =   0   'False
      Begin VB.Menu mnucopemp 
         Caption         =   "&Empresas"
      End
      Begin VB.Menu mnucopdep 
         Caption         =   "&Dependente"
      End
      Begin VB.Menu mnucopextenso 
         Caption         =   "&Extenso"
      End
      Begin VB.Menu mnucopmov 
         Caption         =   "&Movimento"
      End
      Begin VB.Menu mnucopmenscarn 
         Caption         =   "&Menscarn"
      End
      Begin VB.Menu mnucopmenstit 
         Caption         =   "&Menstit"
      End
      Begin VB.Menu mnucopchq 
         Caption         =   "&Cheque"
      End
      Begin VB.Menu mnucopeven 
         Caption         =   "&Eventos"
      End
      Begin VB.Menu mnucopmasc 
         Caption         =   "&Mascara"
      End
      Begin VB.Menu mnucopmensal 
         Caption         =   "&Mensal"
      End
      Begin VB.Menu mnucopbanco 
         Caption         =   "&Banco"
      End
      Begin VB.Menu mnucopcomis 
         Caption         =   "&Comissão"
      End
      Begin VB.Menu mnucoprec 
         Caption         =   "&Recebimento"
      End
      Begin VB.Menu mnucopreserva 
         Caption         =   "&Reserva"
      End
      Begin VB.Menu mnucopsoc 
         Caption         =   "&Sócio"
      End
      Begin VB.Menu mnucoptaxas 
         Caption         =   "&Taxas"
      End
      Begin VB.Menu mnucopvisita 
         Caption         =   "&Visita"
      End
   End
   Begin VB.Menu mnuarruma 
      Caption         =   "&Arruma tabela"
   End
   Begin VB.Menu mnumural 
      Caption         =   "&Mural de Aviso"
   End
   Begin VB.Menu mnufim 
      Caption         =   "&Finaliza sistema"
   End
End
Attribute VB_Name = "frmmenu"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim wcaixa
Dim i As Integer
Dim wrec As Boolean, wdiv As Boolean
Dim tbcaixa As New ADODB.Recordset
Dim tbarqbanco As New ADODB.Recordset
Dim tbseqbrad As New ADODB.Recordset
Dim tbmensal As New ADODB.Recordset
Dim tbmenscarn As New ADODB.Recordset
Dim tbmenscarn_1 As New ADODB.Recordset
Dim tbdivida As New ADODB.Recordset
Dim tbdivida_1 As New ADODB.Recordset
Dim tbsocios As New ADODB.Recordset
Dim tbsocios1 As New ADODB.Recordset
Dim tbmovim As New ADODB.Recordset
Dim tbmovim_1 As New ADODB.Recordset
Dim tbmenstit As New ADODB.Recordset
Dim tbsemcart As New ADODB.Recordset
Dim tbsemcart_sum As New ADODB.Recordset
Dim tbmenstit_1 As New ADODB.Recordset
Dim tbtabelas As Recordset
Dim wdescmult, wjuro
Dim wbccaixa As Boolean
Dim wboleto, filenumber

Private Sub Form_Activate()
   statusmenu.Panels(3) = "MENU PRINCIPAL"
   If entrei = False Then
      abrearq
      i = 0
      mnucad.Enabled = False
      mnucons.Enabled = False
      mnumovimento.Enabled = False
      mnurelat.Enabled = False
      mnuimpcart.Enabled = False
      mnudebaut.Enabled = False
      Frame1.Visible = True
      txtsenha.SetFocus
   End If
End Sub

Private Sub mnuativcatraca_Click()
'   frmliberacatraca.Show
End Sub

Private Sub mnuarruma_Click()
   'BancoSQL.Execute "delete from arqmov where to_char(dtpgto, 'yyyy/mm/dd') = '" & Format("2012/10/29", "yyyy/mm/dd") & "' and codsoc = 10725"
   'BancoSQL.Execute "delete from arqmov where to_char(dtpgto, 'yyyy/mm/dd') = '" & Format("2012/10/15", "yyyy/mm/dd") & "' and tipmov = 'T'"
'   txtcodmov.Visible = True
'   txtcodmov.SetFocus
'   fechamovim
'   tbmovim.Open "select * from arqmov where hist = 'Débito Automático'", BancoSQL
'   Do While Not tbmovim.EOF
'      BancoSQL.Execute "update arqmov set aviso = '" & CDbl(Trim(Str(Day(tbmovim!dtpgto))) + Trim(Format(Month(tbmovim!dtpgto), "00")) + Trim(Str(Mid(Year(tbmovim!dtpgto), 3, 2)))) & "' where codmov = '" & tbmovim!codmov & "' and hist = 'Débito Automático'"
'      tbmovim.MoveNext
'   Loop
   fechamenscarn
   'tbmenscarn.Open "select * from menscarn where boleto > 900000100000 order by boleto", BancoSQL1
   tbmenscarn.Open "select * from menscarn where codsoc >= 10802 and codsoc <= 11002 order by codsoc, dtvcto", BancoSQL1
   Do While Not tbmenscarn.EOF
      fechamenscarn_1
      tbmenscarn_1.Open "select * from menscarn where codsoc = '" & tbmenscarn!codsoc & "' and to_char(dtvcto, 'yyyy/mm/dd') = '" & Format(tbmenscarn!dtvcto, "yyyy/mm/dd") & "'", BancoSQL
      If tbmenscarn_1.EOF Then
         BancoSQL.Execute "insert into menscarn (codsoc, dtemis, dtvcto, dtpgto, vlmensal, boleto, codmov, recib, tpbx, agenc, remessa, tipmov) " _
                        & "values ('" & tbmenscarn!codsoc & "', '" & tbmenscarn!dtemis & "', '" & tbmenscarn!dtvcto & "', " _
                        & "'" & tbmenscarn!dtpgto & "', '" & Replace(tbmenscarn!Vlmensal, ",", ".") & "', '" & tbmenscarn!boleto & "', " _
                        & "'" & tbmenscarn!codmov & "', '" & tbmenscarn!recib & "', '" & tbmenscarn!tpbx & "', '" & tbmenscarn!agenc & "', " _
                        & "'" & tbmenscarn!remessa & "', '" & tbmenscarn!tipmov & "')"
                        
      End If
      tbmenscarn.MoveNext
   Loop
End Sub

Private Sub mnuautcarnaval_Click()
   frmautorizacarnaval.Show
End Sub

Private Sub mnuboldiv_Click()
   frmboldivida.Show
End Sub

Private Sub mnubolmens_Click()
   frmbolmens.Show
End Sub

Private Sub mnubolpat_Click()
   frmbolpat.Show
End Sub

Private Sub mnuboltit_Click()
   frmboltit.Show
End Sub

Private Sub mnubxautbrad_Click()
   Dim clinhaarquivo As String, carquivo As String
   Dim filenumber, wlinha, wvalor
   
   cmdlg1.InitDir = App.Path
   cmdlg1.Filter = "Todos " & "Arqs. (cb*.*)|cb*.*"
   cmdlg1.FilterIndex = 1
   cmdlg1.Flags = cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNExplorer
   cmdlg1.CancelError = True
   On Error Resume Next
   cmdlg1.ShowOpen
   If Err.Number = cdlCancel Then
      Exit Sub
   ElseIf Err.Number <> 0 Then
      MsgBox "Erro " & Format$(Err.Number) & " ao selecionar o arquivo." & vbCrLf & Err.Description
      Exit Sub
   End If
   On Error GoTo 0
   carquivo = cmdlg1.FileName
   If (carquivo <> "") Then
      Open carquivo For Input As #1
      Do While Not EOF(1)
         Line Input #1, clinhaarquivo
         If Mid(clinhaarquivo, 1, 1) = "1" Then
            fechamenscarn
            tbmenscarn.Open "select * from pesqmenscarnbol ('" & CDbl(Mid(clinhaarquivo, 63, 19)) & "')", BancoSQL
            If Not tbmenscarn.EOF Then
               If CDbl(tbmenscarn!Vlmensal) > CDbl(Mid(clinhaarquivo, 147, 19)) / 100 Then
                  wdescmult = CDbl(tbmenscarn!Vlmensal) - (CDbl(Mid(clinhaarquivo, 147, 19)) / 100)
                  wjuro = 0
               ElseIf CDbl(tbmenscarn!Vlmensal) < CDbl(Mid(clinhaarquivo, 147, 19)) / 100 Then
                  wjuro = (CDbl(Mid(clinhaarquivo, 147, 19)) / 100) - CDbl(tbmenscarn!Vlmensal)
                  wdescmult = 0
               Else
                  wdescmult = 0
                  wjuro = 0
               End If
               fechamenscarn_1
               tbmenscarn_1.Open "select inseriarqmovmens ('" & CDbl(Mid(clinhaarquivo, 63, 19)) & "', '" & tbmenscarn!codmov & "', '" & tbmenscarn!codsoc & "', " _
                             & "'" & Format(Mid(clinhaarquivo, 111, 2) + "/" + Mid(clinhaarquivo, 113, 2) + "/" + Mid(clinhaarquivo, 115, 2), "yyyy/mm/dd") & "'," _
                             & "'" & Format(Mid(clinhaarquivo, 111, 2) + "/" + Mid(clinhaarquivo, 113, 2) + "/" + Mid(clinhaarquivo, 115, 2), "yyyy/mm/dd") & "'," _
                             & "'" & Replace(tbmenscarn!Vlmensal, ",", ".") & "', '" & Replace(CDbl(Mid(clinhaarquivo, 147, 19)) / 100, ",", ".") & "', " _
                             & "'" & Replace(wdescmult, ",", ".") & "', '" & Replace(wjuro, ",", ".") & "', 'Débito Automático', " _
                             & "'" & CDbl(Mid(clinhaarquivo, 111, 6)) & "')", BancoSQL
            End If
            fechadivida
            tbdivida.Open "select * from pesqdividabol ('" & CDbl(Mid(clinhaarquivo, 63, 19)) & "')", BancoSQL
            If Not tbdivida.EOF Then
               If CDbl(tbdivida!Valor) > CDbl(Mid(clinhaarquivo, 147, 19)) / 100 Then
                  wdescmult = CDbl(tbdivida!Valor) - (CDbl(Mid(clinhaarquivo, 147, 19)) / 100)
                  wjuro = 0
               ElseIf CDbl(tbdivida!Valor) < CDbl(Mid(clinhaarquivo, 147, 19)) / 100 Then
                  wjuro = (CDbl(Mid(clinhaarquivo, 147, 19)) / 100) - CDbl(tbdivida!Valor)
                  wdescmult = 0
               Else
                  wdescmult = 0
                  wjuro = 0
               End If
               fechadivida_1
               tbdivida_1.Open "select inseriarqmovdiv ('" & CDbl(Mid(clinhaarquivo, 63, 19)) & "', '" & tbdivida!codmov & "', '" & tbdivida!codsoc & "', " _
                             & "'" & Format(Mid(clinhaarquivo, 111, 2) + "/" + Mid(clinhaarquivo, 113, 2) + "/" + Mid(clinhaarquivo, 115, 2), "yyyy/mm/dd") & "'," _
                             & "'" & Format(Mid(clinhaarquivo, 111, 2) + "/" + Mid(clinhaarquivo, 113, 2) + "/" + Mid(clinhaarquivo, 115, 2), "yyyy/mm/dd") & "'," _
                             & "'" & tbdivida!Valor & "', '" & Replace(CDbl(Mid(clinhaarquivo, 147, 19)) / 100, ",", ".") & "', " _
                             & "'" & Replace(wdescmult, ",", ".") & "', '" & Replace(wjuro, ",", ".") & "', 'Débito Automático', " _
                             & "'" & CDbl(Mid(clinhaarquivo, 111, 6)) & "')", BancoSQL
            End If
            fechamovim
            tbmovim.Open "select * from pesqacrecbdocmto ('" & Format(CDbl(Mid(clinhaarquivo, 63, 19)), "") & "')", BancoSQL
            If Not tbmovim.EOF Then
               fechamovim_1
               tbmovim_1.Open "select gravamovimemp('" & tbmovim!codmov & "', '" & tbmovim!codcli & "', " _
               & "'" & Format(Mid(clinhaarquivo, 111, 2) + "/" + Mid(clinhaarquivo, 113, 2) + "/" + Mid(clinhaarquivo, 115, 2), "yyyy/mm/dd") & "'," _
               & "'" & Replace(tbmovim!vlrecb, ",", ".") & "', '" & Replace(CDbl(Mid(clinhaarquivo, 147, 19)) / 100, ",", ".") & "', " _
               & "0, '" & Replace(0, ",", ".") & "', '" & Format(tbmovim!dtvcto, "yyyy/mm/dd") & "', " _
               & "'D')", BancoSQL
            End If
            fechamenstit
            tbmenstit.Open "select * from pesqmenstitbol ('" & CDbl(Mid(clinhaarquivo, 63, 19)) & "')", BancoSQL
            If Not tbmenstit.EOF Then
               If CDbl(tbmenstit!vlrparc) > CDbl(Mid(clinhaarquivo, 147, 19)) / 100 Then
                  wdescmult = CDbl(tbmenstit!vlrparc) - (CDbl(Mid(clinhaarquivo, 147, 19)) / 100)
                  wjuro = 0
               ElseIf CDbl(tbmenstit!vlrparc) < CDbl(Mid(clinhaarquivo, 147, 19)) / 100 Then
                  wjuro = (CDbl(Mid(clinhaarquivo, 147, 19)) / 100) - CDbl(tbmenstit!vlrparc)
                  wdescmult = 0
               Else
                  wdescmult = 0
                  wjuro = 0
               End If
               fechamovim
               tbmovim.Open "select inseriarqmov ('" & tbmenstit!codmov & "', " _
               & "'C', 'S', '" & tbmenstit!codsoc & "', " _
               & "'" & Format(Mid(clinhaarquivo, 111, 2) + "/" + Mid(clinhaarquivo, 113, 2) + "/" + Mid(clinhaarquivo, 115, 2), "yyyy/mm/dd") & "'," _
               & "'" & Format(Mid(clinhaarquivo, 111, 2) + "/" + Mid(clinhaarquivo, 113, 2) + "/" + Mid(clinhaarquivo, 115, 2), "yyyy/mm/dd") & "'," _
               & "'" & Replace(CDbl(tbmenstit!vlparc), ",", ".") & "', '" & Replace(CDbl(Mid(clinhaarquivo, 147, 19)) / 100, ",", ".") & "', " _
               & "'" & Replace(CDbl(wdescmult), ",", ".") & "', 0, '" & Replace(CDbl(wjuro), ",", ".") & "', " _
               & "0, '', 'D', 'Débito Automático', 0, 0, '" & CDbl(Mid(clinhaarquivo, 111, 6)) & "',0)", BancoSQL
               fechamenstit_1
               tbmenstit_1.Open "select alteramenstitbol ('" & CDbl(Mid(clinhaarquivo, 63, 19)) & "', '" & Format(Mid(clinhaarquivo, 111, 2) + "/" + Mid(clinhaarquivo, 113, 2) + "/" + Mid(clinhaarquivo, 115, 2), "yyyy/mm/dd") & "')", BancoSQL
            End If
         End If
      Loop
   End If
End Sub

Private Sub mnubxbanco_Click()
   frmimpbxbolbc.Show
End Sub

Private Sub mnucadbaba_Click()
   Frmbabas.Show
End Sub

Private Sub mnucadban_Click()
   frmbancos.Show
End Sub

Private Sub mnucadbol_Click()
   frmcadbol.Show
End Sub

Private Sub mnucaddep_Click()
   frmdepend.Show
End Sub

Private Sub mnucadquiosques_Click()
   Frmquiosques.Show
End Sub

Private Sub mnucadsoc_Click()
   frmcadsocio.Show
End Sub

Private Sub mnucarnbalc_Click()
   frmbxcbalc.Show
End Sub

Private Sub mnucarnbanco_Click()
   frmbxcbanco.Show
End Sub

Private Sub mnucartacob_Click()
   frmcartacob.Show
End Sub

Private Sub mnucobrad_Click()
   frmcobrador.Show
End Sub

Private Sub mnucopdiv_Click()
   wbccaixa = False
   Frame3.Visible = True
   wrec = False
   wdiv = True
   Frame3.Caption = "Data a debitar"
   txtarq.PromptInclude = True
   txtarq.Mask = "  /  /    "
   txtarq.Mask = "##/##/####"
   txtarq.SetFocus
End Sub

Private Sub mnudep25_Click()
   frmrelexcdep.Show
End Sub

Private Sub mnudivbalc_Click()
   frmbxdbalc.Show
End Sub

Private Sub mnuempresa_Click()
   frmempresa.Show
End Sub

Private Sub mnuentbabas_Click()
   frmpesqbabas.Show
End Sub

Private Sub mnuentsocport_Click()
   wsemcart = True
   frmsocfotos.Show
End Sub

Private Sub mnuetq_Click()
   frmetq.Show
End Sub

Private Sub mnuetqaniv_Click()
   frmetqaniv.Show
End Sub

Private Sub mnuetqdtcad_Click()
   frmetqcad.Show
End Sub

Private Sub mnuevento_Click()
   frmeventos.Show
End Sub

Private Sub mnufim_Click()
   End
End Sub

Private Sub mnugerdaddebcaixa_Click()
   wbccaixa = True
   Frame3.Visible = True
   wrec = False
   Frame3.Caption = "Data a debitar"
   txtarq.PromptInclude = True
   txtarq.Mask = "  /  /    "
   txtarq.Mask = "##/##/####"
   txtarq.SetFocus
End Sub

Private Sub mnugerdaddebdivcaixa_Click()
   wbccaixa = True
   Frame3.Visible = True
   wrec = False
   Frame3.Caption = "Data a debitar"
   txtarq.PromptInclude = True
   txtarq.Mask = "  /  /    "
   txtarq.Mask = "##/##/####"
   txtarq.SetFocus
End Sub

Private Sub mnugerdadosdeb_Click()
   wbccaixa = False
   Frame3.Visible = True
   wrec = False
   Frame3.Caption = "Data a debitar"
   txtarq.PromptInclude = True
   txtarq.Mask = "  /  /    "
   txtarq.Mask = "##/##/####"
   txtarq.SetFocus
End Sub

Private Sub mnugernum_Click()
'   frmgeranum.Show
End Sub

Private Sub mnuimpcart_Click()
   frmimpcart.Show
End Sub

Private Sub mnuimptxsoc_Click()
   frmimptaxaper.Show
End Sub

Private Sub mnulibcheq_Click()
   frmlibchq.Show
End Sub

Private Sub mnulibcom_Click()
   frmlibcomis.Show
End Sub

Private Sub mnumencarntitulo_Click()
   frmmasctit.Show
End Sub

Private Sub mnumenscarne_Click()
   frmmasccarn.Show
End Sub

Private Sub mnumensdiv_Click()
   frmmascdiv.Show
End Sub

Private Sub mnumenspatroc_Click()
   frmmascpatr.Show
End Sub

Private Sub mnumovpatri_Click()
   frmbxpatrocinio.Show
End Sub

Private Sub mnumural_Click()
   frmmuraldeaviso.Show
End Sub

Private Sub mnunotpend_Click()
   frmnotpend.Show
End Sub

Private Sub mnupagsocper_Click()
   frmrelpagsocper.Show
End Sub

Private Sub mnupagtit_Click()
   frmformpagind.Show
End Sub

Private Sub mnuparcdiv_Click()
   frmparcdiv.Show
End Sub

Private Sub mnupatr_Click()
   frmpatrocinio.Show
End Sub

Private Sub mnupendcob_Click()
   frmpendcob.Show
End Sub

Private Sub mnuperccomis_Click()
   frmpctcomis.Show
End Sub

Private Sub mnuproccarne_Click()
   frmprocbol.Show
End Sub

Private Sub mnurautorizapiscina_Click()
   frmautorizapiscina.Show
End Sub

Private Sub mnurclicat_Click()
   frmrelsoccat.Show
End Sub

Private Sub mnurecdadcaixa_Click()
   wbccaixa = True
   Frame3.Visible = True
   wrec = True
   Frame3.Caption = "Arquivo a receber"
   txtarq.PromptInclude = False
   txtarq = ""
   txtarq.SetFocus
End Sub

Private Sub mnurecdados_Click()
   wbccaixa = False
   Frame3.Visible = True
   wrec = True
   Frame3.Caption = "Arquivo a receber"
   txtarq.PromptInclude = False
   txtarq = ""
   txtarq.SetFocus
End Sub

Private Sub mnurecdiv_Click()
   frmrecdiv.Show
End Sub

Private Sub mnurelcaixa_Click()
   frmcaixa.Show
End Sub

Private Sub mnurelcomlib_Click()
   frmrelcomcob.Show
End Sub

Private Sub mnurelpenddir_Click()
   frmrelsocpend.Show
End Sub

Private Sub mnurelpendport_Click()
   pendente = True
   frmrelpendport.Show
End Sub

Private Sub mnurelvot_Click()
   frmrelsocvot.Show
End Sub

Private Sub mnurentclubpend_Click()
   frmrsocinad.Show
End Sub

Private Sub mnurentsemcart_Click()
   frmrentsemcart.Show
End Sub

Private Sub mnuressoc_Click()
   frmressoc.Show
End Sub

Private Sub mnuresumpend_Click()
   frmrespend.Show
End Sub

Private Sub mnuretcart_Click()
   wsemcart = False
   frmsocfotos.Show
End Sub

Private Sub mnurpendpat_Click()
   frmpendpat.Show
End Sub

Private Sub mnursocend_Click()
   frmrelsocend.Show
End Sub

Private Sub mnusenha_Click()
   frmcadcaixa.Show
End Sub

Private Sub mnusocativ_Click()
   pendente = False
   frmrelpendport.Show
End Sub

Private Sub mnusoccancel_Click()
   frmsoccancel.Show
End Sub

Private Sub mnusocclub_Click()
   Frame4.Visible = True
   mskcodsocio.SetFocus
End Sub

Private Sub mnusocexc_Click()
   frmresumpendexc.Show
End Sub

Private Sub mnusocpend_Click()
   frmresumpend.Show
End Sub

Private Sub mnususpclube_Click()
   frmcadsuspsoc.Show
End Sub

Private Sub mnususpmatesp_Click()
   frmcadsuspsocmatesp.Show
End Sub

Private Sub mnususpquiosque_Click()
   frmcadsuspquiosque.Show
End Sub

Private Sub mnutabmens_Click()
   frmtabmens.Show
End Sub

Private Sub mnutaxas_Click()
   frmtaxas.Show
End Sub

Private Sub mnutit_Click()
   frmtitulos.Show
End Sub

Private Sub mnutitbalc_Click()
   frmbxtbalc.Show
End Sub

Private Sub mnutitbanco_Click()
   frmbxtitbanco.Show
End Sub

Private Sub mnutitsemuso_Click()
   frmsobratit.Show
End Sub

Private Sub mnuvisita_Click()
   frmvisita.Show
End Sub

Private Sub mskcodsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskcodsocio.PromptInclude = False
      If Trim(mskcodsocio) <> "" Then
         fechasocios
         tbsocios.Open "select * from pesqsoccod ('" & mskcodsocio & "')", BancoSQL
         If Not tbsocios.EOF Then
            If Not IsNull(tbsocios!nome) Then txtnome = Trim(tbsocios!nome)
            mskdata1.SetFocus
         End If
      End If
      mskcodsocio.PromptInclude = True
   ElseIf KeyCode = vbKeyEscape Then
      mskcodsocio.Mask = " -    "
      mskcodsocio.Mask = "#-####"
      txtnome = ""
      mskdata1.Mask = "  /  /    "
      mskdata1.Mask = "##/##/####"
      mskdata2.Mask = "  /  /    "
      mskdata2.Mask = "##/##/####"
      Frame4.Visible = False
   End If
End Sub

Private Sub mskdata1_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskdata2.SetFocus
End Sub

Private Sub mskdata2_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskcodsocio.PromptInclude = False
      fechasemcart
      tbsemcart.Open "select * from pesqsemcartsoc ('" & mskcodsocio & "', '" & Format(mskdata1, "yyyy/mm/dd") & "', '" & Format(mskdata2, "yyyy/mm/dd") & "')", BancoSQL
      If Not tbsemcart.EOF Then
         Set rptentsemcart.Recordset = tbsemcart
         rptentsemcart.Ativar
      End If
      mskcodsocio.PromptInclude = True
      mskcodsocio.SetFocus
   End If
End Sub

Private Sub rptentsemcart_FormulaCampo(ByVal Campo As String, Valor As Variant)
   Select Case Campo
      Case "nomesoc"
         Valor = Trim(tbsocios!nome)
      Case "total"
         fechasemcart_sum
         tbsemcart_sum.Open "select * from pesqsemcartsoc ('" & mskcodsocio & "', '" & Format(mskdata1, "yyyy/mm/dd") & "', '" & Format(mskdata2, "yyyy/mm/dd") & "')", BancoSQL
         If Not tbsemcart_sum.EOF Then
            tbsemcart_sum.MoveLast
            Valor = tbsemcart_sum.RecordCount
         End If
   End Select
   
End Sub

Private Sub txtarq_KeyDown(KeyCode As Integer, Shift As Integer)
   Dim clinhaarquivo As String, carquivo As String
   Dim filenumber, wlinha, wvalor
   If KeyCode = vbKeyReturn Then
      Frame3.Visible = False
      If wrec = True Then
         If wbccaixa = False Then
            recebearqbrad
         Else
            recebearqcaixa
         End If
      Else
         If wdiv <> True Then
            If wbccaixa = False Then
               enviadadosbrad
            Else
               enviadadoscaixa
            End If
         Else
            If wbccaixa = False Then
               enviadadosdivbrad
            Else
               enviadadosdivcaixa
            End If
         End If
      End If
   ElseIf KeyCode = vbKeyEscape Then
      Frame3.Visible = False
   End If
End Sub

Private Sub txtcodmov_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      BancoSQL.Execute "delete from arqmov where codmov = '" & txtcodmov & "'"
   ElseIf KeyCode = vbKeyEscape Then
      txtcodmov = ""
      txtcodmov.Visible = False
   End If
End Sub

Private Sub txtsenha_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If txtsenha <> "" Then
         wcaixa = EncryptINI$(txtsenha, "SamplePassword")
         fechacaixa
         tbcaixa.Open "select * from pesqcaixa ('" & wcaixa & "')", BancoSQL
         If tbcaixa.EOF Then
            If Format(Trim(txtsenha), ">") = "MARACH" Then
               entrei = True
               Frame1.Visible = False
            Else
               MsgBox "Caixa não está cadastrado", , "Atenção"
               txtsenha = ""
               txtsenha.SetFocus
               i = i + 1
               If i = 3 Then
                  MsgBox "Você tentou 3 vezes, e não acertou a senha", , "Atenção"
                  Frame1.Visible = False
               End If
               Exit Sub
            End If
         Else
            wnome = Format(tbcaixa!nome, ">")
            wsenha = Format(tbcaixa!caixa, ">")
            entrei = True
            Frame1.Visible = False
         End If
         mnucad.Enabled = True
         mnucons.Enabled = True
         mnumovimento.Enabled = True
         mnurelat.Enabled = True
         mnuimpcart.Enabled = True
         mnudebaut.Enabled = True
         'If txtsenha = "230665" Then mnuarruma.Visible = True
      Else
         Frame1.Visible = False
      End If
   ElseIf KeyCode = vbKeyEscape Then
      Frame1.Visible = False
   End If
End Sub

Private Sub fechacaixa()
   On Error GoTo sai
   tbcaixa.Close
sai:
End Sub

Private Sub fechamensal()
   On Error GoTo sai
   tbmensal.Close
sai:
End Sub

Private Sub fechaseqbrad()
   On Error GoTo sai
   tbseqbrad.Close
sai:
End Sub

Private Sub fechaarqbanco()
   On Error GoTo sai
   tbarqbanco.Close
sai:
End Sub

Private Sub fechasocios()
   On Error GoTo sai
   tbsocios.Close
sai:
End Sub

Private Sub fechasocios1()
   On Error GoTo sai
   tbsocios1.Close
sai:
End Sub

Private Sub fechamenscarn()
   On Error GoTo sai
   tbmenscarn.Close
sai:
End Sub

Private Sub fechamenscarn_1()
   On Error GoTo sai
   tbmenscarn_1.Close
sai:
End Sub

Private Sub fechadivida()
   On Error GoTo sai
   tbdivida.Close
sai:
End Sub

Private Sub fechadivida_1()
   On Error GoTo sai
   tbdivida_1.Close
sai:
End Sub

Private Sub fechamovim()
   On Error GoTo sai
   tbmovim.Close
sai:
End Sub

Private Sub fechamovim_1()
   On Error GoTo sai
   tbmovim_1.Close
sai:
End Sub

Private Sub fechamenstit()
   On Error GoTo sai
   tbmenstit.Close
sai:
End Sub

Private Sub fechamenstit_1()
   On Error GoTo sai
   tbmenstit_1.Close
sai:
End Sub

Private Sub fechasemcart()
   On Error GoTo sai
   tbsemcart.Close
sai:
End Sub

Private Sub fechasemcart_sum()
   On Error GoTo sai
   tbsemcart_sum.Close
sai:
End Sub

Private Sub recebearqbrad()
   Dim clinhaarquivo As String, carquivo As String
   Dim filenumber, wlinha, wvalor
   cmdlg1.InitDir = App.Path
   cmdlg1.Filter = "Todos " & "Arqs. (*.*)|*.*"
   cmdlg1.FilterIndex = 1
   cmdlg1.Flags = cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNExplorer
   cmdlg1.CancelError = True
   On Error Resume Next
   cmdlg1.ShowOpen
   If Err.Number = cdlCancel Then
      Exit Sub
   ElseIf Err.Number <> 0 Then
      MsgBox "Erro " & Format$(Err.Number) & " ao selecionar o arquivo." & vbCrLf & Err.Description
      Exit Sub
   End If
   On Error GoTo 0
   carquivo = cmdlg1.FileName
   'carquivo = Dir("fichas.txt")
   If (carquivo <> "") Then
      Open carquivo For Input As #1
      Do While Not EOF(1)
         Line Input #1, clinhaarquivo
         If Mid(clinhaarquivo, 1, 1) = "B" Then
            fechaarqbanco
            tbarqbanco.Open "select * from arqbanco " _
               & "where codsoc = '" & CDbl(Trim(Mid(clinhaarquivo, 2, 25))) & "'", BancoSQL
            If tbarqbanco.EOF Then
               BancoSQL.Execute "insert into arqbanco (codsoc, agdeb, codpesban) " _
                        & "values (" & CDbl(Trim(Mid(clinhaarquivo, 2, 25))) & ", " _
                        & "'" & Mid(clinhaarquivo, 27, 4) & "', " _
                        & "'" & Mid(clinhaarquivo, 31, 14) & "')"
            End If
         End If
      Loop
      Close #1
   End If
End Sub

Private Sub recebearqcaixa()
   Dim clinhaarquivo As String, carquivo As String
   Dim filenumber, wlinha, wvalor
   cmdlg1.InitDir = App.Path
   cmdlg1.Filter = "Todos " & "Arqs. (*.*)|*.*"
   cmdlg1.FilterIndex = 1
   cmdlg1.Flags = cdlOFNFileMustExist + cdlOFNHideReadOnly + cdlOFNLongNames + cdlOFNExplorer
   cmdlg1.CancelError = True
   On Error Resume Next
   cmdlg1.ShowOpen
   If Err.Number = cdlCancel Then
      Exit Sub
   ElseIf Err.Number <> 0 Then
      MsgBox "Erro " & Format$(Err.Number) & " ao selecionar o arquivo." & vbCrLf & Err.Description
      Exit Sub
   End If
   On Error GoTo 0
   carquivo = cmdlg1.FileName
   'carquivo = Dir("fichas.txt")
   If (carquivo <> "") Then
      Open carquivo For Input As #1
      Do While Not EOF(1)
         Line Input #1, clinhaarquivo
         If Mid(clinhaarquivo, 1, 1) = "B" Then
            fechaarqbanco
            tbarqbanco.Open "select * from arqbancocaixa " _
               & "where codsoc = '" & CDbl(Trim(Mid(clinhaarquivo, 2, 25))) & "'", BancoSQL
            If tbarqbanco.EOF Then
               BancoSQL.Execute "insert into arqbanco (codsoc, agdeb, codpesban) " _
                        & "values (" & CDbl(Trim(Mid(clinhaarquivo, 2, 25))) & ", " _
                        & "'" & Mid(clinhaarquivo, 27, 4) & "', " _
                        & "'" & Mid(clinhaarquivo, 31, 14) & "')"
            End If
         End If
      Loop
      Close #1
   End If
End Sub

Private Sub enviadadosbrad()
   Dim clinhaarquivo As String, carquivo As String
   Dim filenumber, wlinha, wvalor
   txtarq.PromptInclude = False
   Open "countrybrad" + Trim(txtarq) + ".txt" For Output As #1
   txtarq.PromptInclude = True
   fechaseqbrad
   tbseqbrad.Open "select * from sequenciabrad", BancoSQL
   tbarqbanco.Open "select * from arqbanco order by codsoc", BancoSQL
   Print #1, "A102003               LINS COUNTRY CLUB   237BANCO BRADESCO      " + Format(Now, "yyyymmdd") + Format(tbseqbrad!arqrem, "000000") + "05DEBITO AUTOMATICO                                                    "
   wlinha = 1
   wvalor = 0
   Do While Not tbarqbanco.EOF
      fechamensal
      tbmensal.Open "select * from pesqmenscoddtrdeb ('" & CInt(Mid(tbarqbanco!codsoc, 1, 1)) & "', '" & Format(txtarq, "yyyy/mm/dd") & "')", BancoSQL
      If Not tbmensal.EOF Then
         fechasocios
         tbsocios.Open "select * from pesqsoccod ('" & Format(tbarqbanco!codsoc, "") & "')", BancoSQL
         If Not tbsocios.EOF Then
            If tbsocios!categoria = "15" Then
               Print #1, "E" + Format(tbarqbanco!codsoc, "") + "                    " + _
               Format(tbarqbanco!agdeb, "@@@@") + Format(tbarqbanco!codpesban, "@@@@@@@@@@@@@@") + _
               Format(txtarq, "yyyymmdd") + Format((tbmensal!vlr_desc * 0.5) * 100, "000000000000000") + "03" + _
               "                                                           X0000000000000000    0"
               wvalor = wvalor + (tbmensal!vlr_desc * 0.5)
            Else
               Print #1, "E" + Format(tbarqbanco!codsoc, "") + "                    " + _
               Format(tbarqbanco!agdeb, "@@@@") + Format(tbarqbanco!codpesban, "@@@@@@@@@@@@@@") + _
               Format(txtarq, "yyyymmdd") + Format(tbmensal!vlr_desc * 100, "000000000000000") + "03" + _
               "                                                           X0000000000000000    0"
               wvalor = wvalor + tbmensal!vlr_desc
            End If
            wlinha = wlinha + 1
         End If
      End If
      tbarqbanco.MoveNext
   Loop
   wlinha = wlinha + 1
   Print #1, "Z" + Format(wlinha, "000000") + Format(wvalor * 100, "00000000000000000") + Space(126)
   Close #1
   BancoSQL.Execute "update sequenciabrad set arqrem = arqrem + 1"
End Sub

Private Sub enviadadoscaixa()
   Dim clinhaarquivo As String, carquivo As String
   Dim filenumber, wlinha, wvalor
   Dim i
   txtarq.PromptInclude = False
   Open "countrycx" + Trim(txtarq) + ".txt" For Output As #1
   txtarq.PromptInclude = True
   fechaseqbrad
   tbseqbrad.Open "select * from sequenciacaixa", BancoSQL
   fechaarqbanco
   tbarqbanco.Open "select * from arqbancocaixa order by codsoc", BancoSQL
   Print #1, "A1210154110001        LINS COUNTRY CLUB   104CAIXA               " + Format(Now, "yyyymmdd") + Format(tbseqbrad!arqrem, "000000") + "04DEB AUTOMAT      4215003000003080PP                           000000 "
   wlinha = 1
   wvalor = 0
   i = 1
   Do While Not tbarqbanco.EOF
      fechamensal
      tbmensal.Open "select * from pesqmenscoddtrdeb ('" & CInt(Mid(tbarqbanco!codsoc, 1, 1)) & "', '" & Format(txtarq, "yyyy/mm/dd") & "')", BancoSQL
      If Not tbmensal.EOF Then
         fechasocios
         tbsocios.Open "select * from pesqsoccod ('" & Format(tbarqbanco!codsoc, "") & "')", BancoSQL
         If tbsocios!categoria = "15" Then
            Print #1, "E" + Format(tbarqbanco!codsoc, "") + "                    " + _
            Format(tbarqbanco!agdeb, "@@@@") + Mid(tbarqbanco!codpesban, 1, 12) + "  " + _
            Format(txtarq, "yyyymmdd") + Format((tbmensal!vlr_desc * 0.5) * 100, "000000000000000") + "03" + _
            "                                                            " + Format(i, "000000") + "        " + _
            Format(i, "000000") + "0"
            wvalor = wvalor + (tbmensal!vlr_desc * 0.5)
         Else
            Print #1, "E" + Format(tbarqbanco!codsoc, "") + "                    " + _
            Format(tbarqbanco!agdeb, "@@@@") + Mid(tbarqbanco!codpesban, 1, 12) + "  " + _
            Format(txtarq, "yyyymmdd") + Format(tbmensal!vlr_desc * 100, "000000000000000") + "03" + _
            "                                                            " + Format(i, "000000") + "        " + _
            Format(i, "000000") + "0"
            wvalor = wvalor + tbmensal!vlr_desc
         End If
         wlinha = wlinha + 1
      End If
      tbarqbanco.MoveNext
   Loop
   wlinha = wlinha + 1
   Print #1, "Z" + Format(wlinha, "000000") + Format(wvalor * 100, "00000000000000000") + Space(119) + Format(i + 1, "000000") + " "
   Close #1
   BancoSQL.Execute "update sequenciacaixa set arqrem = arqrem + 1"
End Sub

Private Sub enviadadosdivbrad()
   Dim clinhaarquivo As String, carquivo As String
   Dim filenumber, wlinha, wvalor
   txtarq.PromptInclude = False
   Open "countrydiv" + Trim(txtarq) + ".txt" For Output As #1
   txtarq.PromptInclude = True
   fechaseqbrad
   tbseqbrad.Open "select * from sequenciabrad", BancoSQL
   tbarqbanco.Open "select * from arqbancodiv order by codsoc", BancoSQL
   Print #1, "A102003               LINS COUNTRY CLUB   237BANCO BRADESCO      " + Format(Now, "yyyymmdd") + Format(tbseqbrad!arqrem, "000000") + "05DEBITO AUTOMATICO                                                    "
   wlinha = 1
   wvalor = 0
   Do While Not tbarqbanco.EOF
      fechadivida
      tbdivida.Open "select * from pesqdivcodsocdtv ('" & CInt(tbarqbanco!codsoc) & "', '" & Format(txtarq, "yyyy/mm/dd") & "')", BancoSQL
      If Not tbdivida.EOF Then
         fechasocios
         tbsocios.Open "select * from pesqsoccod ('" & Format(tbarqbanco!codsoc, "") & "')", BancoSQL
         Print #1, "E" + Format(tbarqbanco!codsoc, "") + "                    " + _
         Format(tbarqbanco!agdeb, "@@@@") + Format(tbarqbanco!codpesban, "@@@@@@@@@@@@@@") + _
         Format(txtarq, "yyyymmdd") + Format(tbdivida!Valor * 100, "000000000000000") + "03" + _
         "                                                           X0000000000000000    0"
         wvalor = wvalor + tbdivida!Valor
         wlinha = wlinha + 1
      End If
      tbarqbanco.MoveNext
   Loop
   wlinha = wlinha + 1
   Print #1, "Z" + Format(wlinha, "000000") + Format(wvalor * 100, "00000000000000000") + Space(126)
   Close #1
   BancoSQL.Execute "update sequenciabrad set arqrem = arqrem + 1"
End Sub

Private Sub enviadadosdivcaixa()
   Dim clinhaarquivo As String, carquivo As String
   Dim filenumber, wlinha, wvalor
   txtarq.PromptInclude = False
   Open "countrydivcx" + Trim(txtarq) + ".txt" For Output As #1
   txtarq.PromptInclude = True
   fechaseqbrad
   tbseqbrad.Open "select * from sequenciacaixa", BancoSQL
   tbarqbanco.Open "select * from arqbancodiv order by codsoc", BancoSQL
   Print #1, "A1210154110001        LINS COUNTRY CLUB   104CAIXA               " + Format(Now, "yyyymmdd") + Format(tbseqbrad!arqrem, "000000") + "04DEB AUTOMAT      4215003000003080PP                           000000 "
   wlinha = 1
   wvalor = 0
   Do While Not tbarqbanco.EOF
      fechadivida
      tbdivida.Open "select * from pesqdivcodsocdtv ('" & CInt(tbarqbanco!codsoc) & "', '" & Format(txtarq, "yyyy/mm/dd") & "')", BancoSQL
      If Not tbdivida.EOF Then
         fechasocios
         tbsocios.Open "select * from pesqsoccod ('" & Format(tbarqbanco!codsoc, "") & "')", BancoSQL
         Print #1, "E" + Format(tbarqbanco!codsoc, "") + "                    " + _
         Format(tbarqbanco!agdeb, "@@@@") + Mid(tbarqbanco!codpesban, 1, 12) + "  " + _
         Format(txtarq, "yyyymmdd") + Format(tbdivida!Valor * 100, "000000000000000") + "03" + _
         "                                                            " + Format(i, "000000") + "        " + _
         Format(i, "000000") + "0"
         wvalor = wvalor + tbdivida!Valor
         wlinha = wlinha + 1
      End If
      tbarqbanco.MoveNext
   Loop
   wlinha = wlinha + 1
   Print #1, "Z" + Format(wlinha, "000000") + Format(wvalor * 100, "00000000000000000") + Space(119) + Format(i + 1, "000000") + " "
   Close #1
   BancoSQL.Execute "update sequenciacaixa set arqrem = arqrem + 1"
End Sub
