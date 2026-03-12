VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{D2618305-B2BB-11D2-925E-444553540000}#1.5#0"; "ReportX.ocx"
Begin VB.Form frmbolmens 
   Caption         =   "Boleto de mensalidade"
   ClientHeight    =   3915
   ClientLeft      =   7815
   ClientTop       =   2640
   ClientWidth     =   5985
   LinkTopic       =   "Form1"
   ScaleHeight     =   6.906
   ScaleMode       =   7  'Centimeter
   ScaleWidth      =   10.557
   Begin VB.CommandButton btngerqrcode 
      Caption         =   "GERAR QRCODE"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3060
      TabIndex        =   219
      Top             =   2310
      Visible         =   0   'False
      Width           =   2010
   End
   Begin VB.CommandButton btngerboletos 
      Caption         =   "IMPRIMIR BOLETOS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1920
      TabIndex        =   218
      Top             =   2910
      Width           =   2010
   End
   Begin VB.PictureBox Picture1 
      Height          =   5115
      Left            =   7140
      Picture         =   "frmbolmens.frx":0000
      ScaleHeight     =   5055
      ScaleWidth      =   10350
      TabIndex        =   217
      Top             =   5340
      Visible         =   0   'False
      Width           =   10410
   End
   Begin ReportX.ReportSection rptdetboleto 
      Height          =   16320
      Left            =   6195
      Top             =   165
      Visible         =   0   'False
      Width           =   12000
      _ExtentX        =   21167
      _ExtentY        =   28787
      Begin ReportX.ReportField ReportField26 
         Height          =   420
         Left            =   2460
         TabIndex        =   208
         Top             =   4740
         Width           =   6150
         _ExtentX        =   10848
         _ExtentY        =   741
         Campo           =   "barra11"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   18.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField27 
         Height          =   420
         Left            =   2460
         TabIndex        =   209
         Top             =   5055
         Width           =   6150
         _ExtentX        =   10848
         _ExtentY        =   741
         Campo           =   "barra21"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   18.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField72 
         Height          =   420
         Left            =   2460
         TabIndex        =   49
         Top             =   15435
         Width           =   6150
         _ExtentX        =   10848
         _ExtentY        =   741
         Campo           =   "barra13"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   18.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField73 
         Height          =   420
         Left            =   2460
         TabIndex        =   56
         Top             =   15750
         Width           =   6150
         _ExtentX        =   10848
         _ExtentY        =   741
         Campo           =   "barra23"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   18.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField3 
         Height          =   195
         Left            =   9555
         TabIndex        =   5
         Top             =   945
         Width           =   1725
         _ExtentX        =   3043
         _ExtentY        =   344
         Campo           =   "dtvcto1"
         Formato         =   "Short Date"
         Caption         =   ""
         TipoCampo       =   2
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField36 
         Height          =   195
         Left            =   135
         TabIndex        =   6
         Top             =   6945
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   344
         Campo           =   "dtvcto2"
         Formato         =   "Short Date"
         Caption         =   ""
         TipoCampo       =   2
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField71 
         Height          =   165
         Left            =   105
         TabIndex        =   7
         Top             =   15780
         Width           =   1785
         _ExtentX        =   3149
         _ExtentY        =   291
         Campo           =   "formando3"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField34 
         Height          =   165
         Left            =   135
         TabIndex        =   8
         Top             =   10425
         Width           =   1770
         _ExtentX        =   3122
         _ExtentY        =   291
         Campo           =   "formando2"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField21 
         Height          =   195
         Left            =   3105
         TabIndex        =   9
         Top             =   3900
         Width           =   4980
         _ExtentX        =   8784
         _ExtentY        =   344
         Campo           =   "socio1"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField23 
         Height          =   195
         Left            =   3105
         TabIndex        =   10
         Top             =   4140
         Width           =   4980
         _ExtentX        =   8784
         _ExtentY        =   344
         Campo           =   "endres1"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField24 
         Height          =   195
         Left            =   3105
         TabIndex        =   11
         Top             =   4380
         Width           =   4980
         _ExtentX        =   8784
         _ExtentY        =   344
         Campo           =   "cidade1"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField22 
         Height          =   195
         Left            =   8925
         TabIndex        =   12
         Top             =   4185
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   344
         Campo           =   "cpf1"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField10 
         Height          =   195
         Left            =   10140
         TabIndex        =   13
         Top             =   1350
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   344
         Campo           =   "agcodced1"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField12 
         Height          =   195
         Left            =   9435
         TabIndex        =   14
         Top             =   1740
         Width           =   1860
         _ExtentX        =   3281
         _ExtentY        =   344
         Campo           =   "nossonumero1"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField15 
         Height          =   195
         Left            =   9900
         TabIndex        =   15
         Top             =   2130
         Width           =   1380
         _ExtentX        =   2434
         _ExtentY        =   344
         Campo           =   "valordoc1"
         Formato         =   "Fixed"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField17 
         Height          =   195
         Left            =   2940
         TabIndex        =   16
         Top             =   2595
         Width           =   5145
         _ExtentX        =   9075
         _ExtentY        =   344
         Campo           =   "mensagem1"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField14 
         Height          =   165
         Left            =   4155
         TabIndex        =   17
         Top             =   2100
         Width           =   330
         _ExtentX        =   582
         _ExtentY        =   291
         Campo           =   "carteira1"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField2 
         Height          =   165
         Left            =   4335
         TabIndex        =   18
         Top             =   1740
         Width           =   780
         _ExtentX        =   1376
         _ExtentY        =   291
         Campo           =   "numero1"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField18 
         Height          =   195
         Left            =   2940
         TabIndex        =   19
         Top             =   2850
         Width           =   5145
         _ExtentX        =   9075
         _ExtentY        =   344
         Campo           =   "mensagem2"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField19 
         Height          =   195
         Left            =   2940
         TabIndex        =   20
         Top             =   3105
         Width           =   5145
         _ExtentX        =   9075
         _ExtentY        =   344
         Campo           =   "mensagem3"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField20 
         Height          =   195
         Left            =   2940
         TabIndex        =   21
         Top             =   3360
         Width           =   5145
         _ExtentX        =   9075
         _ExtentY        =   344
         Campo           =   "mensagem4"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField6 
         Height          =   210
         Left            =   6555
         TabIndex        =   22
         Top             =   465
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   370
         Campo           =   "bloco2"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField7 
         Height          =   210
         Left            =   7740
         TabIndex        =   23
         Top             =   465
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   370
         Campo           =   "bloco3"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField8 
         Height          =   210
         Left            =   8955
         TabIndex        =   24
         Top             =   465
         Width           =   165
         _ExtentX        =   291
         _ExtentY        =   370
         Campo           =   "digitao1"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField9 
         Height          =   210
         Left            =   9180
         TabIndex        =   25
         Top             =   465
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   370
         Campo           =   "bloco4"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField5 
         Height          =   210
         Left            =   5430
         TabIndex        =   26
         Top             =   465
         Width           =   1065
         _ExtentX        =   1879
         _ExtentY        =   370
         Campo           =   "bloco1"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField49 
         Height          =   420
         Left            =   2460
         TabIndex        =   27
         Top             =   10095
         Width           =   6150
         _ExtentX        =   10848
         _ExtentY        =   741
         Campo           =   "barra12"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   18.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField102 
         Height          =   165
         Left            =   3300
         TabIndex        =   28
         Top             =   6675
         Width           =   5115
         _ExtentX        =   9022
         _ExtentY        =   291
         Caption         =   "LINS COUNTRY CLUB"
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField35 
         Height          =   195
         Left            =   9720
         TabIndex        =   29
         Top             =   6345
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   344
         Campo           =   "dtvcto2"
         Formato         =   "Short Date"
         Caption         =   ""
         TipoCampo       =   2
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField30 
         Height          =   195
         Left            =   3150
         TabIndex        =   30
         Top             =   9255
         Width           =   4980
         _ExtentX        =   8784
         _ExtentY        =   344
         Campo           =   "socio2"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField32 
         Height          =   195
         Left            =   3150
         TabIndex        =   31
         Top             =   9495
         Width           =   4980
         _ExtentX        =   8784
         _ExtentY        =   344
         Campo           =   "endres2"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField33 
         Height          =   195
         Left            =   3150
         TabIndex        =   32
         Top             =   9735
         Width           =   4980
         _ExtentX        =   8784
         _ExtentY        =   344
         Campo           =   "cidade2"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField31 
         Height          =   195
         Left            =   8910
         TabIndex        =   33
         Top             =   9540
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   344
         Campo           =   "cpf2"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField50 
         Height          =   420
         Left            =   2460
         TabIndex        =   34
         Top             =   10410
         Width           =   6150
         _ExtentX        =   10848
         _ExtentY        =   741
         Campo           =   "barra22"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   18.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField42 
         Height          =   195
         Left            =   10140
         TabIndex        =   35
         Top             =   6735
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   344
         Campo           =   "agcodced2"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField44 
         Height          =   195
         Left            =   9420
         TabIndex        =   36
         Top             =   7110
         Width           =   1860
         _ExtentX        =   3281
         _ExtentY        =   344
         Campo           =   "nossonumero2"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField47 
         Height          =   195
         Left            =   9900
         TabIndex        =   37
         Top             =   7485
         Width           =   1380
         _ExtentX        =   2434
         _ExtentY        =   344
         Campo           =   "valordoc2"
         Formato         =   "Fixed"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField74 
         Height          =   195
         Left            =   3045
         TabIndex        =   38
         Top             =   7935
         Width           =   5145
         _ExtentX        =   9075
         _ExtentY        =   344
         Campo           =   "mensagem5"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField46 
         Height          =   195
         Left            =   4185
         TabIndex        =   39
         Top             =   7470
         Width           =   330
         _ExtentX        =   582
         _ExtentY        =   344
         Campo           =   "carteira2"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField29 
         Height          =   165
         Left            =   4305
         TabIndex        =   40
         Top             =   7110
         Width           =   780
         _ExtentX        =   1376
         _ExtentY        =   291
         Campo           =   "numero2"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField75 
         Height          =   195
         Left            =   3045
         TabIndex        =   41
         Top             =   8190
         Width           =   5145
         _ExtentX        =   9075
         _ExtentY        =   344
         Campo           =   "mensagem6"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField76 
         Height          =   195
         Left            =   3045
         TabIndex        =   42
         Top             =   8445
         Width           =   5145
         _ExtentX        =   9075
         _ExtentY        =   344
         Campo           =   "mensagem7"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField77 
         Height          =   195
         Left            =   3045
         TabIndex        =   43
         Top             =   8700
         Width           =   5145
         _ExtentX        =   9075
         _ExtentY        =   344
         Campo           =   "mensagem8"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField38 
         Height          =   210
         Left            =   6930
         TabIndex        =   44
         Top             =   5850
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   370
         Campo           =   "bloco6"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField39 
         Height          =   210
         Left            =   8115
         TabIndex        =   45
         Top             =   5850
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   370
         Campo           =   "bloco7"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField40 
         Height          =   210
         Left            =   9330
         TabIndex        =   46
         Top             =   5850
         Width           =   165
         _ExtentX        =   291
         _ExtentY        =   370
         Campo           =   "digitao2"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField41 
         Height          =   210
         Left            =   9555
         TabIndex        =   47
         Top             =   5850
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   370
         Campo           =   "bloco8"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField37 
         Height          =   210
         Left            =   5805
         TabIndex        =   48
         Top             =   5850
         Width           =   1065
         _ExtentX        =   1879
         _ExtentY        =   370
         Campo           =   "bloco5"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField1030 
         Height          =   165
         Left            =   3285
         TabIndex        =   50
         Top             =   12015
         Width           =   5115
         _ExtentX        =   9022
         _ExtentY        =   291
         Caption         =   "LINS COUNTRY CLUB"
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField53 
         Height          =   195
         Left            =   9720
         TabIndex        =   51
         Top             =   11670
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   344
         Campo           =   "dtvcto3"
         Formato         =   "Short Date"
         Caption         =   ""
         TipoCampo       =   2
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField67 
         Height          =   195
         Left            =   3000
         TabIndex        =   52
         Top             =   14595
         Width           =   4980
         _ExtentX        =   8784
         _ExtentY        =   344
         Campo           =   "socio3"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField69 
         Height          =   195
         Left            =   3000
         TabIndex        =   53
         Top             =   14835
         Width           =   4980
         _ExtentX        =   8784
         _ExtentY        =   344
         Campo           =   "endres3"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField70 
         Height          =   195
         Left            =   3000
         TabIndex        =   54
         Top             =   15075
         Width           =   4980
         _ExtentX        =   8784
         _ExtentY        =   344
         Campo           =   "cidade3"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField68 
         Height          =   195
         Left            =   8760
         TabIndex        =   55
         Top             =   14880
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   344
         Campo           =   "cpf3"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField60 
         Height          =   195
         Left            =   10140
         TabIndex        =   57
         Top             =   12060
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   344
         Campo           =   "agcodced3"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField62 
         Height          =   195
         Left            =   9420
         TabIndex        =   58
         Top             =   12450
         Width           =   1860
         _ExtentX        =   3281
         _ExtentY        =   344
         Campo           =   "nossonumero3"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField65 
         Height          =   195
         Left            =   9900
         TabIndex        =   59
         Top             =   12810
         Width           =   1380
         _ExtentX        =   2434
         _ExtentY        =   344
         Campo           =   "valordoc3"
         Formato         =   "Fixed"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField78 
         Height          =   195
         Left            =   3030
         TabIndex        =   60
         Top             =   13290
         Width           =   5145
         _ExtentX        =   9075
         _ExtentY        =   344
         Campo           =   "mensagem9"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField64 
         Height          =   195
         Left            =   4140
         TabIndex        =   61
         Top             =   12810
         Width           =   330
         _ExtentX        =   582
         _ExtentY        =   344
         Campo           =   "carteira3"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField52 
         Height          =   195
         Left            =   4335
         TabIndex        =   62
         Top             =   12435
         Width           =   780
         _ExtentX        =   1376
         _ExtentY        =   344
         Campo           =   "numero3"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField79 
         Height          =   195
         Left            =   3030
         TabIndex        =   63
         Top             =   13545
         Width           =   5145
         _ExtentX        =   9075
         _ExtentY        =   344
         Campo           =   "mensagem10"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField80 
         Height          =   195
         Left            =   3030
         TabIndex        =   64
         Top             =   13800
         Width           =   5145
         _ExtentX        =   9075
         _ExtentY        =   344
         Campo           =   "mensagem11"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField81 
         Height          =   195
         Left            =   3030
         TabIndex        =   65
         Top             =   14055
         Width           =   5145
         _ExtentX        =   9075
         _ExtentY        =   344
         Campo           =   "mensagem12"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField56 
         Height          =   210
         Left            =   6825
         TabIndex        =   66
         Top             =   11220
         Width           =   1125
         _ExtentX        =   1984
         _ExtentY        =   370
         Campo           =   "bloco10"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField57 
         Height          =   210
         Left            =   8010
         TabIndex        =   67
         Top             =   11220
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   370
         Campo           =   "bloco11"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField58 
         Height          =   210
         Left            =   9225
         TabIndex        =   68
         Top             =   11220
         Width           =   165
         _ExtentX        =   291
         _ExtentY        =   370
         Campo           =   "digitao3"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField59 
         Height          =   210
         Left            =   9450
         TabIndex        =   69
         Top             =   11220
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   370
         Campo           =   "bloco12"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField55 
         Height          =   210
         Left            =   5700
         TabIndex        =   70
         Top             =   11220
         Width           =   1065
         _ExtentX        =   1879
         _ExtentY        =   370
         Campo           =   "bloco9"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField11 
         Height          =   195
         Left            =   180
         TabIndex        =   71
         Top             =   1965
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   344
         Campo           =   "agcodced1"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField13 
         Height          =   195
         Left            =   120
         TabIndex        =   72
         Top             =   2355
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   344
         Campo           =   "nossonumero1"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField16 
         Height          =   195
         Left            =   150
         TabIndex        =   73
         Top             =   2745
         Width           =   1380
         _ExtentX        =   2434
         _ExtentY        =   344
         Campo           =   "valordoc1"
         Formato         =   "Fixed"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField25 
         Height          =   165
         Left            =   105
         TabIndex        =   74
         Top             =   5070
         Width           =   1755
         _ExtentX        =   3096
         _ExtentY        =   291
         Campo           =   "formando1"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField28 
         Height          =   195
         Left            =   1080
         TabIndex        =   75
         Top             =   6540
         Width           =   780
         _ExtentX        =   1376
         _ExtentY        =   344
         Campo           =   "numero2"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField43 
         Height          =   195
         Left            =   135
         TabIndex        =   76
         Top             =   7335
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   344
         Campo           =   "agcodced2"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField45 
         Height          =   195
         Left            =   105
         TabIndex        =   77
         Top             =   7725
         Width           =   1755
         _ExtentX        =   3096
         _ExtentY        =   344
         Campo           =   "nossonumero2"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField48 
         Height          =   195
         Left            =   150
         TabIndex        =   78
         Top             =   8100
         Width           =   1380
         _ExtentX        =   2434
         _ExtentY        =   344
         Campo           =   "valordoc2"
         Formato         =   "Fixed"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField51 
         Height          =   195
         Left            =   1080
         TabIndex        =   79
         Top             =   11865
         Width           =   780
         _ExtentX        =   1376
         _ExtentY        =   344
         Campo           =   "numero3"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField54 
         Height          =   195
         Left            =   90
         TabIndex        =   80
         Top             =   12315
         Width           =   1770
         _ExtentX        =   3122
         _ExtentY        =   344
         Campo           =   "dtvcto3"
         Formato         =   "Short Date"
         Caption         =   ""
         TipoCampo       =   2
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField61 
         Height          =   195
         Left            =   90
         TabIndex        =   81
         Top             =   12690
         Width           =   1140
         _ExtentX        =   2011
         _ExtentY        =   344
         Campo           =   "agcodced3"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField63 
         Height          =   195
         Left            =   90
         TabIndex        =   82
         Top             =   13065
         Width           =   1770
         _ExtentX        =   3122
         _ExtentY        =   344
         Campo           =   "nossonumero3"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField66 
         Height          =   195
         Left            =   90
         TabIndex        =   83
         Top             =   13440
         Width           =   1380
         _ExtentX        =   2434
         _ExtentY        =   344
         Campo           =   "valordoc3"
         Formato         =   "Fixed"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField4 
         Height          =   195
         Left            =   150
         TabIndex        =   84
         Top             =   1575
         Width           =   1710
         _ExtentX        =   3016
         _ExtentY        =   344
         Campo           =   "dtvcto1"
         Formato         =   "Short Date"
         Caption         =   ""
         TipoCampo       =   2
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField1028 
         Height          =   165
         Left            =   3285
         TabIndex        =   85
         Top             =   1305
         Width           =   5115
         _ExtentX        =   9022
         _ExtentY        =   291
         Caption         =   "LINS COUNTRY CLUB"
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField1 
         Height          =   195
         Left            =   1065
         TabIndex        =   86
         Top             =   1185
         Width           =   780
         _ExtentX        =   1376
         _ExtentY        =   344
         Campo           =   "numero1"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField1074 
         Height          =   165
         Left            =   3000
         TabIndex        =   214
         Top             =   945
         Width           =   6150
         _ExtentX        =   10848
         _ExtentY        =   291
         Caption         =   "Pagável em qualquer banco até o vencimento. Após atualize o boleto no site bb.com.br"
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField1075 
         Height          =   165
         Left            =   3030
         TabIndex        =   215
         Top             =   6315
         Width           =   6150
         _ExtentX        =   10848
         _ExtentY        =   291
         Caption         =   "Pagável em qualquer banco até o vencimento. Após atualize o boleto no site bb.com.br"
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField1076 
         Height          =   165
         Left            =   3060
         TabIndex        =   216
         Top             =   11670
         Width           =   6150
         _ExtentX        =   10848
         _ExtentY        =   291
         Caption         =   "Pagável em qualquer banco até o vencimento. Após atualize o boleto no site bb.com.br"
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin VB.Label lbldtdoc2 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   135
         Left            =   2400
         TabIndex        =   206
         Top             =   12465
         Width           =   1035
      End
      Begin VB.Label lbldtproc2 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   165
         Left            =   8220
         TabIndex        =   205
         Top             =   12465
         Width           =   1170
      End
      Begin VB.Label lbldtproc1 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   165
         Left            =   8190
         TabIndex        =   204
         Top             =   7125
         Width           =   1200
      End
      Begin VB.Label lbldtproc 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   165
         Left            =   8220
         TabIndex        =   203
         Top             =   1740
         Width           =   1155
      End
      Begin VB.Label lbldtdoc 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   135
         Left            =   2280
         TabIndex        =   202
         Top             =   1755
         Width           =   1035
      End
      Begin VB.Label lbldtdoc1 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   135
         Left            =   2340
         TabIndex        =   201
         Top             =   7140
         Width           =   1170
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Local de Pagamento"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   2145
         TabIndex        =   200
         Top             =   795
         Width           =   1350
      End
      Begin VB.Label Label6 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Cedente"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   2130
         TabIndex        =   199
         Top             =   1170
         Width           =   570
      End
      Begin VB.Label Label8 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Dt. Emissão"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   2160
         TabIndex        =   198
         Top             =   1560
         Width           =   825
      End
      Begin VB.Label Label10 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Uso do Banco"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   2175
         TabIndex        =   197
         Top             =   1935
         Width           =   975
      End
      Begin VB.Label Label11 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Texto de responsabilidade do cedente"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   2175
         TabIndex        =   196
         Top             =   2340
         Width           =   2610
      End
      Begin VB.Label Label14 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Sacado:"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   2190
         TabIndex        =   195
         Top             =   3915
         Width           =   555
      End
      Begin VB.Label Label19 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Avalista:"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   2175
         TabIndex        =   194
         Top             =   4410
         Width           =   630
      End
      Begin VB.Label Label20 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Ficha de Compensação"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9300
         TabIndex        =   193
         Top             =   4785
         Width           =   1560
      End
      Begin VB.Label Label21 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Autenticação no verso"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9285
         TabIndex        =   192
         Top             =   5040
         Width           =   1545
      End
      Begin VB.Label Label22 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Vl. Cobrado"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9495
         TabIndex        =   191
         Top             =   3870
         Width           =   870
      End
      Begin VB.Label Label23 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Outros Acres."
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9495
         TabIndex        =   190
         Top             =   3480
         Width           =   975
      End
      Begin VB.Label Label25 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Mora/Multa"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9480
         TabIndex        =   189
         Top             =   3120
         Width           =   825
      End
      Begin VB.Label Label26 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Outras Deduc/Abat."
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9495
         TabIndex        =   188
         Top             =   2745
         Width           =   1380
      End
      Begin VB.Label Label27 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Desconto"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9480
         TabIndex        =   187
         Top             =   2355
         Width           =   660
      End
      Begin VB.Label Label28 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Doc."
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9480
         TabIndex        =   186
         Top             =   1965
         Width           =   765
      End
      Begin VB.Label Label29 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nosso Numero"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9495
         TabIndex        =   185
         Top             =   1560
         Width           =   1005
      End
      Begin VB.Label Label30 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Ag/Cod.Cedente"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9480
         TabIndex        =   184
         Top             =   1185
         Width           =   1170
      End
      Begin VB.Label Label31 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Vencimento"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9465
         TabIndex        =   183
         Top             =   795
         Width           =   810
      End
      Begin VB.Label Label32 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nº Documento"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   3780
         TabIndex        =   182
         Top             =   1560
         Width           =   975
      End
      Begin VB.Label Label33 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Esp. Doc."
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   5685
         TabIndex        =   181
         Top             =   1560
         Width           =   675
      End
      Begin VB.Label Label34 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Aceite"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   6930
         TabIndex        =   180
         Top             =   1560
         Width           =   465
      End
      Begin VB.Label Label35 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Dt. Proc."
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   8220
         TabIndex        =   179
         Top             =   1575
         Width           =   615
      End
      Begin VB.Label Label36 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Carteira"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   3810
         TabIndex        =   178
         Top             =   1935
         Width           =   570
      End
      Begin VB.Label Label37 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Esp.Moeda"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   5040
         TabIndex        =   177
         Top             =   1950
         Width           =   780
      End
      Begin VB.Label Label38 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Qtde. Moeda"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   6075
         TabIndex        =   176
         Top             =   1950
         Width           =   900
      End
      Begin VB.Label Label39 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Moeda"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   7860
         TabIndex        =   175
         Top             =   1950
         Width           =   915
      End
      Begin VB.Label Label40 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Avalista:"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   2175
         TabIndex        =   174
         Top             =   9780
         Width           =   630
      End
      Begin VB.Label Label42 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Sacado:"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   2190
         TabIndex        =   173
         Top             =   9285
         Width           =   555
      End
      Begin VB.Label Label43 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Texto de responsabilidade do cedente"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   2175
         TabIndex        =   172
         Top             =   7710
         Width           =   2610
      End
      Begin VB.Label Label44 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Uso do Banco"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   2175
         TabIndex        =   171
         Top             =   7305
         Width           =   975
      End
      Begin VB.Label Label45 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Dt. Emissão"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   2160
         TabIndex        =   170
         Top             =   6930
         Width           =   825
      End
      Begin VB.Label Label46 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Cedente"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   2130
         TabIndex        =   169
         Top             =   6540
         Width           =   570
      End
      Begin VB.Label Label48 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Local de Pagamento"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   2145
         TabIndex        =   168
         Top             =   6165
         Width           =   1350
      End
      Begin VB.Label Label49 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Ficha de Compensação"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9300
         TabIndex        =   167
         Top             =   10155
         Width           =   1560
      End
      Begin VB.Label Label50 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Autenticação no verso"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9285
         TabIndex        =   166
         Top             =   10410
         Width           =   1545
      End
      Begin VB.Label Label51 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Vl. Cobrado"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9495
         TabIndex        =   165
         Top             =   9240
         Width           =   870
      End
      Begin VB.Label Label53 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Outros Acres."
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9495
         TabIndex        =   164
         Top             =   8850
         Width           =   975
      End
      Begin VB.Label Label54 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Mora/Multa"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9480
         TabIndex        =   163
         Top             =   8490
         Width           =   825
      End
      Begin VB.Label Label55 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Outras Deduc/Abat."
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9495
         TabIndex        =   162
         Top             =   8115
         Width           =   1380
      End
      Begin VB.Label Label56 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Desconto"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9480
         TabIndex        =   161
         Top             =   7725
         Width           =   660
      End
      Begin VB.Label Label57 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Doc."
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9480
         TabIndex        =   160
         Top             =   7335
         Width           =   765
      End
      Begin VB.Label Label58 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nosso Numero"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9495
         TabIndex        =   159
         Top             =   6930
         Width           =   1005
      End
      Begin VB.Label Label59 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Ag/Cod.Cedente"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9480
         TabIndex        =   158
         Top             =   6555
         Width           =   1170
      End
      Begin VB.Label Label60 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Vencimento"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9465
         TabIndex        =   157
         Top             =   6165
         Width           =   810
      End
      Begin VB.Label Label61 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nº Documento"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   3840
         TabIndex        =   156
         Top             =   6930
         Width           =   975
      End
      Begin VB.Label Label62 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Esp. Doc."
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   5700
         TabIndex        =   155
         Top             =   6930
         Width           =   675
      End
      Begin VB.Label Label64 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Aceite"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   6960
         TabIndex        =   154
         Top             =   6930
         Width           =   465
      End
      Begin VB.Label Label65 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Dt. Proc."
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   8220
         TabIndex        =   153
         Top             =   6945
         Width           =   615
      End
      Begin VB.Label Label66 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Carteira"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   3810
         TabIndex        =   152
         Top             =   7305
         Width           =   570
      End
      Begin VB.Label Label67 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Esp.Moeda"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   5115
         TabIndex        =   151
         Top             =   7320
         Width           =   780
      End
      Begin VB.Label Label68 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Qtde. Moeda"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   6150
         TabIndex        =   150
         Top             =   7320
         Width           =   900
      End
      Begin VB.Label Label69 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Moeda"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   7950
         TabIndex        =   149
         Top             =   7320
         Width           =   915
      End
      Begin VB.Label Label70 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Avalista:"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   2205
         TabIndex        =   148
         Top             =   15135
         Width           =   630
      End
      Begin VB.Label Label71 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Sacado:"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   2220
         TabIndex        =   147
         Top             =   14640
         Width           =   555
      End
      Begin VB.Label Label72 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Texto de responsabilidade do cedente"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   2205
         TabIndex        =   146
         Top             =   13065
         Width           =   2610
      End
      Begin VB.Label Label73 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Uso do Banco"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   2205
         TabIndex        =   145
         Top             =   12660
         Width           =   975
      End
      Begin VB.Label Label74 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Dt. Emissão"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   165
         Left            =   2190
         TabIndex        =   144
         Top             =   12285
         Width           =   900
      End
      Begin VB.Label Label75 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Cedente"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   165
         Left            =   2160
         TabIndex        =   143
         Top             =   11895
         Width           =   630
      End
      Begin VB.Label Label76 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Local de Pagamento"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   165
         Left            =   2175
         TabIndex        =   142
         Top             =   11520
         Width           =   1530
      End
      Begin VB.Label Label77 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Ficha de Compensação"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9330
         TabIndex        =   141
         Top             =   15510
         Width           =   1560
      End
      Begin VB.Label Label78 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Autenticação no verso"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9315
         TabIndex        =   140
         Top             =   15765
         Width           =   1545
      End
      Begin VB.Label Label79 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Vl. Cobrado"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9510
         TabIndex        =   139
         Top             =   14580
         Width           =   870
      End
      Begin VB.Label Label80 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Outros Acres."
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9510
         TabIndex        =   138
         Top             =   14190
         Width           =   975
      End
      Begin VB.Label Label81 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Mora/Multa"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9495
         TabIndex        =   137
         Top             =   13830
         Width           =   825
      End
      Begin VB.Label Label82 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Outras Deduc/Abat."
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9510
         TabIndex        =   136
         Top             =   13455
         Width           =   1380
      End
      Begin VB.Label Label83 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Desconto"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9495
         TabIndex        =   135
         Top             =   13065
         Width           =   660
      End
      Begin VB.Label Label84 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Doc."
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9495
         TabIndex        =   134
         Top             =   12675
         Width           =   765
      End
      Begin VB.Label Label85 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nosso Numero"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9510
         TabIndex        =   133
         Top             =   12270
         Width           =   1005
      End
      Begin VB.Label Label86 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Ag/Cod.Cedente"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9495
         TabIndex        =   132
         Top             =   11895
         Width           =   1170
      End
      Begin VB.Label Label87 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Vencimento"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   9480
         TabIndex        =   131
         Top             =   11505
         Width           =   810
      End
      Begin VB.Label Label88 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nº Documento"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   3870
         TabIndex        =   130
         Top             =   12285
         Width           =   975
      End
      Begin VB.Label Label89 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Esp. Doc."
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   5685
         TabIndex        =   129
         Top             =   12285
         Width           =   675
      End
      Begin VB.Label Label90 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Aceite"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   6960
         TabIndex        =   128
         Top             =   12285
         Width           =   465
      End
      Begin VB.Label Label91 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Dt. Proc."
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   8280
         TabIndex        =   127
         Top             =   12300
         Width           =   615
      End
      Begin VB.Label Label92 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Carteira"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   3795
         TabIndex        =   126
         Top             =   12660
         Width           =   570
      End
      Begin VB.Label Label93 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Esp.Moeda"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   5070
         TabIndex        =   125
         Top             =   12675
         Width           =   780
      End
      Begin VB.Label Label94 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Qtde. Moeda"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   6105
         TabIndex        =   124
         Top             =   12675
         Width           =   900
      End
      Begin VB.Label Label95 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Valor Moeda"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   7860
         TabIndex        =   123
         Top             =   12675
         Width           =   915
      End
      Begin VB.Label Label96 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "RECIBO DO SACADO"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   120
         TabIndex        =   122
         Top             =   855
         Width           =   1515
      End
      Begin VB.Label Label97 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nº Documento"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   120
         TabIndex        =   121
         Top             =   1020
         Width           =   975
      End
      Begin VB.Label Label98 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Vencimento"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   120
         TabIndex        =   120
         Top             =   1380
         Width           =   810
      End
      Begin VB.Label Label99 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Ag./Cod. Cedente"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   120
         TabIndex        =   119
         Top             =   1800
         Width           =   1260
      End
      Begin VB.Label Label100 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Mora/Multa"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   135
         TabIndex        =   118
         Top             =   3735
         Width           =   825
      End
      Begin VB.Label Label101 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Outras Deduc./Abat."
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   135
         TabIndex        =   117
         Top             =   3345
         Width           =   1425
      End
      Begin VB.Label Label102 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Desconto"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   120
         TabIndex        =   116
         Top             =   2970
         Width           =   660
      End
      Begin VB.Label Label103 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nosso Numero"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   120
         TabIndex        =   115
         Top             =   2190
         Width           =   1005
      End
      Begin VB.Label Label104 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Vl. Documento"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   120
         TabIndex        =   114
         Top             =   2565
         Width           =   1020
      End
      Begin VB.Label Label105 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Sacado"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   135
         TabIndex        =   113
         Top             =   4890
         Width           =   510
      End
      Begin VB.Label Label106 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Vl. Cobrado"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   135
         TabIndex        =   112
         Top             =   4515
         Width           =   870
      End
      Begin VB.Label Label107 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Outros Acres."
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   135
         TabIndex        =   111
         Top             =   4110
         Width           =   975
      End
      Begin VB.Label Label108 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "RECIBO DO SACADO"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   150
         TabIndex        =   110
         Top             =   6225
         Width           =   1515
      End
      Begin VB.Label Label109 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nº Documento"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   150
         TabIndex        =   109
         Top             =   6390
         Width           =   975
      End
      Begin VB.Label Label110 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Vencimento"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   150
         TabIndex        =   108
         Top             =   6750
         Width           =   810
      End
      Begin VB.Label Label111 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Ag./Cod. Cedente"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   150
         TabIndex        =   107
         Top             =   7170
         Width           =   1260
      End
      Begin VB.Label Label112 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Mora/Multa"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   165
         TabIndex        =   106
         Top             =   9105
         Width           =   825
      End
      Begin VB.Label Label113 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Outras Deduc./Abat."
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   165
         TabIndex        =   105
         Top             =   8715
         Width           =   1425
      End
      Begin VB.Label Label114 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Desconto"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   150
         TabIndex        =   104
         Top             =   8340
         Width           =   660
      End
      Begin VB.Label Label115 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nosso Numero"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   150
         TabIndex        =   103
         Top             =   7560
         Width           =   1005
      End
      Begin VB.Label Label116 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Vl. Documento"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   150
         TabIndex        =   102
         Top             =   7935
         Width           =   1020
      End
      Begin VB.Label Label117 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Sacado"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   165
         TabIndex        =   101
         Top             =   10260
         Width           =   510
      End
      Begin VB.Label Label118 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Vl. Cobrado"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   165
         TabIndex        =   100
         Top             =   9885
         Width           =   870
      End
      Begin VB.Label Label119 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Outros Acres."
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   165
         TabIndex        =   99
         Top             =   9480
         Width           =   975
      End
      Begin VB.Label Label4 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Outros Acres."
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   165
         TabIndex        =   98
         Top             =   14820
         Width           =   975
      End
      Begin VB.Label Label5 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Vl. Cobrado"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   165
         TabIndex        =   97
         Top             =   15225
         Width           =   870
      End
      Begin VB.Label Label7 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Sacado"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   165
         TabIndex        =   96
         Top             =   15600
         Width           =   510
      End
      Begin VB.Label Label9 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Vl. Documento"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   150
         TabIndex        =   95
         Top             =   13275
         Width           =   1020
      End
      Begin VB.Label Label12 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nosso Numero"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   150
         TabIndex        =   94
         Top             =   12900
         Width           =   1005
      End
      Begin VB.Label Label13 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Desconto"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   150
         TabIndex        =   93
         Top             =   13680
         Width           =   660
      End
      Begin VB.Label Label15 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Outras Deduc./Abat."
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   165
         TabIndex        =   92
         Top             =   14055
         Width           =   1425
      End
      Begin VB.Label Label16 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Mora/Multa"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   165
         TabIndex        =   91
         Top             =   14445
         Width           =   825
      End
      Begin VB.Label Label17 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Ag./Cod. Cedente"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   150
         TabIndex        =   90
         Top             =   12510
         Width           =   1260
      End
      Begin VB.Label Label18 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Vencimento"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   150
         TabIndex        =   89
         Top             =   12090
         Width           =   810
      End
      Begin VB.Label Label24 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Nº Documento"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   150
         TabIndex        =   88
         Top             =   11730
         Width           =   975
      End
      Begin VB.Label Label41 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "RECIBO DO SACADO"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   150
         Left            =   150
         TabIndex        =   87
         Top             =   11565
         Width           =   1515
      End
      Begin VB.Image Image5 
         Height          =   5295
         Left            =   60
         Picture         =   "frmbolmens.frx":7618
         Stretch         =   -1  'True
         Top             =   10980
         Width           =   11280
      End
      Begin VB.Image Image3 
         Height          =   5295
         Left            =   90
         Picture         =   "frmbolmens.frx":EC30
         Stretch         =   -1  'True
         Top             =   5640
         Width           =   11250
      End
      Begin VB.Image Image11 
         Height          =   5310
         Left            =   75
         Picture         =   "frmbolmens.frx":16248
         Stretch         =   -1  'True
         Top             =   270
         Width           =   11265
      End
   End
   Begin VB.CommandButton btngerrem 
      Caption         =   "GERAR REMESSA"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   795
      TabIndex        =   213
      Top             =   2310
      Width           =   2010
   End
   Begin VB.ComboBox cmbbanco 
      BackColor       =   &H00F9F9F9&
      ForeColor       =   &H00A05E03&
      Height          =   315
      ItemData        =   "frmbolmens.frx":1D860
      Left            =   1875
      List            =   "frmbolmens.frx":1D86D
      TabIndex        =   4
      Top             =   1785
      Width           =   2445
   End
   Begin ReportX.ReportMain rptboleto 
      Height          =   480
      Left            =   1125
      TabIndex        =   207
      Top             =   4620
      Visible         =   0   'False
      Width           =   480
      _ExtentX        =   847
      _ExtentY        =   847
      Pagina          =   9
      Divisao         =   0,5
      Regua           =   -1  'True
      Escala          =   7
      Titulo          =   "4"
      UserPapelAtual  =   0   'False
      Registrado      =   0   'False
   End
   Begin MSMask.MaskEdBox mskcodsocio 
      Height          =   300
      Left            =   1695
      TabIndex        =   0
      Top             =   855
      Width           =   1095
      _ExtentX        =   1931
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
   Begin MSMask.MaskEdBox mskcodsocio1 
      Height          =   300
      Left            =   1695
      TabIndex        =   2
      Top             =   1200
      Width           =   1095
      _ExtentX        =   1931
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
   Begin MSMask.MaskEdBox mskdtref 
      Height          =   300
      Left            =   2865
      TabIndex        =   1
      Top             =   855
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
   Begin MSMask.MaskEdBox mskdtref1 
      Height          =   300
      Left            =   2865
      TabIndex        =   3
      Top             =   1200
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
   Begin MSComDlg.CommonDialog cmdlg1 
      Left            =   405
      Top             =   5490
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Banco"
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
      Left            =   1875
      TabIndex        =   212
      Top             =   1575
      Width           =   555
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data início"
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
      Left            =   2865
      TabIndex        =   211
      Top             =   645
      Width           =   960
   End
   Begin VB.Label Label52 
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
      Left            =   1680
      TabIndex        =   210
      Top             =   645
      Width           =   945
   End
   Begin VB.Image Image1 
      Height          =   3870
      Left            =   0
      Picture         =   "frmbolmens.frx":1D897
      Stretch         =   -1  'True
      Top             =   0
      Width           =   5970
   End
End
Attribute VB_Name = "frmbolmens"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbseqbrad As New ADODB.Recordset
Dim tbseqsant As New ADODB.Recordset
Dim tbboletobb As New ADODB.Recordset
Dim tbsocios As New ADODB.Recordset
Dim tbmenscarn As New ADODB.Recordset
Dim tbmenscarn1 As New ADODB.Recordset
Dim tbmascara As New ADODB.Recordset
Dim tbmensal As New ADODB.Recordset
Dim i, j As Double
Dim wboleto, wbol1, wbol2, wbol3, filenumber
Dim wp As String * 1
Dim wsoma As Double, wresto As Double, wreg As Double
Dim passou As Boolean, passou1 As Boolean, passou2 As Boolean, passou3 As Boolean
Dim wnumero As Double, wnumero1 As Double
Dim wnnum, wlinha
Dim wnnumero As String * 43
Dim wnro As Integer, wcalc As Integer, wfatorvcto As Double
Dim wresto1 As Integer, wdigcob As Integer, wresto2 As Integer
Dim wrestold As Integer
Dim wbloco2 As String * 10
Dim wdoc As String * 5
Dim wnome As String * 40, wender As String * 40, wbairro As String * 15, _
    wcid As String * 15, wuf As String * 2
Dim mens1 As String * 50, mens2 As String * 50, mens3 As String * 50, mens4 As String * 50
Dim resultado
Dim resultado1
Dim wcampolivre

Private Sub btngerboletos_Click()
   If cmbbanco = "Santander" Then
      frmbolsant.Show
   End If
End Sub

Private Sub btngerqrcode_Click()
   Dim clinhaarquivo As String, carquivo As String
   Dim filenumber, wlinha, wvalor, wcodsoc, wboleto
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
         If Mid(clinhaarquivo, 14, 1) = "T" Then
            wcodsoc = Mid(clinhaarquivo, 55, 5)
            wboleto = Mid(clinhaarquivo, 41, 12)
         End If
         If Mid(clinhaarquivo, 14, 1) = "Y" Then
            fechamenscarn
            tbmenscarn.Open "select * from menscarn " _
               & "where codsoc = " & CDbl(wcodsoc) & " and " _
               & "boleto = " & CDbl(wboleto) & "", BancoSQL
            If Not tbmenscarn.EOF Then
               BancoSQL.Execute "update menscarn set qrcode = '" & Trim(Mid(clinhaarquivo, 114, 36)) & "' " _
                        & "where codsoc = " & CDbl(wcodsoc) & " and " _
                        & "boleto = " & CDbl(wboleto) & ""
            End If
         End If
      Loop
      Close #1
   End If

End Sub

Private Sub btngerrem_Click()
   If IsDate(mskdtref) And IsDate(mskdtref1) Then
      fechamenscarn
      tbmenscarn.Open "select * from pesqmenscarncoddtv ('" & Replace(mskcodsocio, "-", "") & "', '" & Replace(mskcodsocio1, "-", "") & "', " _
                  & "'" & Format(mskdtref, "yyyy/mm/dd") & "', '" & Format(mskdtref1, "yyyy/mm/dd") & "')", BancoSQL
      If Not tbmenscarn.EOF Then
         If cmbbanco <> "" Then
            If cmbbanco = "Banco do Brasil" Then
               impmensbras
            ElseIf cmbbanco = "Santander" Then
               fechaseqsant
               tbseqsant.Open "select * from sequenciasant", BancoSQL
               wboleto = tbseqsant!boleto
               fechamenscarn
               tbmenscarn.Open "select * from pesqmenscarncoddtv ('" & mskcodsocio & "', '" & mskcodsocio1 & "', " _
                           & "'" & Format(mskdtref, "yyyy/mm/dd") & "', '" & Format(mskdtref1, "yyyy/mm/dd") & "')", BancoSQL

               imprimeremessa
               BancoSQL.Execute "update sequenciasant set " _
                        & "boleto = '" & wboleto & "'"
            End If
         End If
      End If
   End If
End Sub

Private Sub imprimeremessa()
   Dim tamanho, wcpf, wlinha, wregtit, wvalortit
   If Not tbmenscarn.EOF Then
      fechaseqsant
      tbseqsant.Open "select * from sequenciasant", BancoSQL
      wboleto = Format(tbseqsant!boleto, "000000000000")
      'header de arquivo
      filenumber = FreeFile
      On Error Resume Next
      MkDir "C:\ARQREMESSA" ' cria diretorio se não existir
      Open "C:\ARQREMESSA\SANT" + Format(Day(Now), "00") + Format(Month(Now), "00") + Format(tbseqsant!arqrem, "000000") + ".txt" For Output As #filenumber
      Print #filenumber, "03300000        2044530327000140221200006019064                         LINS COUNTRY CLUB             BANCO SANTANDER                         1" + _
                         Format(Now, "ddmmyyyy") + "      " + Format(tbseqsant!arqrem, "000000") + "040" + Space(74)
      'HEADER DE LOTE
      '                            1         2         3         4         5         6         7         8
      '                   1234567890123456789012345678901234567890123456789012345678901234567890123456789001234567890012345678900123456789001234567890012345678900123456789001234567890012345678900123456789001234567890012345678900123456789001234567890012345678900123456789001234567890
      Print #filenumber, "03300011R01  030 2044530327000140                    221200006019064     " + _
                         "LINS COUNTRY CLUB             " + Space(80) + Format(tbseqsant!arqrem, "00000000") + _
                         Format(Now, "ddmmyyyy") + Space(41)
      tbmenscarn.MoveFirst
      wreg = 1
      wlinha = 1
      wregtit = 1
      wvalortit = 0
      wcpf = ""
      Do While Not tbmenscarn.EOF
         fechasocios
         tbsocios.Open "select * from pesqsoccod ('" & tbmenscarn!codsoc & "')", BancoSQL
         fechamensal
         tbmensal.Open "select * from pesqmenscoddtr ('" & Mid(tbsocios!codsoc, 1, 1) & "', '" & Format(tbmenscarn!dtvcto, "yyyy/mm/dd") & "')", BancoSQL
         wdata = tbmensal!dtref
         wcodtit = tbmensal!codtit
         texto1 = tbsocios!categoria
         vtexconv = "": removeacentos (IIf(Not IsNull(tbsocios!nome), tbsocios!nome, ""))
         wnome = vtexconv
         vtexconv = "": removeacentos (IIf(Not IsNull(tbsocios!endereco), tbsocios!endereco, ""))
         wender = vtexconv
         vtexconv = "": removeacentos (IIf(Not IsNull(tbsocios!cidade), tbsocios!cidade, ""))
         wcid = vtexconv
         wcodsoc = tbmenscarn!codsoc
         'wboleto = Format(tbmenscarn!boleto, "000000000000")
         'SEGMENTO P
         wcampolivre = Format(wboleto, "000000000000")
         wnro = 0
         j = 2
         For i = 12 To 1 Step -1
            wcalc = CInt(Mid(wcampolivre, i, 1)) * j
            wnro = wnro + wcalc
            If j = 9 Then
               j = 2
            Else
               j = j + 1
            End If
         Next
         wresto1 = wnro Mod 11
         If wresto1 = 10 Then
            wresto1 = 1
         ElseIf wresto1 = 0 Or wresto1 = 1 Then
            wresto1 = 0
         Else
            wresto1 = 11 - wresto1
         End If
         If tbsocios!categoria = 15 Then
            Print #filenumber, "03300013" + Format(wreg, "00000") + "P 012212001300016190130001619  " + _
                               Format(wboleto, "000000000000") + Format(wresto1, "0") + "511  " + Trim(tbmenscarn!codsoc) + Space(15 - Len(Trim(tbmenscarn!codsoc))) + _
                               Format(tbmenscarn!dtvcto, "ddmmyyyy") + Format(tbmenscarn!Vlmensal * 100, "000000000000000") + _
                               "22128 02N" + Format(Now, "ddmmyyyy") + "1" + Format(tbmenscarn!dtvcto, "ddmmyyyy") + _
                               Format((tbmensal!vlr_norm * (tbmensal!pct_mult / 100)) * 100, "000000000000000") + "1" + Format(tbmensal!dtdesc, "ddmmyyyy") + _
                               Format(((tbmensal!vlr_norm * 0.5) - (tbmensal!vlr_desc * 0.5)) * 100, "000000000000000") + _
                               Format("0", "000000000000000") + Format("0", "000000000000000") + "BOLETO DE MENSALIDADE" + Space(25 - Len("BOLETO DE MENSALIDADE")) + _
                               "000102800           "
         Else
            Print #filenumber, "03300013" + Format(wreg, "00000") + "P 012212001300016190130001619  " + _
                               Format(wboleto, "000000000000") + Format(wresto1, "0") + "511  " + Trim(tbmenscarn!codsoc) + Space(15 - Len(Trim(tbmenscarn!codsoc))) + _
                               Format(tbmenscarn!dtvcto, "ddmmyyyy") + Format(tbmenscarn!Vlmensal * 100, "000000000000000") + _
                               "22128 02N" + Format(Now, "ddmmyyyy") + "1" + Format(tbmenscarn!dtvcto, "ddmmyyyy") + _
                               Format((tbmensal!vlr_norm * (tbmensal!pct_mult / 100)) * 100, "000000000000000") + "1" + Format(tbmensal!dtdesc, "ddmmyyyy") + _
                               Format((tbmensal!vlr_norm - tbmensal!vlr_desc) * 100, "000000000000000") + _
                               Format("0", "000000000000000") + Format("0", "000000000000000") + "BOLETO DE MENSALIDADE" + Space(25 - Len("BOLETO DE MENSALIDADE")) + _
                               "000102800           "
         End If
         'SEGMENTO Q
         wreg = wreg + 1
         wlinha = wlinha + 1
         If Mid(tbsocios!cpf, 1, 1) <> " " Then
            wcpf = Format(tbsocios!cpf, "000000000000000")
         Else
            wcpf = "000000000000000"
         End If
         Print #filenumber, "03300013" + Format(wreg, "00000") + "Q 011" + wcpf + _
                            Trim(tbsocios!nome) + Space(40 - Len(Trim(tbsocios!nome))) + Trim(tbsocios!endereco) + Space(40 - Len(Trim(tbsocios!endereco))) + _
                            Mid(tbsocios!bairro, 1, 15) + Space(15 - Len(Mid(tbsocios!bairro, 1, 15))) + Mid(tbsocios!cep, 1, 5) + Mid(tbsocios!cep, 6, 3) + _
                            Mid(tbsocios!cidade, 1, 15) + Space(15 - Len(Mid(tbsocios!cidade, 1, 15))) + Format(tbsocios!uf, "&&") + "0000000000000000" + _
                            Space(40) + "000000000000                   "
         wreg = wreg + 1
         wlinha = wlinha + 1
         'SEGMENTO Y
'         Print #filenumber, "03300013" + Format(wreg, "00000") + "Y 0103                                                             214991855453                   " + _
                            "                                               YKT006019064" + Format(wboleto, "000000000000") + Format(wresto1, "0") + _
                            Format(Now, "ddmmyyyy") + "                                                 "
         Print #filenumber, "03300013" + Format(wreg, "00000") + "Y 0103                                                             3+5514991855453                " + _
                            "                                                                        " + _
                            "                                                         "
         wreg = wreg + 1
         wlinha = wlinha + 1
         wvalortit = wvalortit + tbmenscarn!Vlmensal
         fechamenscarn1
         tbmenscarn1.Open "select alteramenscarnbol ('" & tbmenscarn!codsoc & "', '" & Format(tbmenscarn!dtvcto, "yyyy/mm/dd") & "', '" & Format(wboleto, "000000000000") & "')", BancoSQL
         wboleto = Format(Str(val(wboleto) + 1), "000000000000")
         tbmenscarn.MoveNext
      Loop
      wlinha = wlinha + 1
      'TRAILER DE LOTE
                                                                          '12345678901234567890123456789012345678901234567890123456789012345678901234567890123456789012
      '23700015         0000000000000000000000000000000000000000000000000000000 0000000000000000000000000000000000
      Print #filenumber, "03300015         " + Format(wlinha, "000000") + _
                         Space(217)
      wlinha = wlinha + 2
      'TRAILER DE ARQUIVO
      Print #filenumber, "03399999         " + "000001" + Format(wlinha, "000000") + Space(211)
      Close #filenumber
      BancoSQL.Execute "update sequenciasant set " _
                  & "arqrem = '" & tbseqsant!arqrem + 1 & "'"
   End If
   
End Sub

Private Sub cmbbanco_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If cmbbanco = "Banco do Brasil" Then
         fechaboletobb
         tbboletobb.Open "select * from boletobrasil", BancoSQL
         wboleto = Format(tbboletobb!boleto, "0000000000")
         wbol1 = Format(tbboletobb!boleto, "0000000000")
         wbol2 = Format(tbboletobb!boleto + 1, "0000000000")
         wbol3 = Format(tbboletobb!boleto + 2, "0000000000")
      End If
      mskcodsocio.SetFocus
   End If
End Sub

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "IMPRIME BOLETOS - MENSALIDADE"
End Sub

Private Sub mskcodsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskdtref.SetFocus
End Sub

Private Sub mskcodsocio1_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskdtref1.SetFocus
End Sub

Private Sub mskdtref_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And IsDate(mskdtref) Then mskcodsocio1.SetFocus
End Sub

Private Sub mskdtref1_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And IsDate(mskdtref1) Then
      mskcodsocio.PromptInclude = False
      mskcodsocio1.PromptInclude = False
      fechamenscarn
      tbmenscarn.Open "select * from pesqmenscarncoddtv ('" & mskcodsocio & "', '" & mskcodsocio1 & "', " _
                  & "'" & Format(mskdtref, "yyyy/mm/dd") & "', '" & Format(mskdtref1, "yyyy/mm/dd") & "')", BancoSQL
      If Not tbmenscarn.EOF Then
         tbmenscarn.MoveFirst
         Do While Not tbmenscarn.EOF
            fechasocios
            tbsocios.Open "select * from pesqsoccod ('" & tbmenscarn!codsoc & "')", BancoSQL
            validarcpf (tbsocios!cpf)
            If Not wcpf Then
               MsgBox "CPF incorreto, sócio número: " + Format(tbsocios!codsoc, ""), vbOKOnly, "Atenção"
               Exit Sub
            End If
            tbmenscarn.MoveNext
         Loop
         fechamenscarn
         tbmenscarn.Open "select * from pesqmenscarncoddtv ('" & mskcodsocio & "', '" & mskcodsocio1 & "', " _
                     & "'" & Format(mskdtref, "yyyy/mm/dd") & "', '" & Format(mskdtref1, "yyyy/mm/dd") & "')", BancoSQL
         If cmbbanco <> "" Then
            If cmbbanco = "Banco do Brasil" Then
'               Set rptboleto.Recordset = tbmenscarn
               lbldtdoc = Format(Now, "dd/mm/yyyy")
               lbldtproc = Format(Now, "dd/mm/yyyy")
               lbldtdoc1 = Format(Now, "dd/mm/yyyy")
               lbldtproc1 = Format(Now, "dd/mm/yyyy")
               lbldtdoc2 = Format(Now, "dd/mm/yyyy")
               lbldtproc2 = Format(Now, "dd/mm/yyyy")
'               rptboleto.Ativar
               imprimeboleto
            ElseIf cmbbanco = "Bradesco" Then
               'frmbolbrad.Show
'            ElseIf cmbbanco = "Santander" Then
               
            End If
         Else
            MsgBox "Selecione o banco", vbInformation, "Atenção"
         End If
      End If
   ElseIf KeyCode = vbKeyF1 Then
      mskcodsocio.PromptInclude = False
      mskcodsocio1.PromptInclude = False
      fechamenscarn
      tbmenscarn.Open "select * from pesqmenscarncoddtv ('" & mskcodsocio & "', '" & mskcodsocio & "', " _
                  & "'" & Format(mskdtref, "yyyy/mm/dd") & "', '" & Format(mskdtref, "yyyy/mm/dd") & "')", BancoSQL
      passou = False
   End If
End Sub

Private Sub impmensbras()
   Dim wsobravl, winteirovl, wsobramul, winteiromul
   If Not tbmenscarn.EOF Then
      fechaseqbrad
      tbseqbrad.Open "select * from boletobrasil", BancoSQL
      'header de arquivo
      filenumber = FreeFile
      Open "bancobrasil" + Format(Now, "ddmmyyyy") + ".txt" For Output As #filenumber
      Print #filenumber, "00100000         244530327000140002880179001417043  0660010000000011614 LINS COUNTRY CLUB             BANCO DO BRASIL S.A.                    1" + _
                         Format(Now, "ddmmyyyy") + Format(Time, "hhmmss") + "00000000000000" + Space(69)
      'HEADER DE LOTE
      Print #filenumber, "00100011R01  000 2044530327000140002880179001417043  0660010000000011614 " + _
                         "LINS COUNTRY CLUB             " + Space(80) + Format(tbseqbrad!sequencia, "00000000") + "00000000" + _
                         "00000000" + Space(33)
      tbmenscarn.MoveFirst
      wreg = 1
      wlinha = 1
      Do While Not tbmenscarn.EOF
         fechasocios
         tbsocios.Open "select * from pesqsoccod ('" & tbmenscarn!codsoc & "')", BancoSQL
         fechamensal
         tbmensal.Open "select * from pesqmenscoddtr ('" & Mid(tbsocios!codsoc, 1, 1) & "', '" & Format(tbmenscarn!dtvcto, "yyyy/mm/dd") & "')", BancoSQL
         wdata = tbmensal!dtref
         wcodtit = tbmensal!codtit
         texto1 = tbsocios!categoria
         vtexconv = "": removeacentos (IIf(Not IsNull(tbsocios!nome), tbsocios!nome, ""))
         wnome = vtexconv
         vtexconv = "": removeacentos (IIf(Not IsNull(tbsocios!endereco), tbsocios!endereco, ""))
         wender = vtexconv
         vtexconv = "": removeacentos (IIf(Not IsNull(tbsocios!cidade), tbsocios!cidade, ""))
         wcid = vtexconv
         wcodsoc = tbmenscarn!codsoc
         wboleto = Format(tbmenscarn!boleto, "0000000000")
         winteirovl = Int(tbmenscarn!Vlmensal)
         wsobravl = tbmenscarn!Vlmensal - winteirovl
         winteiromul = Int(tbmensal!pct_mult)
         wsobramul = tbmensal!pct_mult - winteiromul
         'SEGMENTO P
         Print #filenumber, "00100013" + Format(wreg, "00000") + "P 010660010000000011614 2880179" + _
                            Trim(wboleto) + Space(13 - Len(Trim(wboleto))) + "71   " + Trim(tbmenscarn!codsoc) + Space(15 - Len(Trim(tbmenscarn!codsoc))) + _
                            Format(tbmenscarn!dtvcto, "ddmmyyyy") + Format(winteirovl, "0000000000000") + Format(wsobravl, "00") + _
                            "00000 02N" + Format(Now, "ddmmyyyy") + "1" + Format(tbmensal!dtmult, "ddmmyyyy") + _
                            Format(winteiromul, "0000000000000") + Format(wsobramul, "00") + "000000000" + Format("0", "000000000000000") + _
                            Format("0", "000000000000000") + Format("0", "000000000000000") + "BOLETO DE MENSALIDADE" + Space(25 - Len("BOLETO DE MENSALIDADE")) + _
                            "3000000090000000000 "
         'SEGMENTO Q
         wreg = wreg + 1
         wlinha = wlinha + 1
         Print #filenumber, "00100013" + Format(wreg, "00000") + "Q 011" + Format(tbsocios!cpf, "000000000000000") + _
                            Mid(wnome, 1, 37) + "   " + Trim(wender) + Space(40 - Len(Trim(wender))) + _
                            Mid(tbsocios!bairro, 1, 12) + "   " + Mid(tbsocios!cep, 1, 5) + Mid(tbsocios!cep, 6, 3) + _
                            Mid(wcid, 1, 15) + Space(15 - Len(Mid(wcid, 1, 15))) + Format(tbsocios!uf, "&&") + "0000000000000000" + _
                            Space(40) + "000" + Space(28)
         wreg = wreg + 1
         wlinha = wlinha + 1
         tbmenscarn.MoveNext
      Loop
      wlinha = wlinha + 1
      'TRAILER DE LOTE
      Print #filenumber, "00100015         " + Format(wlinha, "000000") + Space(217)
      wlinha = wlinha + 2
      'TRAILER DE ARQUIVO
      Print #filenumber, "00199999         000001" + Format(wlinha, "000000") + "000000" + Space(205)
      Close #filenumber
      BancoSQL.Execute "update boletobrasil set " _
                  & "sequencia = '" & tbseqbrad!sequencia + 1 & "'"
   End If
End Sub

Private Sub imprimeboleto()
   Dim y, i, x1, y1
   y = 0
   i = 0
   Do While Not tbmenscarn.EOF
      If i = 3 Then
         i = 0
         y = 0
         Printer.NewPage
      End If
      Printer.PaintPicture Picture1, 0, y, 11085, 5310
      Printer.FontName = "Arial"
      Printer.FontSize = 8
      Printer.FontBold = False
      calculabloco1
      Printer.CurrentX = 5500
      Printer.CurrentY = y + 280
      Printer.Print "00190.0000" + Format(IIf(wresto1 = 10, 0, wresto1), "0")
      calculabloco2
      Printer.CurrentX = 6570
      Printer.CurrentY = y + 280
      Printer.Print "02880.179" + Format(Mid(wboleto, 1, 2), "00") + Format(IIf(wresto1 = 10, 0, wresto1), "0")
      calculabloco3
      Printer.CurrentX = 7820
      Printer.CurrentY = y + 280
      Printer.Print Format(Mid(wboleto, 3, 5), "00000") + "." + Format(Mid(wboleto, 8, 3), "000") + "17" + Format(IIf(wresto1 = 10, 0, wresto1), "0")
      calcdigitao
      Printer.CurrentX = 9100
      Printer.CurrentY = y + 280
      Printer.Print Format(wresto1, "0")
      Printer.CurrentX = 9400
      Printer.CurrentY = y + 280
      Printer.Print Format(wfatorvcto, "0000") + Format(tbmenscarn!Vlmensal * 100, "0000000000")
      Printer.CurrentX = 50
      Printer.CurrentY = y + 560
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.Print "RECIBO DO SACADO"
      Printer.CurrentX = 2000
      Printer.CurrentY = y + 540
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.Print "Local de Pagamento"
      Printer.CurrentX = 2000
      Printer.CurrentY = y + 740
      Printer.FontName = "MS Serif"
      Printer.FontSize = 7
      Printer.FontBold = True
      Printer.Print "Pagável em qualquer banco até o vencimento. Após atualize o boleto no site bb.com.br"
      Printer.CurrentX = 9300
      Printer.CurrentY = y + 540
      Printer.FontBold = True
      Printer.Print "Vencimento"
      Printer.CurrentX = 10200
      Printer.CurrentY = y + 700
      Printer.FontName = "MS Sans Serif"
      Printer.FontSize = 8
      Printer.FontBold = False
      Printer.Print tbmenscarn!dtvcto
      Printer.CurrentX = 50
      Printer.CurrentY = y + 760
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.Print "Nº Documento"
      Printer.FontName = "MS Serif"
      Printer.FontSize = 8
      Printer.FontBold = False
      Printer.CurrentX = 1000
      Printer.CurrentY = y + 900
      numero1
      Printer.Print Format(tbmenscarn!codsoc, "")
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.CurrentX = 2000
      Printer.CurrentY = y + 900
      Printer.Print "Cedente"
      Printer.FontName = "MS Serif"
      Printer.FontSize = 7
      Printer.FontBold = False
      Printer.CurrentX = 3000
      Printer.CurrentY = y + 1100
      Printer.Print "LINS COUNTRY CLUB"
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.CurrentX = 9300
      Printer.CurrentY = y + 950
      Printer.Print "Ag/Cod.Cedente"
      Printer.FontName = "MS Serif"
      Printer.FontSize = 8
      Printer.FontBold = False
      Printer.CurrentX = 10000
      Printer.CurrentY = y + 1100
      Printer.Print "6600-1/1161-4"
      Printer.CurrentX = 50
      Printer.CurrentY = y + 1100
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.Print "Vencimento"
      Printer.CurrentX = 990
      Printer.CurrentY = y + 1350
      Printer.FontName = "MS Sans Serif"
      Printer.FontSize = 8
      Printer.FontBold = False
      Printer.Print tbmenscarn!dtvcto
      Printer.CurrentX = 2000
      Printer.CurrentY = y + 1300
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.Print "Data do Documento"
      Printer.CurrentX = 2000
      Printer.CurrentY = y + 1500
      Printer.FontName = "MS Serif"
      Printer.FontSize = 7
      Printer.FontBold = False
      Printer.Print lbldtdoc
      Printer.CurrentX = 3700
      Printer.CurrentY = y + 1300
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.Print "Nº do Documento"
      Printer.FontName = "MS Serif"
      Printer.FontSize = 7
      Printer.FontBold = False
      Printer.CurrentX = 4500
      Printer.CurrentY = y + 1500
      numero1
      Printer.Print Format(tbmenscarn!codsoc, "")
      Printer.CurrentX = 5550
      Printer.CurrentY = y + 1300
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.Print "Esp. Doc."
      Printer.CurrentX = 6820
      Printer.CurrentY = y + 1300
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.Print "Aceite"
      Printer.CurrentX = 8120
      Printer.CurrentY = y + 1300
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.Print "Dt. Proc."
      Printer.CurrentX = 8250
      Printer.CurrentY = y + 1500
      Printer.FontName = "MS Serif"
      Printer.FontSize = 7
      Printer.FontBold = False
      Printer.Print lbldtproc
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.CurrentX = 9300
      Printer.CurrentY = y + 1300
      Printer.Print "Nosso Número"
      nossonumero
      Printer.CurrentX = 9500
      Printer.CurrentY = y + 1500
      Printer.FontName = "MS Serif"
      Printer.FontSize = 8
      Printer.FontBold = False
      Printer.Print "2880179" + Format(wboleto, "0000000000")
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.CurrentX = 50
      Printer.CurrentY = y + 1550
      Printer.Print "Ag/Cod.Cedente"
      Printer.FontName = "MS Serif"
      Printer.FontSize = 8
      Printer.FontBold = False
      Printer.CurrentX = 750
      Printer.CurrentY = y + 1750
      Printer.Print "6600-1/1161-4"
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.CurrentX = 2000
      Printer.CurrentY = y + 1680
      Printer.Print "Carteira"
      Printer.FontName = "MS Serif"
      Printer.FontSize = 7
      Printer.FontBold = False
      Printer.CurrentX = 2000
      Printer.CurrentY = y + 1880
      Printer.Print "17"
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.CurrentX = 4900
      Printer.CurrentY = y + 1680
      Printer.Print "Esp. Moeda"
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.CurrentX = 5900
      Printer.CurrentY = y + 1680
      Printer.Print "Qtde. Moeda"
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.CurrentX = 7680
      Printer.CurrentY = y + 1680
      Printer.Print "Valor Moeda"
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.CurrentX = 9300
      Printer.CurrentY = y + 1680
      Printer.Print "Valor Doc."
      Printer.FontName = "MS Serif"
      Printer.FontSize = 7
      Printer.FontBold = False
      Printer.CurrentX = 10600
      Printer.CurrentY = y + 1880
      Printer.Print Format(tbmenscarn!Vlmensal, "#,##0.00")
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.CurrentX = 50
      Printer.CurrentY = y + 1920
      Printer.Print "Nosso Número"
      nossonumero
      Printer.CurrentX = 250
      Printer.CurrentY = y + 2120
      Printer.FontName = "MS Serif"
      Printer.FontSize = 8
      Printer.FontBold = False
      Printer.Print "2880179" + Format(wboleto, "0000000000")
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.CurrentX = 2000
      Printer.CurrentY = y + 2100
      Printer.Print "Texto de responsabilidade do cedente"
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.CurrentX = 50
      Printer.CurrentY = y + 2300
      Printer.Print "Vl Documento"
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.CurrentX = 1190
      Printer.CurrentY = y + 2500
      Printer.FontName = "MS Serif"
      Printer.FontSize = 7
      Printer.FontBold = False
      Printer.Print Format(tbmenscarn!Vlmensal, "#,##0.00")
      Printer.CurrentX = 3000
      Printer.CurrentY = y + 2350
      Printer.Print mens1
      Printer.CurrentX = 3000
      Printer.CurrentY = y + 2550
      Printer.Print mens2
      Printer.CurrentX = 3000
      Printer.CurrentY = y + 2750
      Printer.Print mens3
      Printer.CurrentX = 3000
      Printer.CurrentY = y + 2950
      Printer.Print mens4
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.CurrentX = 9300
      Printer.CurrentY = y + 2060
      Printer.Print "Desconto"
      Printer.CurrentX = 9300
      Printer.CurrentY = y + 2460
      Printer.Print "Outro Deduc./Abat."
      Printer.CurrentX = 9300
      Printer.CurrentY = y + 2840
      Printer.Print "Mora/Multa"
      Printer.CurrentX = 9300
      Printer.CurrentY = y + 3220
      Printer.Print "Outros Acres."
      Printer.CurrentX = 9300
      Printer.CurrentY = y + 3600
      Printer.Print "Vl. Cobrado"
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.CurrentX = 50
      Printer.CurrentY = y + 2700
      Printer.Print "Desconto"
      Printer.CurrentX = 50
      Printer.CurrentY = y + 3100
      Printer.Print "Outro Deduc./Abat."
      Printer.CurrentX = 50
      Printer.CurrentY = y + 3470
      Printer.Print "Mora/Multa"
      Printer.CurrentX = 50
      Printer.CurrentY = y + 3870
      Printer.Print "Outros Acres."
      Printer.CurrentX = 50
      Printer.CurrentY = y + 4270
      Printer.Print "Vl. Cobrado"
      Printer.CurrentX = 50
      Printer.CurrentY = y + 4650
      Printer.Print "Sacado"
      Printer.CurrentX = 50
      Printer.CurrentY = y + 4850
      Printer.FontBold = False
      Printer.Print Mid(tbsocios!codsoc, 1, 1) + "-" + Mid(tbsocios!codsoc, 2, 4) + "  " + IIf(Not IsNull(tbsocios!nome) And tbsocios!nome <> "", Mid(tbsocios!nome, 1, 15), "")
      wboleto = Format(Str(val(wboleto) + 1), "000000000000")
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.CurrentX = 2000
      Printer.CurrentY = y + 3670
      Printer.Print "Sacado:"
      Printer.CurrentX = 3100
      Printer.CurrentY = y + 3670
      Printer.FontBold = False
      Printer.FontSize = 7
      Printer.Print Mid(tbsocios!codsoc, 1, 1) + "-" + Mid(tbsocios!codsoc, 2, 4) + "  " + IIf(Not IsNull(tbsocios!nome) And tbsocios!nome <> "", tbsocios!nome, "")
      Printer.CurrentX = 3100
      Printer.CurrentY = y + 3920
      Printer.FontBold = False
      Printer.Print IIf(Not IsNull(tbsocios!endereco), tbsocios!endereco, "")
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.CurrentX = 2000
      Printer.CurrentY = y + 4170
      Printer.Print "Avalista:"
      Printer.CurrentX = 3100
      Printer.CurrentY = y + 4170
      Printer.FontBold = False
      Printer.FontSize = 7
      Printer.Print IIf(Not IsNull(tbsocios!cep), tbsocios!cep, "") + " - " + IIf(Not IsNull(tbsocios!cidade), tbsocios!cidade, "") + IIf(Not IsNull(tbsocios!uf), " - " + tbsocios!uf, "")
      Printer.CurrentX = 8300
      Printer.CurrentY = y + 4120
      Printer.FontBold = False
      Printer.Print Format(Mid(tbsocios!cpf, 1, 3) + "." + Mid(tbsocios!cpf, 4, 3) + "." + Mid(tbsocios!cpf, 7, 3) + "-" + Mid(tbsocios!cpf, 10, 2) + "     ", "&&&&&&&&&&&&&&&&&&&")
      Printer.FontName = "X8349B"
      Printer.FontSize = 19
      Printer.CurrentX = 2500
      Printer.CurrentY = y + 4490
      calcdigitao
      resultado = "<"
      resultado1 = "0019" + Format(wresto1, "0") + Format(wfatorvcto, "0000") + Format(tbmenscarn!Vlmensal * 100, "0000000000") + "000000" + "2880179" + Format(wboleto, "0000000000") + "17"
      geracodbar
      Printer.Print resultado + ">"
      Printer.CurrentX = 2500
      Printer.CurrentY = y + 4805
      calcdigitao
      resultado = "<"
      resultado1 = "0019" + Format(wresto1, "0") + Format(wfatorvcto, "0000") + Format(tbmenscarn!Vlmensal * 100, "0000000000") + "000000" + "2880179" + Format(wboleto, "0000000000") + "17"
      geracodbar
      Printer.Print resultado + ">"
      Printer.CurrentX = 9000
      Printer.CurrentY = y + 4530
      Printer.FontName = "MS Serif"
      Printer.FontSize = 6
      Printer.FontBold = True
      Printer.Print "Ficha de Compensação"
      Printer.CurrentX = 9000
      Printer.CurrentY = y + 4700
      Printer.Print "Autenticação no verso"
      y = y + 5315
      i = i + 1
      tbmenscarn.MoveNext
   Loop
   Printer.EndDoc
End Sub

Private Sub calculabloco1()
   wcampolivre = "001900000"
   wnro = 0
   j = 2
   For i = 9 To 1 Step -1
      wcalc = CInt(Mid(wcampolivre, i, 1)) * j
      If wcalc > 9 Then
         wcalc = CInt(Mid(wcalc, 1, 1)) + CInt(Mid(wcalc, 2, 1))
      End If
      wnro = wnro + wcalc
      If j = 2 Then
         j = 1
      Else
         j = 2
      End If
   Next
   wresto1 = wnro Mod 10
   wresto1 = 10 - wresto1

End Sub

Private Sub calculabloco2()
   wcampolivre = "02880179" + Format(Mid(wboleto, 1, 2), "00")
   wnro = 0
   j = 2
   For i = 10 To 1 Step -1
      wcalc = CInt(Mid(wcampolivre, i, 1)) * j
      If wcalc > 9 Then
         wcalc = CInt(Mid(wcalc, 1, 1)) + CInt(Mid(wcalc, 2, 1))
      End If
      wnro = wnro + wcalc
      If j = 2 Then
         j = 1
      Else
         j = 2
      End If
   Next
   wresto1 = wnro Mod 10
   wresto1 = 10 - wresto1
End Sub

Private Sub calculabloco3()
   wcampolivre = Format(Mid(wboleto, 3, 8), "00000000") + "17"
   wnro = 0
   wnro = 0
   j = 2
   For i = 10 To 1 Step -1
      wcalc = CInt(Mid(wcampolivre, i, 1)) * j
      If wcalc > 9 Then
         wcalc = CInt(Mid(wcalc, 1, 1)) + CInt(Mid(wcalc, 2, 1))
      End If
      wnro = wnro + wcalc
      If j = 2 Then
         j = 1
      Else
         j = 2
      End If
   Next
   wresto1 = wnro Mod 10
   wresto1 = 10 - wresto1
End Sub

Private Sub numero1()
   fechasocios
   tbsocios.Open "select * from pesqsoccod ('" & tbmenscarn!codsoc & "')", BancoSQL
   fechamascara
   tbmascara.Open "select * from pesqmascdtr ('" & Format(tbmenscarn!dtvcto, "yyyy/mm/dd") & "')", BancoSQL
   fechamensal
   tbmensal.Open "select * from pesqmenscoddtr ('" & Mid(tbsocios!codsoc, 1, 1) & "', '" & Format(tbmenscarn!dtvcto, "yyyy/mm/dd") & "')", BancoSQL
   wdata = tbmensal!dtref
   wcodtit = tbmensal!codtit
   texto1 = tbsocios!categoria
   vtexconv1 = "": arrumatexto (vtexconv)
   vtexconv = "": removeacentos (tbmascara!mensa1)
   vtexconv1 = "": arrumatexto (vtexconv)
   mens1 = vtexconv1
   vtexconv = "": removeacentos (tbmascara!mensa2)
   vtexconv1 = "": arrumatexto (vtexconv)
   mens2 = vtexconv1
   vtexconv = "": removeacentos (tbmascara!mensa3)
   vtexconv1 = "": arrumatexto (vtexconv)
   mens3 = vtexconv1
   vtexconv = "": removeacentos (tbmascara!mensa4)
   vtexconv1 = "": arrumatexto (vtexconv)
   mens4 = vtexconv1
End Sub

Private Sub nossonumero()
   fechamenscarn1
   tbmenscarn1.Open "select alteramenscarnbol ('" & tbmenscarn!codsoc & "', '" & Format(tbmenscarn!dtvcto, "yyyy/mm/dd") & "', '" & Trim(wboleto) & "')", BancoSQL
End Sub

Private Sub rptboleto_FormulaCampo(ByVal Campo As String, Valor As Variant)
   Select Case Campo
      Case "numero1"
         fechasocios
         tbsocios.Open "select * from pesqsoccod ('" & tbmenscarn!codsoc & "')", BancoSQL
         fechamascara
         tbmascara.Open "select * from pesqmascdtr ('" & Format(tbmenscarn!dtvcto, "yyyy/mm/dd") & "')", BancoSQL
         fechamensal
         tbmensal.Open "select * from pesqmenscoddtr ('" & Mid(tbsocios!codsoc, 1, 1) & "', '" & Format(tbmenscarn!dtvcto, "yyyy/mm/dd") & "')", BancoSQL
         wdata = tbmensal!dtref
         wcodtit = tbmensal!codtit
         texto1 = tbsocios!categoria
         vtexconv1 = "": arrumatexto (vtexconv)
         vtexconv = "": removeacentos (tbmascara!mensa1)
         vtexconv1 = "": arrumatexto (vtexconv)
         mens1 = vtexconv1
         vtexconv = "": removeacentos (tbmascara!mensa2)
         vtexconv1 = "": arrumatexto (vtexconv)
         mens2 = vtexconv1
         vtexconv = "": removeacentos (tbmascara!mensa3)
         vtexconv1 = "": arrumatexto (vtexconv)
         mens3 = vtexconv1
         vtexconv = "": removeacentos (tbmascara!mensa4)
         vtexconv1 = "": arrumatexto (vtexconv)
         mens4 = vtexconv1
         Valor = Format(tbmenscarn!codsoc, "")
      Case "dtvcto1"
         Valor = tbmenscarn!dtvcto
      Case "bloco1"
         wcampolivre = "001900000"
         wnro = 0
         j = 2
         For i = 9 To 1 Step -1
            wcalc = CInt(Mid(wcampolivre, i, 1)) * j
            If wcalc > 9 Then
               wcalc = CInt(Mid(wcalc, 1, 1)) + CInt(Mid(wcalc, 2, 1))
            End If
            wnro = wnro + wcalc
            If j = 2 Then
               j = 1
            Else
               j = 2
            End If
         Next
         wresto1 = wnro Mod 10
         wresto1 = 10 - wresto1
         Valor = "00190.0000" + Format(IIf(wresto1 = 10, 0, wresto1), "0")
      Case "bloco2"
         wcampolivre = "02880179" + Format(Mid(wbol1, 1, 2), "00")
         wnro = 0
         j = 2
         For i = 10 To 1 Step -1
            wcalc = CInt(Mid(wcampolivre, i, 1)) * j
            If wcalc > 9 Then
               wcalc = CInt(Mid(wcalc, 1, 1)) + CInt(Mid(wcalc, 2, 1))
            End If
            wnro = wnro + wcalc
            If j = 2 Then
               j = 1
            Else
               j = 2
            End If
         Next
         wresto1 = wnro Mod 10
         wresto1 = 10 - wresto1
         Valor = "02880.179" + Format(Mid(wbol1, 1, 2), "00") + Format(IIf(wresto1 = 10, 0, wresto1), "0")
      Case "bloco3"
         wcampolivre = Format(Mid(wbol1, 3, 8), "00000000") + "17"
         wnro = 0
         wnro = 0
         j = 2
         For i = 10 To 1 Step -1
            wcalc = CInt(Mid(wcampolivre, i, 1)) * j
            If wcalc > 9 Then
               wcalc = CInt(Mid(wcalc, 1, 1)) + CInt(Mid(wcalc, 2, 1))
            End If
            wnro = wnro + wcalc
            If j = 2 Then
               j = 1
            Else
               j = 2
            End If
         Next
         wresto1 = wnro Mod 10
         wresto1 = 10 - wresto1
         Valor = Format(Mid(wbol1, 3, 5), "00000") + "." + Format(Mid(wbol1, 8, 3), "000") + "17" + Format(IIf(wresto1 = 10, 0, wresto1), "0")
      Case "digitao1"
         passou1 = True
         passou2 = False
         passou3 = False
         calcdigitao
         Valor = Format(wresto1, "0")
      Case "bloco4"
         Valor = Format(wfatorvcto, "0000") + Format(tbmenscarn!Vlmensal * 100, "0000000000")
      Case "agcodced1"
         Valor = "6600-1/1161-4"
      Case "nossonumero1"
         Valor = "2880179" + Format(wbol1, "0000000000")
         fechamenscarn1
         tbmenscarn1.Open "select alteramenscarnbol ('" & tbmenscarn!codsoc & "', '" & Format(tbmenscarn!dtvcto, "yyyy/mm/dd") & "', '" & Trim(wbol1) & "')", BancoSQL
      Case "carteira1"
         Valor = "17"
      Case "valordoc1"
         Valor = tbmenscarn!Vlmensal
      Case "mensagem1"
         Valor = mens1
      Case "mensagem2"
         Valor = mens2
      Case "mensagem3"
         Valor = mens3
      Case "mensagem4"
         Valor = mens4
      Case "socio1"
         Valor = Mid(tbsocios!codsoc, 1, 1) + "-" + Mid(tbsocios!codsoc, 2, 4) + "  " + IIf(Not IsNull(tbsocios!nome) And tbsocios!nome <> "", tbsocios!nome, "")
      Case "cpf1"
         Valor = Format(Mid(tbsocios!cpf, 1, 3) + "." + Mid(tbsocios!cpf, 4, 3) + "." + Mid(tbsocios!cpf, 7, 3) + "-" + Mid(tbsocios!cpf, 10, 2) + "     ", "&&&&&&&&&&&&&&&&&&&")
      Case "endres1"
         Valor = IIf(Not IsNull(tbsocios!endereco), tbsocios!endereco, "")
      Case "cidade1"
         Valor = IIf(Not IsNull(tbsocios!cep), tbsocios!cep, "") + " - " + IIf(Not IsNull(tbsocios!cidade), tbsocios!cidade, "") + IIf(Not IsNull(tbsocios!uf), " - " + tbsocios!uf, "")
      Case "formando1"
         Valor = Mid(tbsocios!codsoc, 1, 1) + "-" + Mid(tbsocios!codsoc, 2, 4) + "  " + IIf(Not IsNull(tbsocios!nome) And tbsocios!nome <> "", tbsocios!nome, "")
      Case "barra11"
         passou1 = True
         passou2 = False
         passou3 = False
         calcdigitao
         resultado = "<"
         resultado1 = "0019" + Format(wresto1, "0") + Format(wfatorvcto, "0000") + Format(tbmenscarn!Vlmensal * 100, "0000000000") + "000000" + "2880179" + Format(wbol1, "0000000000") + "17"
         geracodbar
         Valor = resultado + ">"
      Case "barra21"
         passou1 = True
         passou2 = False
         passou3 = False
         calcdigitao
         wcampolivre = "17921060" + Format(wbol1, "0000000000")
         resultado = "<"
         resultado1 = "0019" + Format(wresto1, "0") + Format(wfatorvcto, "0000") + Format(tbmenscarn!Vlmensal * 100, "0000000000") + "000000" + "2880179" + Format(wbol1, "0000000000") + "17"
         geracodbar
         Valor = resultado + ">"
         BancoSQL.Execute "update boletobrasil set " _
                        & "boleto = '" & wbol1 & "'"
         tbmenscarn.MoveNext
      Case "numero2"
         If Not tbmenscarn.EOF Then
            Valor = Format(tbmenscarn!codsoc, "")
            fechasocios
            tbsocios.Open "select * from pesqsoccod ('" & tbmenscarn!codsoc & "')", BancoSQL
            fechamensal
            tbmensal.Open "select * from pesqmenscoddtr ('" & Mid(tbsocios!codsoc, 1, 1) & "', '" & Format(tbmenscarn!dtvcto, "yyyy/mm/dd") & "')", BancoSQL
         End If
      Case "socio2"
         If Not tbmenscarn.EOF Then Valor = Mid(tbsocios!codsoc, 1, 1) + "-" + Mid(tbsocios!codsoc, 2, 4) + "  " + IIf(Not IsNull(tbsocios!nome) And tbsocios!nome <> "", tbsocios!nome, "")
      Case "cpf2"
         If Not tbmenscarn.EOF Then Valor = Format(Mid(tbsocios!cpf, 1, 3) + "." + Mid(tbsocios!cpf, 4, 3) + "." + Mid(tbsocios!cpf, 7, 3) + "-" + Mid(tbsocios!cpf, 10, 2) + "     ", "&&&&&&&&&&&&&&&&&&&")
      Case "endres2"
         If Not tbmenscarn.EOF Then Valor = IIf(Not IsNull(tbsocios!endereco), tbsocios!endereco, "")
      Case "cidade2"
         If Not tbmenscarn.EOF Then Valor = IIf(Not IsNull(tbsocios!cep), tbsocios!cep, "") + " - " + IIf(Not IsNull(tbsocios!cidade), tbsocios!cidade, "") + IIf(Not IsNull(tbsocios!uf), " - " + tbsocios!uf, "")
      Case "formando2"
         If Not tbmenscarn.EOF Then Valor = Mid(tbsocios!codsoc, 1, 1) + "-" + Mid(tbsocios!codsoc, 2, 4) + "  " + IIf(Not IsNull(tbsocios!nome) And tbsocios!nome <> "", tbsocios!nome, "")
      Case "dtvcto2"
         If Not tbmenscarn.EOF Then
            Valor = tbmenscarn!dtvcto
         End If
      Case "bloco5"
         If Not tbmenscarn.EOF Then
            wcampolivre = "001900000"
            wnro = 0
            j = 2
            For i = 9 To 1 Step -1
               wcalc = CInt(Mid(wcampolivre, i, 1)) * j
               If wcalc > 9 Then
                  wcalc = CInt(Mid(wcalc, 1, 1)) + CInt(Mid(wcalc, 2, 1))
               End If
               wnro = wnro + wcalc
               If j = 2 Then
                  j = 1
               Else
                  j = 2
               End If
            Next
            wresto1 = wnro Mod 10
            wresto1 = 10 - wresto1
            Valor = "00190.0000" + Format(IIf(wresto1 = 10, 0, wresto1), "0")
         End If
      Case "bloco6"
         If Not tbmenscarn.EOF Then
            wcampolivre = "02880179" + Format(Mid(wbol2, 1, 2), "00")
            wnro = 0
            j = 2
            For i = 10 To 1 Step -1
               wcalc = CInt(Mid(wcampolivre, i, 1)) * j
               If wcalc > 9 Then
                  wcalc = CInt(Mid(wcalc, 1, 1)) + CInt(Mid(wcalc, 2, 1))
               End If
               wnro = wnro + wcalc
               If j = 2 Then
                  j = 1
               Else
                  j = 2
               End If
            Next
            wresto1 = wnro Mod 10
            wresto1 = 10 - wresto1
            Valor = "02880.179" + Format(Mid(wbol2, 1, 2), "00") + Format(IIf(wresto1 = 10, 0, wresto1), "0")
         End If
      Case "bloco7"
         If Not tbmenscarn.EOF Then
            wcampolivre = Format(Mid(wbol2, 3, 8), "00000000") + "17"
            wnro = 0
            wnro = 0
            j = 2
            For i = 10 To 1 Step -1
               wcalc = CInt(Mid(wcampolivre, i, 1)) * j
               If wcalc > 9 Then
                  wcalc = CInt(Mid(wcalc, 1, 1)) + CInt(Mid(wcalc, 2, 1))
               End If
               wnro = wnro + wcalc
               If j = 2 Then
                  j = 1
               Else
                  j = 2
               End If
            Next
            wresto1 = wnro Mod 10
            wresto1 = 10 - wresto1
            Valor = Format(Mid(wbol2, 3, 5), "00000") + "." + Format(Mid(wbol2, 8, 3), "000") + "17" + Format(IIf(wresto1 = 10, 0, wresto1), "0")
         End If
      Case "digitao2"
         If Not tbmenscarn.EOF Then
            passou1 = False
            passou2 = True
            passou3 = False
            calcdigitao
            Valor = Format(wresto1, "0")
         End If
      Case "bloco8"
         If Not tbmenscarn.EOF Then Valor = Format(wfatorvcto, "0000") + Format(tbmenscarn!Vlmensal * 100, "0000000000")
      Case "agcodced2"
         If Not tbmenscarn.EOF Then Valor = "6600-1/1161-4"
      Case "nossonumero2"
         If Not tbmenscarn.EOF Then
            Valor = "2880179" + Format(wbol2, "0000000000")
            fechamenscarn1
            tbmenscarn1.Open "select alteramenscarnbol ('" & tbmenscarn!codsoc & "', '" & Format(tbmenscarn!dtvcto, "yyyy/mm/dd") & "', '" & Trim(wbol2) & "')", BancoSQL
         End If
      Case "carteira2"
         If Not tbmenscarn.EOF Then Valor = "17"
      Case "valordoc2"
         If Not tbmenscarn.EOF Then Valor = tbmenscarn!Vlmensal
      Case "barra12"
         If Not tbmenscarn.EOF Then
            passou1 = False
            passou2 = True
            passou3 = False
            calcdigitao
            resultado = "<"
            resultado1 = "0019" + Format(wresto1, "0") + Format(wfatorvcto, "0000") + Format(tbmenscarn!Vlmensal * 100, "0000000000") + "000000" + "2880179" + Format(wbol2, "0000000000") + "17"
            geracodbar
            Valor = resultado + ">"
         End If
      Case "barra22"
         If Not tbmenscarn.EOF Then
            passou1 = False
            passou2 = True
            passou3 = False
            calcdigitao
            resultado = "<"
            resultado1 = "0019" + Format(wresto1, "0") + Format(wfatorvcto, "0000") + Format(tbmenscarn!Vlmensal * 100, "0000000000") + "000000" + "2880179" + Format(wbol2, "0000000000") + "17"
            geracodbar
            Valor = resultado + ">"
            BancoSQL.Execute "update boletobrasil set " _
                           & "boleto = '" & wbol2 & "'"
            tbmenscarn.MoveNext
         End If
      Case "numero3"
         If Not tbmenscarn.EOF Then
            Valor = Format(tbmenscarn!codsoc, "")
            fechasocios
            tbsocios.Open "select * from pesqsoccod ('" & tbmenscarn!codsoc & "')", BancoSQL
            fechamensal
            tbmensal.Open "select * from pesqmenscoddtr ('" & Mid(tbsocios!codsoc, 1, 1) & "', '" & Format(tbmenscarn!dtvcto, "yyyy/mm/dd") & "')", BancoSQL
         End If
      Case "dtvcto3"
         If Not tbmenscarn.EOF Then
            Valor = tbmenscarn!dtvcto
         End If
      Case "bloco9"
         If Not tbmenscarn.EOF Then
            wcampolivre = "001900000"
            wnro = 0
            j = 2
            For i = 9 To 1 Step -1
               wcalc = CInt(Mid(wcampolivre, i, 1)) * j
               If wcalc > 9 Then
                  wcalc = CInt(Mid(wcalc, 1, 1)) + CInt(Mid(wcalc, 2, 1))
               End If
               wnro = wnro + wcalc
               If j = 2 Then
                  j = 1
               Else
                  j = 2
               End If
            Next
            wresto1 = wnro Mod 10
            wresto1 = 10 - wresto1
            Valor = "00190.0000" + Format(IIf(wresto1 = 10, 0, wresto1), "0")
         End If
      Case "bloco10"
         If Not tbmenscarn.EOF Then
            wcampolivre = "02880179" + Format(Mid(wbol3, 1, 2), "00")
            wnro = 0
            j = 2
            For i = 10 To 1 Step -1
               wcalc = CInt(Mid(wcampolivre, i, 1)) * j
               If wcalc > 9 Then
                  wcalc = CInt(Mid(wcalc, 1, 1)) + CInt(Mid(wcalc, 2, 1))
               End If
               wnro = wnro + wcalc
               If j = 2 Then
                  j = 1
               Else
                  j = 2
               End If
            Next
            wresto1 = wnro Mod 10
            wresto1 = 10 - wresto1
            Valor = "02880.179" + Format(Mid(wbol3, 1, 2), "00") + Format(IIf(wresto1 = 10, 0, wresto1), "0")
         End If
      Case "bloco11"
         If Not tbmenscarn.EOF Then
            wcampolivre = Format(Mid(wbol3, 3, 8), "00000000") + "17"
            wnro = 0
            wnro = 0
            j = 2
            For i = 10 To 1 Step -1
               wcalc = CInt(Mid(wcampolivre, i, 1)) * j
               If wcalc > 9 Then
                  wcalc = CInt(Mid(wcalc, 1, 1)) + CInt(Mid(wcalc, 2, 1))
               End If
               wnro = wnro + wcalc
               If j = 2 Then
                  j = 1
               Else
                  j = 2
               End If
            Next
            wresto1 = wnro Mod 10
            wresto1 = 10 - wresto1
            Valor = Format(Mid(wbol3, 3, 5), "00000") + "." + Format(Mid(wbol3, 8, 3), "000") + "17" + Format(IIf(wresto1 = 10, 0, wresto1), "0")
         End If
      Case "digitao3"
         If Not tbmenscarn.EOF Then
            passou1 = False
            passou2 = False
            passou3 = True
            calcdigitao
            Valor = Format(wresto1, "0")
         End If
      Case "bloco12"
         If Not tbmenscarn.EOF Then Valor = Format(wfatorvcto, "0000") + Format(tbmenscarn!Vlmensal * 100, "0000000000")
      Case "agcodced3"
         If Not tbmenscarn.EOF Then Valor = "6600-1/1161-4"
      Case "nossonumero3"
         If Not tbmenscarn.EOF Then
            Valor = "2880179" + Format(wbol3, "0000000000")
            fechamenscarn1
            tbmenscarn1.Open "select alteramenscarnbol ('" & tbmenscarn!codsoc & "', '" & Format(tbmenscarn!dtvcto, "yyyy/mm/dd") & "', '" & Trim(wbol3) & "')", BancoSQL
         End If
      Case "carteira3"
         If Not tbmenscarn.EOF Then Valor = "17"
      Case "valordoc3"
         If Not tbmenscarn.EOF Then Valor = tbmenscarn!Vlmensal
      Case "socio3"
         If Not tbmenscarn.EOF Then Valor = Mid(tbsocios!codsoc, 1, 1) + "-" + Mid(tbsocios!codsoc, 2, 4) + "  " + IIf(Not IsNull(tbsocios!nome) And tbsocios!nome <> "", tbsocios!nome, "")
      Case "cpf3"
         If Not tbmenscarn.EOF Then Valor = Format(Mid(tbsocios!cpf, 1, 3) + "." + Mid(tbsocios!cpf, 4, 3) + "." + Mid(tbsocios!cpf, 7, 3) + "-" + Mid(tbsocios!cpf, 10, 2) + "     ", "&&&&&&&&&&&&&&&&&&&")
      Case "endres3"
         If Not tbmenscarn.EOF Then Valor = IIf(Not IsNull(tbsocios!endereco), tbsocios!endereco, "")
      Case "cidade3"
         If Not tbmenscarn.EOF Then Valor = IIf(Not IsNull(tbsocios!cep), tbsocios!cep, "") + " - " + IIf(Not IsNull(tbsocios!cidade), tbsocios!cidade, "") + IIf(Not IsNull(tbsocios!uf), " - " + tbsocios!uf, "")
      Case "formando3"
         If Not tbmenscarn.EOF Then Valor = Mid(tbsocios!codsoc, 1, 1) + "-" + Mid(tbsocios!codsoc, 2, 4) + "  " + IIf(Not IsNull(tbsocios!nome) And tbsocios!nome <> "", tbsocios!nome, "")
      Case "barra13"
         If Not tbmenscarn.EOF Then
            passou1 = False
            passou2 = False
            passou3 = True
            calcdigitao
            resultado = "<"
            resultado1 = "0019" + Format(wresto1, "0") + Format(wfatorvcto, "0000") + Format(tbmenscarn!Vlmensal * 100, "0000000000") + "000000" + "2880179" + Format(wbol3, "0000000000") + "17"
            geracodbar
            Valor = resultado + ">"
         End If
      Case "barra23"
         If Not tbmenscarn.EOF Then
            passou1 = False
            passou2 = False
            passou3 = True
            calcdigitao
            resultado = "<"
            resultado1 = "0019" + Format(wresto1, "0") + Format(wfatorvcto, "0000") + Format(tbmenscarn!Vlmensal * 100, "0000000000") + "000000" + "2880179" + Format(wbol3, "0000000000") + "17"
            geracodbar
            Valor = resultado + ">"
            BancoSQL.Execute "update boletobrasil set " _
                           & "boleto = '" & wbol3 & "'"
         End If
      Case "mensagem5"
         Valor = mens1
      Case "mensagem6"
         Valor = mens2
      Case "mensagem7"
         Valor = mens3
      Case "mensagem8"
         Valor = mens4
      Case "mensagem9"
         Valor = mens1
      Case "mensagem10"
         Valor = mens2
      Case "mensagem11"
         Valor = mens3
      Case "mensagem12"
         Valor = mens4
   End Select
End Sub

Private Sub geracodbar()
   Dim parte As String * 2
   For j = 1 To Len(resultado1) Step 2
      parte = Mid(resultado1, j, 2)
      If parte = "00" Then
         resultado = resultado + "nnWWn"
      ElseIf parte = "01" Then
         resultado = resultado + "NnwwN"
      ElseIf parte = "02" Then
         resultado = resultado + "nNwwN"
      ElseIf parte = "03" Then
         resultado = resultado + "NNwwn"
      ElseIf parte = "04" Then
         resultado = resultado + "nnWwN"
      ElseIf parte = "05" Then
         resultado = resultado + "NnWwn"
      ElseIf parte = "06" Then
         resultado = resultado + "nNWwn"
      ElseIf parte = "07" Then
         resultado = resultado + "nnwWN"
      ElseIf parte = "08" Then
         resultado = resultado + "NnwWn"
      ElseIf parte = "09" Then
         resultado = resultado + "nNwWn"
      ElseIf parte = "10" Then
         resultado = resultado + "wnNNw"
      ElseIf parte = "11" Then
         resultado = resultado + "WnnnW"
      ElseIf parte = "12" Then
         resultado = resultado + "wNnnW"
      ElseIf parte = "13" Then
         resultado = resultado + "WNnnw"
      ElseIf parte = "14" Then
         resultado = resultado + "wnNnW"
      ElseIf parte = "15" Then
         resultado = resultado + "WnNnw"
      ElseIf parte = "16" Then
         resultado = resultado + "wNNnw"
      ElseIf parte = "17" Then
         resultado = resultado + "wnnNW"
      ElseIf parte = "18" Then
         resultado = resultado + "WnnNw"
      ElseIf parte = "19" Then
         resultado = resultado + "wNnNw"
      ElseIf parte = "20" Then
         resultado = resultado + "nwNNw"
      ElseIf parte = "21" Then
         resultado = resultado + "NwnnW"
      ElseIf parte = "22" Then
         resultado = resultado + "nWnnW"
      ElseIf parte = "23" Then
         resultado = resultado + "NWnnw"
      ElseIf parte = "24" Then
         resultado = resultado + "nwNnW"
      ElseIf parte = "25" Then
         resultado = resultado + "NwNnw"
      ElseIf parte = "26" Then
         resultado = resultado + "nWNnw"
      ElseIf parte = "27" Then
         resultado = resultado + "nwnNW"
      ElseIf parte = "28" Then
         resultado = resultado + "NwnNw"
      ElseIf parte = "29" Then
         resultado = resultado + "nWnNw"
      ElseIf parte = "30" Then
         resultado = resultado + "wwNNn"
      ElseIf parte = "31" Then
         resultado = resultado + "WwnnN"
      ElseIf parte = "32" Then
         resultado = resultado + "wWnnN"
      ElseIf parte = "33" Then
         resultado = resultado + "WWnnn"
      ElseIf parte = "34" Then
         resultado = resultado + "wwNnN"
      ElseIf parte = "35" Then
         resultado = resultado + "WwNnn"
      ElseIf parte = "36" Then
         resultado = resultado + "wWNnn"
      ElseIf parte = "37" Then
         resultado = resultado + "wwnNN"
      ElseIf parte = "38" Then
         resultado = resultado + "WwnNn"
      ElseIf parte = "39" Then
         resultado = resultado + "wWnNn"
      ElseIf parte = "40" Then
         resultado = resultado + "nnWNw"
      ElseIf parte = "41" Then
         resultado = resultado + "NnwnW"
      ElseIf parte = "42" Then
         resultado = resultado + "nNwnW"
      ElseIf parte = "43" Then
         resultado = resultado + "NNwnw"
      ElseIf parte = "44" Then
         resultado = resultado + "nnWnW"
      ElseIf parte = "45" Then
         resultado = resultado + "NnWnw"
      ElseIf parte = "46" Then
         resultado = resultado + "nNWnw"
      ElseIf parte = "47" Then
         resultado = resultado + "nnwNW"
      ElseIf parte = "48" Then
         resultado = resultado + "NnwNw"
      ElseIf parte = "49" Then
         resultado = resultado + "nNwNw"
      ElseIf parte = "50" Then
         resultado = resultado + "wnWNn"
      ElseIf parte = "51" Then
         resultado = resultado + "WnwnN"
      ElseIf parte = "52" Then
         resultado = resultado + "wNwnN"
      ElseIf parte = "53" Then
         resultado = resultado + "WNwnn"
      ElseIf parte = "54" Then
         resultado = resultado + "wnWnN"
      ElseIf parte = "55" Then
         resultado = resultado + "WnWnn"
      ElseIf parte = "56" Then
         resultado = resultado + "wNWnn"
      ElseIf parte = "57" Then
         resultado = resultado + "wnwNN"
      ElseIf parte = "58" Then
         resultado = resultado + "WnwNn"
      ElseIf parte = "59" Then
         resultado = resultado + "wNwNn"
      ElseIf parte = "60" Then
         resultado = resultado + "nwWNn"
      ElseIf parte = "61" Then
         resultado = resultado + "NwwnN"
      ElseIf parte = "62" Then
         resultado = resultado + "nWwnN"
      ElseIf parte = "63" Then
         resultado = resultado + "NWwnn"
      ElseIf parte = "64" Then
         resultado = resultado + "nwWnN"
      ElseIf parte = "65" Then
         resultado = resultado + "NwWnn"
      ElseIf parte = "66" Then
         resultado = resultado + "nWWnn"
      ElseIf parte = "67" Then
         resultado = resultado + "nwwNN"
      ElseIf parte = "68" Then
         resultado = resultado + "NwwNn"
      ElseIf parte = "69" Then
         resultado = resultado + "nWwNn"
      ElseIf parte = "70" Then
         resultado = resultado + "nnNWw"
      ElseIf parte = "71" Then
         resultado = resultado + "NnnwW"
      ElseIf parte = "72" Then
         resultado = resultado + "nNnwW"
      ElseIf parte = "73" Then
         resultado = resultado + "NNnww"
      ElseIf parte = "74" Then
         resultado = resultado + "nnNwW"
      ElseIf parte = "75" Then
         resultado = resultado + "NnNww"
      ElseIf parte = "76" Then
         resultado = resultado + "nNNww"
      ElseIf parte = "77" Then
         resultado = resultado + "nnnWW"
      ElseIf parte = "78" Then
         resultado = resultado + "NnnWw"
      ElseIf parte = "79" Then
         resultado = resultado + "nNnWw"
      ElseIf parte = "80" Then
         resultado = resultado + "wnNWn"
      ElseIf parte = "81" Then
         resultado = resultado + "WnnwN"
      ElseIf parte = "82" Then
         resultado = resultado + "wNnwN"
      ElseIf parte = "83" Then
         resultado = resultado + "WNnwn"
      ElseIf parte = "84" Then
         resultado = resultado + "wnNwN"
      ElseIf parte = "85" Then
         resultado = resultado + "WnNwn"
      ElseIf parte = "86" Then
         resultado = resultado + "wNNwn"
      ElseIf parte = "87" Then
         resultado = resultado + "wnnWN"
      ElseIf parte = "88" Then
         resultado = resultado + "WnnWn"
      ElseIf parte = "89" Then
         resultado = resultado + "wNnWn"
      ElseIf parte = "90" Then
         resultado = resultado + "nwNWn"
      ElseIf parte = "91" Then
         resultado = resultado + "NwnwN"
      ElseIf parte = "92" Then
         resultado = resultado + "nWnwN"
      ElseIf parte = "93" Then
         resultado = resultado + "NWnwn"
      ElseIf parte = "94" Then
         resultado = resultado + "nwNwN"
      ElseIf parte = "95" Then
         resultado = resultado + "NwNwn"
      ElseIf parte = "96" Then
         resultado = resultado + "nWNwn"
      ElseIf parte = "97" Then
         resultado = resultado + "nwnWN"
      ElseIf parte = "98" Then
         resultado = resultado + "NwnWn"
      ElseIf parte = "99" Then
         resultado = resultado + "nWnWn"
      End If
   Next
End Sub

Private Sub calcdigitao()
   wfatorvcto = CDate(tbmenscarn!dtvcto) - CDate("07/10/1997")
   wnnumero = "0019" + Format(wfatorvcto, "0000") + Format(tbmenscarn!Vlmensal * 100, "0000000000") + "0000002880179" + Format(wboleto, "0000000000") + "17"
   j = 2
   wnro = 0
   For i = 43 To 1 Step -1
      wcalc = CInt(Mid(wnnumero, i, 1)) * j
      wnro = wnro + wcalc
      j = j + 1
      If j > 9 Then j = 2
   Next
   wresto1 = wnro Mod 11
   If wresto1 = 10 Or wresto1 = 0 Or wresto1 = 1 Then
      wresto1 = 1
   Else
      wresto1 = 11 - wresto1
   End If
End Sub

Private Sub fechaseqsant()
   On Error GoTo sai
   tbseqsant.Close
sai:
End Sub

Private Sub fechaseqbrad()
   On Error GoTo sai
   tbseqbrad.Close
sai:
End Sub

Private Sub fechaboletobb()
   On Error GoTo sai
   tbboletobb.Close
sai:
End Sub

Private Sub fechamenscarn()
   On Error GoTo sai
   tbmenscarn.Close
sai:
End Sub

Private Sub fechamenscarn1()
   On Error GoTo sai
   tbmenscarn1.Close
sai:
End Sub

Private Sub fechasocios()
   On Error GoTo sai
   tbsocios.Close
sai:
End Sub

Private Sub fechamensal()
   On Error GoTo sai
   tbmensal.Close
sai:
End Sub

Private Sub fechamascara()
   On Error GoTo sai
   tbmascara.Close
sai:
End Sub

Private Sub rptboleto_ImprimiuRegistro(Cancelar As Boolean)
   wbol1 = wbol3 + 1
   wbol2 = wbol1 + 1
   wbol3 = wbol2 + 1
   wbol1 = Format(wbol1, "0000000000")
   wbol2 = Format(wbol2, "0000000000")
   wbol3 = Format(wbol3, "0000000000")
End Sub
