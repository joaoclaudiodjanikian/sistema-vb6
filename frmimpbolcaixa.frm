VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{D2618305-B2BB-11D2-925E-444553540000}#1.5#0"; "ReportX.ocx"
Begin VB.Form frmimpbolcaixa 
   Caption         =   "Boleto de cobrança - Caixa Federal"
   ClientHeight    =   4590
   ClientLeft      =   3300
   ClientTop       =   1710
   ClientWidth     =   5040
   LinkTopic       =   "Form1"
   ScaleHeight     =   8.096
   ScaleMode       =   7  'Centimeter
   ScaleWidth      =   8.89
   Begin ReportX.ReportSection rptdetboleto 
      Height          =   16320
      Left            =   45
      Top             =   105
      Visible         =   0   'False
      Width           =   12000
      _ExtentX        =   21167
      _ExtentY        =   28787
      Begin ReportX.ReportField ReportField33 
         Height          =   195
         Left            =   9555
         TabIndex        =   17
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
      Begin ReportX.ReportField ReportField89 
         Height          =   195
         Left            =   135
         TabIndex        =   18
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
      Begin ReportX.ReportField ReportField103 
         Height          =   165
         Left            =   105
         TabIndex        =   19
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
      Begin ReportX.ReportField ReportField93 
         Height          =   165
         Left            =   135
         TabIndex        =   20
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
      Begin ReportX.ReportField ReportField27 
         Height          =   450
         Left            =   2400
         TabIndex        =   21
         Top             =   4725
         Width           =   6150
         _ExtentX        =   10848
         _ExtentY        =   794
         Campo           =   "barra11"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "X8349B"
            Size            =   18.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField34 
         Height          =   195
         Left            =   3105
         TabIndex        =   22
         Top             =   3900
         Width           =   4980
         _ExtentX        =   8784
         _ExtentY        =   344
         Campo           =   "formando"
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
      Begin ReportX.ReportField ReportField35 
         Height          =   195
         Left            =   3105
         TabIndex        =   23
         Top             =   4140
         Width           =   4980
         _ExtentX        =   8784
         _ExtentY        =   344
         Campo           =   "endres"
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
      Begin ReportX.ReportField ReportField36 
         Height          =   195
         Left            =   3105
         TabIndex        =   24
         Top             =   4380
         Width           =   4980
         _ExtentX        =   8784
         _ExtentY        =   344
         Campo           =   "cidade"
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
      Begin ReportX.ReportField ReportField37 
         Height          =   195
         Left            =   8925
         TabIndex        =   25
         Top             =   4185
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   344
         Campo           =   "cpf"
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
         Height          =   195
         Left            =   8595
         TabIndex        =   26
         Top             =   4410
         Width           =   2625
         _ExtentX        =   4630
         _ExtentY        =   344
         Campo           =   "bairrores"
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
      Begin ReportX.ReportField ReportField39 
         Height          =   450
         Left            =   2400
         TabIndex        =   27
         Top             =   5040
         Width           =   6150
         _ExtentX        =   10848
         _ExtentY        =   794
         Campo           =   "barra21"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "X8349B"
            Size            =   18.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField40 
         Height          =   195
         Left            =   10140
         TabIndex        =   28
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
      Begin ReportX.ReportField ReportField41 
         Height          =   195
         Left            =   9435
         TabIndex        =   29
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
      Begin ReportX.ReportField ReportField42 
         Height          =   195
         Left            =   9900
         TabIndex        =   30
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
      Begin ReportX.ReportField ReportField44 
         Height          =   195
         Left            =   2940
         TabIndex        =   31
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
      Begin ReportX.ReportField ReportField45 
         Height          =   165
         Left            =   4155
         TabIndex        =   32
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
      Begin ReportX.ReportField ReportField46 
         Height          =   165
         Left            =   3870
         TabIndex        =   33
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
      Begin ReportX.ReportField ReportField47 
         Height          =   165
         Left            =   4680
         TabIndex        =   34
         Top             =   1740
         Width           =   765
         _ExtentX        =   1349
         _ExtentY        =   291
         Campo           =   "Parcela1"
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
      Begin ReportX.ReportField ReportField49 
         Height          =   195
         Left            =   2940
         TabIndex        =   35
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
      Begin ReportX.ReportField ReportField50 
         Height          =   195
         Left            =   2940
         TabIndex        =   36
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
      Begin ReportX.ReportField ReportField51 
         Height          =   195
         Left            =   2940
         TabIndex        =   37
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
      Begin ReportX.ReportField ReportField52 
         Height          =   195
         Left            =   2940
         TabIndex        =   38
         Top             =   3615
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
      Begin ReportX.ReportField ReportField53 
         Height          =   210
         Left            =   6555
         TabIndex        =   39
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
      Begin ReportX.ReportField ReportField54 
         Height          =   210
         Left            =   7740
         TabIndex        =   40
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
      Begin ReportX.ReportField ReportField55 
         Height          =   210
         Left            =   8955
         TabIndex        =   41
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
      Begin ReportX.ReportField ReportField56 
         Height          =   210
         Left            =   9180
         TabIndex        =   42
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
      Begin ReportX.ReportField ReportField57 
         Height          =   210
         Left            =   5430
         TabIndex        =   43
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
      Begin ReportX.ReportField ReportField1 
         Height          =   450
         Left            =   2460
         TabIndex        =   44
         Top             =   10095
         Width           =   6150
         _ExtentX        =   10848
         _ExtentY        =   794
         Campo           =   "barra12"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "X8349B"
            Size            =   18.75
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
         Left            =   3300
         TabIndex        =   45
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
      Begin ReportX.ReportField ReportField3 
         Height          =   195
         Left            =   9720
         TabIndex        =   46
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
      Begin ReportX.ReportField ReportField4 
         Height          =   195
         Left            =   3150
         TabIndex        =   47
         Top             =   9255
         Width           =   4980
         _ExtentX        =   8784
         _ExtentY        =   344
         Campo           =   "formando"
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
      Begin ReportX.ReportField ReportField5 
         Height          =   195
         Left            =   3150
         TabIndex        =   48
         Top             =   9495
         Width           =   4980
         _ExtentX        =   8784
         _ExtentY        =   344
         Campo           =   "endres"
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
         Height          =   195
         Left            =   3150
         TabIndex        =   49
         Top             =   9735
         Width           =   4980
         _ExtentX        =   8784
         _ExtentY        =   344
         Campo           =   "cidade"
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
      Begin ReportX.ReportField ReportField7 
         Height          =   195
         Left            =   8910
         TabIndex        =   50
         Top             =   9540
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   344
         Campo           =   "cpf"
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
      Begin ReportX.ReportField ReportField8 
         Height          =   195
         Left            =   8580
         TabIndex        =   51
         Top             =   9780
         Width           =   2625
         _ExtentX        =   4630
         _ExtentY        =   344
         Campo           =   "bairrores"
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
      Begin ReportX.ReportField ReportField9 
         Height          =   450
         Left            =   2460
         TabIndex        =   52
         Top             =   10410
         Width           =   6150
         _ExtentX        =   10848
         _ExtentY        =   794
         Campo           =   "barra22"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "X8349B"
            Size            =   18.75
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
         TabIndex        =   53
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
      Begin ReportX.ReportField ReportField11 
         Height          =   195
         Left            =   9420
         TabIndex        =   54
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
      Begin ReportX.ReportField ReportField12 
         Height          =   195
         Left            =   9900
         TabIndex        =   55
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
      Begin ReportX.ReportField ReportField14 
         Height          =   195
         Left            =   3045
         TabIndex        =   56
         Top             =   7935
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
      Begin ReportX.ReportField ReportField15 
         Height          =   195
         Left            =   4185
         TabIndex        =   57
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
      Begin ReportX.ReportField ReportField16 
         Height          =   165
         Left            =   3885
         TabIndex        =   58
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
      Begin ReportX.ReportField ReportField17 
         Height          =   165
         Left            =   4710
         TabIndex        =   59
         Top             =   7110
         Width           =   765
         _ExtentX        =   1349
         _ExtentY        =   291
         Campo           =   "Parcela2"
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
      Begin ReportX.ReportField ReportField18 
         Height          =   195
         Left            =   3045
         TabIndex        =   60
         Top             =   8190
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
         Left            =   3045
         TabIndex        =   61
         Top             =   8445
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
         Left            =   3045
         TabIndex        =   62
         Top             =   8700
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
      Begin ReportX.ReportField ReportField21 
         Height          =   195
         Left            =   3045
         TabIndex        =   63
         Top             =   8955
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
      Begin ReportX.ReportField ReportField22 
         Height          =   210
         Left            =   6930
         TabIndex        =   64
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
      Begin ReportX.ReportField ReportField23 
         Height          =   210
         Left            =   8115
         TabIndex        =   65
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
      Begin ReportX.ReportField ReportField24 
         Height          =   210
         Left            =   9330
         TabIndex        =   66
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
      Begin ReportX.ReportField ReportField25 
         Height          =   210
         Left            =   9555
         TabIndex        =   67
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
      Begin ReportX.ReportField ReportField26 
         Height          =   210
         Left            =   5805
         TabIndex        =   68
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
      Begin ReportX.ReportField ReportField29 
         Height          =   450
         Left            =   2460
         TabIndex        =   69
         Top             =   15435
         Width           =   6150
         _ExtentX        =   10848
         _ExtentY        =   794
         Campo           =   "barra13"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "X8349B"
            Size            =   18.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField30 
         Height          =   165
         Left            =   3285
         TabIndex        =   70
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
      Begin ReportX.ReportField ReportField31 
         Height          =   195
         Left            =   9720
         TabIndex        =   71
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
      Begin ReportX.ReportField ReportField32 
         Height          =   195
         Left            =   3000
         TabIndex        =   72
         Top             =   14595
         Width           =   4980
         _ExtentX        =   8784
         _ExtentY        =   344
         Campo           =   "formando"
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
      Begin ReportX.ReportField ReportField48 
         Height          =   195
         Left            =   3000
         TabIndex        =   73
         Top             =   14835
         Width           =   4980
         _ExtentX        =   8784
         _ExtentY        =   344
         Campo           =   "endres"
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
      Begin ReportX.ReportField ReportField58 
         Height          =   195
         Left            =   3000
         TabIndex        =   74
         Top             =   15075
         Width           =   4980
         _ExtentX        =   8784
         _ExtentY        =   344
         Campo           =   "cidade"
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
      Begin ReportX.ReportField ReportField59 
         Height          =   195
         Left            =   8760
         TabIndex        =   75
         Top             =   14880
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   344
         Campo           =   "cpf"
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
         Left            =   8430
         TabIndex        =   76
         Top             =   15120
         Width           =   2625
         _ExtentX        =   4630
         _ExtentY        =   344
         Campo           =   "bairrores"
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
      Begin ReportX.ReportField ReportField61 
         Height          =   450
         Left            =   2460
         TabIndex        =   77
         Top             =   15750
         Width           =   6150
         _ExtentX        =   10848
         _ExtentY        =   794
         Campo           =   "barra23"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "X8349B"
            Size            =   18.75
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
         Left            =   10140
         TabIndex        =   78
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
      Begin ReportX.ReportField ReportField63 
         Height          =   195
         Left            =   9420
         TabIndex        =   79
         Top             =   12435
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
      Begin ReportX.ReportField ReportField64 
         Height          =   195
         Left            =   9900
         TabIndex        =   80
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
      Begin ReportX.ReportField ReportField66 
         Height          =   195
         Left            =   3030
         TabIndex        =   81
         Top             =   13290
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
      Begin ReportX.ReportField ReportField67 
         Height          =   195
         Left            =   4140
         TabIndex        =   82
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
      Begin ReportX.ReportField ReportField68 
         Height          =   195
         Left            =   3870
         TabIndex        =   83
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
      Begin ReportX.ReportField ReportField69 
         Height          =   195
         Left            =   4710
         TabIndex        =   84
         Top             =   12435
         Width           =   765
         _ExtentX        =   1349
         _ExtentY        =   344
         Campo           =   "Parcela3"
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
         Left            =   3030
         TabIndex        =   85
         Top             =   13545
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
      Begin ReportX.ReportField ReportField71 
         Height          =   195
         Left            =   3030
         TabIndex        =   86
         Top             =   13800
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
      Begin ReportX.ReportField ReportField72 
         Height          =   195
         Left            =   3030
         TabIndex        =   87
         Top             =   14055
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
      Begin ReportX.ReportField ReportField73 
         Height          =   195
         Left            =   3030
         TabIndex        =   88
         Top             =   14310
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
      Begin ReportX.ReportField ReportField74 
         Height          =   210
         Left            =   6825
         TabIndex        =   89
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
      Begin ReportX.ReportField ReportField75 
         Height          =   210
         Left            =   8010
         TabIndex        =   90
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
      Begin ReportX.ReportField ReportField76 
         Height          =   210
         Left            =   9225
         TabIndex        =   91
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
      Begin ReportX.ReportField ReportField77 
         Height          =   210
         Left            =   9450
         TabIndex        =   92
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
      Begin ReportX.ReportField ReportField78 
         Height          =   210
         Left            =   5700
         TabIndex        =   93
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
      Begin ReportX.ReportField ReportField82 
         Height          =   195
         Left            =   180
         TabIndex        =   94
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
      Begin ReportX.ReportField ReportField83 
         Height          =   195
         Left            =   120
         TabIndex        =   95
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
      Begin ReportX.ReportField ReportField84 
         Height          =   195
         Left            =   150
         TabIndex        =   96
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
      Begin ReportX.ReportField ReportField85 
         Height          =   165
         Left            =   105
         TabIndex        =   97
         Top             =   5070
         Width           =   1755
         _ExtentX        =   3096
         _ExtentY        =   291
         Campo           =   "formando"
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
      Begin ReportX.ReportField ReportField87 
         Height          =   195
         Left            =   165
         TabIndex        =   98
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
      Begin ReportX.ReportField ReportField88 
         Height          =   195
         Left            =   1005
         TabIndex        =   99
         Top             =   6540
         Width           =   765
         _ExtentX        =   1349
         _ExtentY        =   344
         Campo           =   "Parcela2"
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
      Begin ReportX.ReportField ReportField90 
         Height          =   195
         Left            =   135
         TabIndex        =   100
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
      Begin ReportX.ReportField ReportField91 
         Height          =   195
         Left            =   105
         TabIndex        =   101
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
      Begin ReportX.ReportField ReportField92 
         Height          =   195
         Left            =   150
         TabIndex        =   102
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
      Begin ReportX.ReportField ReportField95 
         Height          =   195
         Left            =   165
         TabIndex        =   103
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
      Begin ReportX.ReportField ReportField96 
         Height          =   195
         Left            =   1005
         TabIndex        =   104
         Top             =   11865
         Width           =   765
         _ExtentX        =   1349
         _ExtentY        =   344
         Campo           =   "Parcela3"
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
      Begin ReportX.ReportField ReportField97 
         Height          =   195
         Left            =   90
         TabIndex        =   105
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
      Begin ReportX.ReportField ReportField98 
         Height          =   195
         Left            =   90
         TabIndex        =   106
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
      Begin ReportX.ReportField ReportField99 
         Height          =   195
         Left            =   90
         TabIndex        =   107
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
      Begin ReportX.ReportField ReportField100 
         Height          =   195
         Left            =   90
         TabIndex        =   108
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
      Begin ReportX.ReportField ReportField81 
         Height          =   195
         Left            =   150
         TabIndex        =   109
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
      Begin ReportX.ReportField ReportField28 
         Height          =   165
         Left            =   3285
         TabIndex        =   113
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
      Begin ReportX.ReportField ReportField13 
         Height          =   195
         Left            =   180
         TabIndex        =   114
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
      Begin ReportX.ReportField ReportField43 
         Height          =   195
         Left            =   1020
         TabIndex        =   115
         Top             =   1185
         Width           =   765
         _ExtentX        =   1349
         _ExtentY        =   344
         Campo           =   "Parcela1"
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
         TabIndex        =   232
         Top             =   11565
         Width           =   1515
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
         TabIndex        =   231
         Top             =   11730
         Width           =   975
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
         TabIndex        =   230
         Top             =   12090
         Width           =   810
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
         TabIndex        =   229
         Top             =   12510
         Width           =   1260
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
         TabIndex        =   228
         Top             =   14445
         Width           =   825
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
         TabIndex        =   227
         Top             =   14055
         Width           =   1425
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
         TabIndex        =   226
         Top             =   13680
         Width           =   660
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
         TabIndex        =   225
         Top             =   12900
         Width           =   1005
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
         TabIndex        =   224
         Top             =   13275
         Width           =   1020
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
         TabIndex        =   223
         Top             =   15600
         Width           =   510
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
         TabIndex        =   222
         Top             =   15225
         Width           =   870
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
         TabIndex        =   221
         Top             =   14820
         Width           =   975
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
         TabIndex        =   220
         Top             =   9480
         Width           =   975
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
         TabIndex        =   219
         Top             =   9885
         Width           =   870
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
         TabIndex        =   218
         Top             =   10260
         Width           =   510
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
         TabIndex        =   217
         Top             =   7935
         Width           =   1020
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
         TabIndex        =   216
         Top             =   7560
         Width           =   1005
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
         TabIndex        =   215
         Top             =   8340
         Width           =   660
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
         TabIndex        =   214
         Top             =   8715
         Width           =   1425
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
         TabIndex        =   213
         Top             =   9105
         Width           =   825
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
         TabIndex        =   212
         Top             =   7170
         Width           =   1260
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
         TabIndex        =   211
         Top             =   6750
         Width           =   810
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
         TabIndex        =   210
         Top             =   6390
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
         TabIndex        =   209
         Top             =   6225
         Width           =   1515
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
         TabIndex        =   208
         Top             =   4110
         Width           =   975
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
         TabIndex        =   207
         Top             =   4515
         Width           =   870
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
         TabIndex        =   206
         Top             =   4890
         Width           =   510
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
         TabIndex        =   205
         Top             =   2565
         Width           =   1020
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
         TabIndex        =   204
         Top             =   2190
         Width           =   1005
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
         TabIndex        =   203
         Top             =   2970
         Width           =   660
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
         TabIndex        =   202
         Top             =   3345
         Width           =   1425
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
         TabIndex        =   201
         Top             =   3735
         Width           =   825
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
         TabIndex        =   200
         Top             =   1800
         Width           =   1260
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
         TabIndex        =   199
         Top             =   1380
         Width           =   810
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
         TabIndex        =   198
         Top             =   1020
         Width           =   975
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
         TabIndex        =   197
         Top             =   855
         Width           =   1515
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
         TabIndex        =   196
         Top             =   12675
         Width           =   915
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
         TabIndex        =   195
         Top             =   12675
         Width           =   900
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
         TabIndex        =   194
         Top             =   12675
         Width           =   780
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
         TabIndex        =   193
         Top             =   12660
         Width           =   570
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
         TabIndex        =   192
         Top             =   12300
         Width           =   615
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
         TabIndex        =   191
         Top             =   12285
         Width           =   465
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
         TabIndex        =   190
         Top             =   12285
         Width           =   675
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
         TabIndex        =   189
         Top             =   12285
         Width           =   975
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
         TabIndex        =   188
         Top             =   11505
         Width           =   810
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
         TabIndex        =   187
         Top             =   11895
         Width           =   1170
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
         TabIndex        =   186
         Top             =   12270
         Width           =   1005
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
         TabIndex        =   185
         Top             =   12675
         Width           =   765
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
         TabIndex        =   184
         Top             =   13065
         Width           =   660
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
         TabIndex        =   183
         Top             =   13455
         Width           =   1380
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
         TabIndex        =   182
         Top             =   13830
         Width           =   825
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
         TabIndex        =   181
         Top             =   14190
         Width           =   975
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
         TabIndex        =   180
         Top             =   14580
         Width           =   870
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
         TabIndex        =   179
         Top             =   15765
         Width           =   1545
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
         TabIndex        =   178
         Top             =   15510
         Width           =   1560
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
         TabIndex        =   177
         Top             =   11520
         Width           =   1530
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
         TabIndex        =   176
         Top             =   11895
         Width           =   630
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
         TabIndex        =   175
         Top             =   12285
         Width           =   900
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
         TabIndex        =   174
         Top             =   12660
         Width           =   975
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
         TabIndex        =   173
         Top             =   13065
         Width           =   2610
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
         TabIndex        =   172
         Top             =   14640
         Width           =   555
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
         TabIndex        =   171
         Top             =   15135
         Width           =   630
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
         TabIndex        =   170
         Top             =   7320
         Width           =   915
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
         TabIndex        =   169
         Top             =   7320
         Width           =   900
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
         TabIndex        =   168
         Top             =   7320
         Width           =   780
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
         TabIndex        =   167
         Top             =   7305
         Width           =   570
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
         TabIndex        =   166
         Top             =   6945
         Width           =   615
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
         TabIndex        =   165
         Top             =   6930
         Width           =   465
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
         TabIndex        =   164
         Top             =   6930
         Width           =   675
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
         TabIndex        =   163
         Top             =   6930
         Width           =   975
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
         TabIndex        =   162
         Top             =   6165
         Width           =   810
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
         TabIndex        =   161
         Top             =   6555
         Width           =   1170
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
         TabIndex        =   160
         Top             =   6930
         Width           =   1005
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
         TabIndex        =   159
         Top             =   7335
         Width           =   765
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
         TabIndex        =   158
         Top             =   7725
         Width           =   660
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
         TabIndex        =   157
         Top             =   8115
         Width           =   1380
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
         TabIndex        =   156
         Top             =   8490
         Width           =   825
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
         TabIndex        =   155
         Top             =   8850
         Width           =   975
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
         TabIndex        =   154
         Top             =   9240
         Width           =   870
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
         TabIndex        =   153
         Top             =   10410
         Width           =   1545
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
         TabIndex        =   152
         Top             =   10155
         Width           =   1560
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
         TabIndex        =   151
         Top             =   6165
         Width           =   1350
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
         TabIndex        =   150
         Top             =   6540
         Width           =   570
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
         TabIndex        =   149
         Top             =   6930
         Width           =   825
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
         TabIndex        =   148
         Top             =   7305
         Width           =   975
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
         TabIndex        =   147
         Top             =   7710
         Width           =   2610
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
         TabIndex        =   146
         Top             =   9285
         Width           =   555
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
         TabIndex        =   145
         Top             =   9780
         Width           =   630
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
         TabIndex        =   144
         Top             =   1950
         Width           =   915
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
         TabIndex        =   143
         Top             =   1950
         Width           =   900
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
         TabIndex        =   142
         Top             =   1950
         Width           =   780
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
         TabIndex        =   141
         Top             =   1935
         Width           =   570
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
         TabIndex        =   140
         Top             =   1575
         Width           =   615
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
         TabIndex        =   139
         Top             =   1560
         Width           =   465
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
         TabIndex        =   138
         Top             =   1560
         Width           =   675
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
         TabIndex        =   137
         Top             =   1560
         Width           =   975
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
         TabIndex        =   136
         Top             =   795
         Width           =   810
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
         TabIndex        =   135
         Top             =   1185
         Width           =   1170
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
         TabIndex        =   134
         Top             =   1560
         Width           =   1005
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
         TabIndex        =   133
         Top             =   1965
         Width           =   765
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
         TabIndex        =   132
         Top             =   2355
         Width           =   660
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
         TabIndex        =   131
         Top             =   2745
         Width           =   1380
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
         TabIndex        =   130
         Top             =   3120
         Width           =   825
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
         TabIndex        =   129
         Top             =   3480
         Width           =   975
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
         TabIndex        =   128
         Top             =   3870
         Width           =   870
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
         TabIndex        =   127
         Top             =   5040
         Width           =   1545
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
         TabIndex        =   126
         Top             =   4785
         Width           =   1560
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
         TabIndex        =   125
         Top             =   4410
         Width           =   630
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
         TabIndex        =   124
         Top             =   3915
         Width           =   555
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
         TabIndex        =   123
         Top             =   2340
         Width           =   2610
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
         TabIndex        =   122
         Top             =   1935
         Width           =   975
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
         TabIndex        =   121
         Top             =   1560
         Width           =   825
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
         TabIndex        =   120
         Top             =   1170
         Width           =   570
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
         TabIndex        =   119
         Top             =   795
         Width           =   1350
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
         TabIndex        =   118
         Top             =   7140
         Width           =   1170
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
         TabIndex        =   117
         Top             =   1755
         Width           =   1035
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
         TabIndex        =   116
         Top             =   1740
         Width           =   1155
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
         TabIndex        =   112
         Top             =   7125
         Width           =   1200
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
         TabIndex        =   111
         Top             =   12465
         Width           =   1170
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
         TabIndex        =   110
         Top             =   12465
         Width           =   1035
      End
      Begin VB.Image Image11 
         Height          =   5310
         Left            =   75
         Picture         =   "frmimpbolcaixa.frx":0000
         Stretch         =   -1  'True
         Top             =   270
         Width           =   11265
      End
      Begin VB.Image Image3 
         Height          =   5295
         Left            =   90
         Picture         =   "frmimpbolcaixa.frx":59EE
         Stretch         =   -1  'True
         Top             =   5640
         Width           =   11250
      End
      Begin VB.Image Image5 
         Height          =   5295
         Left            =   60
         Picture         =   "frmimpbolcaixa.frx":B3DC
         Stretch         =   -1  'True
         Top             =   10980
         Width           =   11280
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Fichas"
      Height          =   765
      Left            =   930
      TabIndex        =   13
      Top             =   975
      Width           =   3345
      Begin VB.TextBox txtficha1 
         Height          =   345
         Left            =   90
         TabIndex        =   15
         Top             =   270
         Width           =   1320
      End
      Begin VB.TextBox txtficha2 
         Height          =   345
         Left            =   1890
         TabIndex        =   14
         Top             =   270
         Width           =   1320
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "A"
         Height          =   195
         Left            =   1605
         TabIndex        =   16
         Top             =   435
         Width           =   105
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Vencimentos"
      Height          =   765
      Left            =   945
      TabIndex        =   9
      Top             =   2580
      Visible         =   0   'False
      Width           =   3345
      Begin MSMask.MaskEdBox mskdtini 
         Height          =   330
         Left            =   90
         TabIndex        =   10
         Top             =   315
         Width           =   1320
         _ExtentX        =   2328
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   10
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox mskdtfim 
         Height          =   330
         Left            =   1890
         TabIndex        =   11
         Top             =   330
         Width           =   1320
         _ExtentX        =   2328
         _ExtentY        =   582
         _Version        =   393216
         MaxLength       =   10
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         Caption         =   "A"
         Height          =   195
         Left            =   1605
         TabIndex        =   12
         Top             =   435
         Width           =   105
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Conta corrente"
      Height          =   645
      Left            =   945
      TabIndex        =   7
      Top             =   3345
      Width           =   3330
      Begin VB.ComboBox cmbcontcor 
         Height          =   315
         Left            =   60
         TabIndex        =   8
         Top             =   225
         Width           =   3135
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "Relatório"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   750
      Left            =   1950
      TabIndex        =   5
      Top             =   165
      Width           =   1290
      Begin VB.TextBox txtrelat 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   390
         Left            =   150
         TabIndex        =   0
         ToolTipText     =   "F5 próximo relatório."
         Top             =   255
         Width           =   1005
      End
   End
   Begin VB.Frame Frame5 
      Caption         =   "Contrato"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   930
      TabIndex        =   3
      Top             =   1785
      Width           =   1305
      Begin VB.TextBox txtcontrato 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   90
         MaxLength       =   6
         TabIndex        =   4
         Top             =   225
         Width           =   1140
      End
   End
   Begin VB.Frame Frame31 
      Caption         =   "Tipo Contrato"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   675
      Left            =   2670
      TabIndex        =   1
      Top             =   1800
      Width           =   1605
      Begin VB.ComboBox cmbtipocont 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         ItemData        =   "frmimpbolcaixa.frx":10DCA
         Left            =   75
         List            =   "frmimpbolcaixa.frx":10DDA
         TabIndex        =   2
         Top             =   270
         Width           =   1440
      End
   End
   Begin ReportX.ReportMain rptboleto 
      Height          =   480
      Left            =   1155
      TabIndex        =   6
      Top             =   4725
      Visible         =   0   'False
      Width           =   480
      _ExtentX        =   847
      _ExtentY        =   847
      Pagina          =   9
      Divisao         =   0,5
      Regua           =   -1  'True
      Escala          =   7
      Titulo          =   ""
      Registrado      =   0   'False
   End
End
Attribute VB_Name = "frmimpbolcaixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbseqbrad As Recordset
Dim tbsocios As Recordset
Dim tbmenscarn As Recordset
Dim tbmenscarn1 As Recordset
Dim tbmascara As Recordset
Dim tbboletos As Recordset
Dim tbmensal As Recordset
Dim wnumero As Double, wnumero1 As Double
Dim wnnum
Dim wnnumero As String * 43
Dim wnro As Integer, wcalc As Integer, wfatorvcto As Double
Dim i As Integer, j As Integer
Dim wresto As Integer, wresto1 As Integer, wdigcob As Integer, wresto2 As Integer
Dim wrestold As Integer
Dim wbloco2 As String * 10
Dim wdoc As String * 5
Dim wnome As String * 40, wendereco As String * 40, wbairro As String * 15, _
    wcid As String * 15, wuf As String * 2
Dim wmens1 As String * 40, wmens2 As String * 40, wmens3 As String * 40, _
wmens4 As String * 40, wmens5 As String * 40
Dim resultado
Dim resultado1
Dim wcampolivre

Private Sub cmbcontcor_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If cmbcontcor <> "" Then
         Set tbboleto = bdcountry.OpenRecordset("select * " _
                                    & "from boleto " _
                                    & "where contcornosso = " & cmbcontcor & " " _
                                    & "order by [nossonumero]desc")
         If Not tbboleto.EOF Then
            wnumero = tbboleto!nossonumero + 1
            wnumero1 = tbboleto!nossonumero + 1
         Else
            wnumero = 1
            wnumero1 = 1
         End If
         If txtrelat <> "" Then
            Set tbparcelas = bdcountry.OpenRecordset("select * " _
                                 & "from (parcelas INNER JOIN numficha ON parcelas.numero = numficha.fichanum and " _
                                 & "parcelas.contrato = numficha.contratonum and parcelas.tipocontparc = numficha.tipocontnum) " _
                                 & "INNER JOIN ficha ON parcelas.numero = ficha.ficha and " _
                                 & "parcelas.contrato = ficha.contratofic and parcelas.tipocontparc = ficha.tipocontfic " _
                                 & "where relatorio = " & txtrelat & " and " _
                                 & "devolucao <> 'Excluída' and formpag = 'Boleto' " _
                                 & "order by [numero], [dtvcto]")
         Else
            Set tbparcelas = bdcountry.OpenRecordset("select * " _
                                 & "from parcelas inner join ficha on parcelas.numero = ficha.ficha and " _
                                 & "parcelas.contrato = ficha.contratofic and parcelas.tipocontparc = ficha.tipocontfic " _
                                 & "where numero >= " & txtficha1 & " and numero <= " & txtficha2 & " and " _
                                 & "contrato = " & txtcontrato & " and tipocontparc = '" & cmbtipocont & "' and " _
                                 & "devolucao <> 'Excluída' and formpag = 'Boleto' " _
                                 & "order by [numero], [dtvcto]")
         End If
         If MsgBox("Gerar números para os boletos", vbYesNo, "ISO FORMATURAS") = vbYes Then
            If Not tbparcelas.EOF Then
               Do While Not tbparcelas.EOF
                  Set tbparc = bdcountry.OpenRecordset("select * " _
                           & "from parcelas " _
                           & "where numero = " & tbparcelas!Numero & " and " _
                           & "contrato = " & tbparcelas!contrato & " and tipocontparc = '" & tbparcelas!tipocontparc & "' and " _
                           & "format(dtvcto, 'yyyymmdd') = " & Format(tbparcelas!dtvcto, "yyyymmdd") & "")
                  tbparc.Edit
                  tbparc!boleto = wnumero
                  tbparc!observacao = "24" + Format(wnumero, "")
                  tbparc.Update
                  wnumero = wnumero + 1
                  tbparcelas.MoveNext
               Loop
            End If
         End If
         If txtrelat <> "" Then
            Set tbparcelas = bdcountry.OpenRecordset("select * " _
                                 & "from (parcelas INNER JOIN numficha ON parcelas.numero = numficha.fichanum and " _
                                 & "parcelas.contrato = numficha.contratonum and parcelas.tipocontparc = numficha.tipocontnum) " _
                                 & "INNER JOIN ficha ON parcelas.numero = ficha.ficha and " _
                                 & "parcelas.contrato = ficha.contratofic and parcelas.tipocontparc = ficha.tipocontfic " _
                                 & "where relatorio = " & txtrelat & " and " _
                                 & "devolucao <> 'Excluída' and formpag = 'Boleto' " _
                                 & "order by [numero], [dtvcto]")
         Else
            Set tbparcelas = bdcountry.OpenRecordset("select * " _
                                 & "from parcelas inner join ficha on parcelas.numero = ficha.ficha and " _
                                 & "parcelas.contrato = ficha.contratofic and parcelas.tipocontparc = ficha.tipocontfic " _
                                 & "where numero >= " & txtficha1 & " and numero <= " & txtficha2 & " and " _
                                 & "contrato = " & txtcontrato & " and tipocontparc = '" & cmbtipocont & "' and " _
                                 & "devolucao <> 'Excluída' and formpag = 'Boleto' " _
                                 & "order by [numero], [dtvcto]")
         End If
'         If txtrelat <> "" Then
'            Set tbparcelas = bdcountry.OpenRecordset("select * " _
                                 & "from (parcelas INNER JOIN numficha ON parcelas.numero = numficha.fichanum and parcelas.contrato = numficha.contratonum) " _
                                 & "INNER JOIN ficha ON parcelas.numero = ficha.ficha and parcelas.contrato and = ficha.contratofic " _
                                 & "where relatorio = " & txtrelat & " and " _
                                 & "devolucao <> 'Excluída' and formpag = 'Boleto' " _
                                 & "order by [numero], [dtvcto]")
'         Else
'            Set tbparcelas = bdcountry.OpenRecordset("select * " _
                                 & "from parcelas inner join ficha on parcelas.numero = ficha.ficha and parcelas.contrato = ficha.contratofic " _
                                 & "where numero >= " & txtficha1 & " and numero <= " & txtficha2 & " and " _
                                 & "contrato = " & txtcontrato & " and tipocontparc = '" & cmbtipocont & "' and " _
                                 & "devolucao <> 'Excluída' and formpag = 'Boleto' " _
                                 & "order by [numero], [dtvcto]")
'         End If
         If Not tbparcelas.EOF Then
            Set tbparcnum = bdcountry.OpenRecordset("select * " _
                                 & "from parcelas  " _
                                 & "where numero = " & tbparcelas!Numero & " and formpag = 'Boleto' and " _
                                 & "contrato = " & tbparcelas!contrato & " and tipocontparc = '" & tbparcelas!tipocontparc & "' " _
                                 & "order by [cheque]desc")
            'gerararquivo
            Set tbbancos = bdcountry.OpenRecordset("select * " _
                                 & "from contcor " _
                                 & "where contcor = " & cmbcontcor & "")
            Set rptboleto.Recordset = tbparcelas
            lbldtdoc = Format(Now, "dd/mm/yyyy")
            lbldtproc = Format(Now, "dd/mm/yyyy")
            lbldtdoc1 = Format(Now, "dd/mm/yyyy")
            lbldtproc1 = Format(Now, "dd/mm/yyyy")
            lbldtdoc2 = Format(Now, "dd/mm/yyyy")
            lbldtproc2 = Format(Now, "dd/mm/yyyy")
            Set tbmensagem = bdcountry.OpenRecordset("select * from mensagem_recibo")
            'Set tbmensagem_recibo = bdcountry.OpenRecordset("select * from mensagem_recibo")
            'lbldocumento = Format(wnumero, "0000000000000")
            rptboleto.Ativar
         End If
         If txtrelat <> "" Then
            Set tbparcelas = bdcountry.OpenRecordset("select * " _
                                 & "from (parcelas INNER JOIN numficha ON parcelas.numero = numficha.fichanum and parcelas.contrato = numficha.contratonum) " _
                                 & "INNER JOIN ficha ON parcelas.numero = ficha.ficha and parcelas.contrato = ficha.contratofic " _
                                 & "where relatorio = " & txtrelat & " and " _
                                 & "devolucao <> 'Excluída' and formpag = 'Boleto' " _
                                 & "order by [numero], [dtvcto]")
         Else
            Set tbparcelas = bdcountry.OpenRecordset("select * " _
                                 & "from parcelas inner join ficha on parcelas.numero = ficha.ficha and parcelas.contrato = ficha.contratofic " _
                                 & "where numero >= " & txtficha1 & " and numero <= " & txtficha2 & " and " _
                                 & "contrato = " & txtcontrato & " and tipocontparc = '" & cmbtipocont & "' and " _
                                 & "devolucao <> 'Excluída' and formpag = 'Boleto' " _
                                 & "order by [numero], [dtvcto]")
         End If
         If Not tbparcelas.EOF Then
            tbparcelas.MoveLast
            If tbparcelas!boleto > tbboleto!nossonumero Then bdcountry.Execute "update boleto set nossonumero = " & tbparcelas!boleto & " where contcornosso = " & cmbcontcor & ""
         End If
      Else
         MsgBox "Escolha uma conta corrente", vbInformation, "Atenção"
      End If
   End If
End Sub

Private Sub cmbtipocont_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then cmbcontcor.SetFocus
End Sub

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "IMPRIME BOLETOS"
   Set tbbancos = bdcountry.OpenRecordset("select * from contcor where agencia = '0318' order by [contcor]")
   If Not tbbancos.EOF Then
      i = 0
      Do While Not tbbancos.EOF
         cmbcontcor.List(i) = tbbancos!contcor
         i = i + 1
         tbbancos.MoveNext
      Loop
   End If
End Sub

Private Sub rptboleto_FormulaCampo(ByVal Campo As String, Valor As Variant)
   Select Case Campo
      Case "numero1"
         If Not tbparcelas.EOF Then
            verparc
            If Not tbparc.EOF Then Valor = Format(tbparc!contrato, "") + "-" + Format(tbparc!Numero, "")
         End If
      Case "Parcela1"
         If Not tbparcelas.EOF Then
            verparc
            If Not tbparc.EOF Then Valor = Format(tbparcelas!cheque, "00") + "/" + Format(tbparcnum!cheque, "00")
         End If
      Case "dtvcto1"
         If Not tbparcelas.EOF Then
            verparc
            If Not tbparc.EOF Then Valor = tbparcelas!dtvcto
         End If
      Case "bloco1"
         If Not tbparcelas.EOF Then
            wcampolivre = "104921712"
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
            Valor = "10492.1712" + Format(IIf(wresto1 = 10, 0, wresto1), "0")
         End If
      Case "bloco2"
         If Not tbparcelas.EOF Then
            wcampolivre = "60" + Mid(Format(tbparcelas!boleto, "000000000000000"), 1, 3) + "2" + Mid(Format(tbparcelas!boleto, "000000000000000"), 4, 3) + "4"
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
            Valor = "60" + Mid(Format(tbparcelas!boleto, "000000000000000"), 1, 3) + ".2" + Mid(Format(tbparcelas!boleto, "000000000000000"), 4, 3) + "4" + Format(IIf(wresto1 = 10, 0, wresto1), "0")
         End If
      Case "bloco3"
         If Not tbparcelas.EOF Then
            wcampolivre = "2171260" + Mid(Format(tbparcelas!boleto, "000000000000000"), 1, 3) + "2" + Mid(Format(tbparcelas!boleto, "000000000000000"), 4, 3) + "4" + Mid(Format(tbparcelas!boleto, "000000000000000"), 7, 9)
            wnro = 0
            j = 2
            For i = 24 To 1 Step -1
               wcalc = CInt(Mid(wcampolivre, i, 1)) * j
               wnro = wnro + wcalc
               If j = 9 Then
                  j = 2
               Else
                  j = j + 1
               End If
            Next
            wresto = wnro Mod 11
            wresto = 11 - wresto
            wcampolivre = Mid(Format(tbparcelas!boleto, "000000000000000"), 7, 9) + Format(IIf(wresto > 9, 0, wresto), "0")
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
            Valor = Mid(Format(tbparcelas!boleto, "000000000000000"), 7, 5) + "." + Mid(Format(tbparcelas!boleto, "000000000000000"), 12, 4) + Format(IIf(wresto > 9, 0, wresto), "0") + Format(IIf(wresto1 > 9, 0, wresto1), "0")
         End If
      Case "digitao1"
         If Not tbparcelas.EOF Then
            calcdigitao
            Valor = Format(wresto1, "0")
         End If
      Case "bloco4"
         If Not tbparcelas.EOF Then Valor = Format(wfatorvcto, "0000") + Format(tbparcelas!Valor * 100, "0000000000")
      Case "agcodced1"
         If Not tbparcelas.EOF Then Valor = Format(tbbancos!agencia, "0000") + "/" + "217126-0"
      Case "nossonumero1"
         If Not tbparcelas.EOF Then
            wcampolivre = "24" + Format(tbparcelas!boleto, "000000000000000")
            wnro = 0
            j = 2
            For i = 17 To 1 Step -1
               wcalc = CInt(Mid(wcampolivre, i, 1)) * j
               wnro = wnro + wcalc
               If j = 9 Then
                  j = 2
               Else
                  j = j + 1
               End If
            Next
            wresto1 = wnro Mod 11
            wresto1 = 11 - wresto1
            Valor = "24/" + Format(tbparcelas!boleto, "000000000000000") + "-" + Format(IIf(wresto1 > 9, 0, wresto1), "0")
         End If
      Case "carteira1"
         If Not tbparcelas.EOF Then Valor = IIf(tbbancos!carteira = 1, "01", "SR")
      Case "valordoc1"
         If Not tbparcelas.EOF Then Valor = tbparcelas!Valor
      Case "mensagem1"
         If Not tbparcelas.EOF Then If Not tbmensagem.EOF Then Valor = tbmensagem!mens1
      Case "mensagem2"
         If Not tbparcelas.EOF Then If Not tbmensagem.EOF Then Valor = tbmensagem!mens2
      Case "mensagem3"
         If Not tbparcelas.EOF Then If Not tbmensagem.EOF Then Valor = tbmensagem!mens3
      Case "mensagem4"
         If Not tbparcelas.EOF Then If Not tbmensagem.EOF Then Valor = tbmensagem!mens4
      Case "mensagem5"
         If Not tbparcelas.EOF Then If Not tbmensagem.EOF Then Valor = tbmensagem!mens5
      Case "formando"
         If Not tbparcelas.EOF Then
            Set tbficha = bdcountry.OpenRecordset("select * from ficha " _
                              & "where ficha = " & tbparcelas!Numero & " and " _
                              & "contratofic = " & tbparcelas!contrato & " and tipocontfic = '" & tbparcelas!tipocontparc & "'")
            If Not tbficha.EOF Then
               tbficha.Edit
               tbficha!impbol = "S"
               tbficha.Update
            End If
            Valor = IIf(Not IsNull(tbficha!nomesac) And tbficha!nomesac <> "", tbficha!nomesac, tbficha!formando)
         End If
      Case "cpf"
         If Not tbparcelas.EOF Then Valor = IIf(Not IsNull(tbficha!nomesac) And tbficha!nomesac <> "", tbficha!cpfsac, tbficha!cpf)
      Case "endres"
         If Not tbparcelas.EOF Then
            If Not IsNull(tbficha!nomesac) And tbficha!nomesac <> "" Then
               Valor = tbficha!endsac + ", " + tbficha!numsac + IIf(Not IsNull(tbficha!blocosac) And tbficha!blocosac <> "", " BL " + tbficha!blocosac, "") + IIf(Not IsNull(tbficha!aptosac) And tbficha!aptosac <> "", " APTO " + tbficha!aptosac, "")
            Else
               Valor = tbficha!endres + ", " + tbficha!numres + IIf(Not IsNull(tbficha!blocores) And tbficha!blocores <> "", " BL " + tbficha!blocores, "") + IIf(Not IsNull(tbficha!aptores) And tbficha!aptores <> "", " APTO " + tbficha!aptores, "")
            End If
         End If
      Case "bairrores"
         If Not tbparcelas.EOF Then Valor = IIf(Not IsNull(tbficha!nomesac) And tbficha!nomesac <> "", tbficha!bairrosac, tbficha!bairrores)
      Case "cidade"
         If Not tbparcelas.EOF Then
            If Not IsNull(tbficha!nomesac) And tbficha!nomesac <> "" Then
               Valor = tbficha!cepsac + "  " + tbficha!cidadesac + " - " + tbficha!ufsac
            Else
               Valor = tbficha!cepres + "  " + tbficha!cidaderes + " - " + tbficha!ufres
            End If
         End If
      Case "barra11"
         If Not tbparcelas.EOF Then
            calcdigitao
            wcampolivre = "2171260" + Mid(Format(tbparcelas!boleto, "000000000000000"), 1, 3) + "2" + Mid(Format(tbparcelas!boleto, "000000000000000"), 4, 3) + "4" + Mid(Format(tbparcelas!boleto, "000000000000000"), 7, 9)
            wnro = 0
            j = 2
            For i = 24 To 1 Step -1
               wcalc = CInt(Mid(wcampolivre, i, 1)) * j
               wnro = wnro + wcalc
               If j = 9 Then
                  j = 2
               Else
                  j = j + 1
               End If
            Next
            wresto = wnro Mod 11
            wresto = 11 - wresto
            resultado = "<"
            resultado1 = "1049" + Format(wresto1, "0") + Format(wfatorvcto, "0000") + Format(tbparcelas!Valor * 100, "0000000000") + "2171260" + Mid(Format(tbparcelas!boleto, "000000000000000"), 1, 3) + "2" + Mid(Format(tbparcelas!boleto, "000000000000000"), 4, 3) + "4" + Mid(Format(tbparcelas!boleto, "000000000000000"), 7, 9) + Format(IIf(wresto > 9, 0, wresto), "0")
            geracodbar
            Valor = resultado + ">"
         End If
      Case "barra21"
         If Not tbparcelas.EOF Then
            calcdigitao
            wcampolivre = "2171260" + Mid(Format(tbparcelas!boleto, "000000000000000"), 1, 3) + "2" + Mid(Format(tbparcelas!boleto, "000000000000000"), 4, 3) + "4" + Mid(Format(tbparcelas!boleto, "000000000000000"), 7, 9)
            wnro = 0
            j = 2
            For i = 24 To 1 Step -1
               wcalc = CInt(Mid(wcampolivre, i, 1)) * j
               wnro = wnro + wcalc
               If j = 9 Then
                  j = 2
               Else
                  j = j + 1
               End If
            Next
            wresto = wnro Mod 11
            wresto = 11 - wresto
            resultado = "<"
            resultado1 = "1049" + Format(wresto1, "0") + Format(wfatorvcto, "0000") + Format(tbparcelas!Valor * 100, "0000000000") + "2171260" + Mid(Format(tbparcelas!boleto, "000000000000000"), 1, 3) + "2" + Mid(Format(tbparcelas!boleto, "000000000000000"), 4, 3) + "4" + Mid(Format(tbparcelas!boleto, "000000000000000"), 7, 9) + Format(IIf(wresto > 9, 0, wresto), "0")
            geracodbar
            Valor = resultado + ">"
            tbparcelas.MoveNext
         End If
      Case "numero2"
         If Not tbparcelas.EOF Then
            verparc
            If Not tbparc.EOF Then Valor = Format(tbparc!contrato, "") + "-" + Format(tbparc!Numero, "")
         End If
      Case "Parcela2"
         If Not tbparcelas.EOF Then
            verparc
            If Not tbparc.EOF Then Valor = Format(tbparcelas!cheque, "00") + "/" + Format(tbparcnum!cheque, "00")
            wnome = IIf(Not IsNull(tbficha!nomesac) And tbficha!nomesac <> "", tbficha!nomesac, tbficha!formando)
         End If
      Case "dtvcto2"
         If Not tbparcelas.EOF Then
            verparc
            If Not tbparc.EOF Then Valor = tbparcelas!dtvcto
         End If
      Case "bloco5"
         If Not tbparcelas.EOF Then
            wcampolivre = "104921712"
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
            Valor = "10492.1712" + Format(IIf(wresto1 = 10, 0, wresto1), "0")
         End If
      Case "bloco6"
         If Not tbparcelas.EOF Then
            wcampolivre = "60" + Mid(Format(tbparcelas!boleto, "000000000000000"), 1, 3) + "2" + Mid(Format(tbparcelas!boleto, "000000000000000"), 4, 3) + "4"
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
            Valor = "60" + Mid(Format(tbparcelas!boleto, "000000000000000"), 1, 3) + ".2" + Mid(Format(tbparcelas!boleto, "000000000000000"), 4, 3) + "4" + Format(IIf(wresto1 = 10, 0, wresto1), "0")
         End If
      Case "bloco7"
         If Not tbparcelas.EOF Then
            wcampolivre = "2171260" + Mid(Format(tbparcelas!boleto, "000000000000000"), 1, 3) + "2" + Mid(Format(tbparcelas!boleto, "000000000000000"), 4, 3) + "4" + Mid(Format(tbparcelas!boleto, "000000000000000"), 7, 9)
            wnro = 0
            j = 2
            For i = 24 To 1 Step -1
               wcalc = CInt(Mid(wcampolivre, i, 1)) * j
               wnro = wnro + wcalc
               If j = 9 Then
                  j = 2
               Else
                  j = j + 1
               End If
            Next
            wresto = wnro Mod 11
            wresto = 11 - wresto
            wcampolivre = Mid(Format(tbparcelas!boleto, "000000000000000"), 7, 9) + Format(IIf(wresto > 9, 0, wresto), "0")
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
            Valor = Mid(Format(tbparcelas!boleto, "000000000000000"), 7, 5) + "." + Mid(Format(tbparcelas!boleto, "000000000000000"), 12, 4) + Format(IIf(wresto > 9, 0, wresto), "0") + Format(IIf(wresto1 > 9, 0, wresto1), "0")
         End If
      Case "digitao2"
         If Not tbparcelas.EOF Then
            calcdigitao
            Valor = Format(wresto1, "0")
         End If
      Case "bloco8"
         If Not tbparcelas.EOF Then Valor = Format(wfatorvcto, "0000") + Format(tbparcelas!Valor * 100, "0000000000")
      Case "agcodced2"
         If Not tbparcelas.EOF Then Valor = Format(tbbancos!agencia, "0000") + "/" + "217126-0"
      Case "nossonumero2"
         If Not tbparcelas.EOF Then
            wcampolivre = "24" + Format(tbparcelas!boleto, "000000000000000")
            wnro = 0
            j = 2
            For i = 17 To 1 Step -1
               wcalc = CInt(Mid(wcampolivre, i, 1)) * j
               wnro = wnro + wcalc
               If j = 9 Then
                  j = 2
               Else
                  j = j + 1
               End If
            Next
            wresto1 = wnro Mod 11
            wresto1 = 11 - wresto1
            Valor = "24/" + Format(tbparcelas!boleto, "000000000000000") + "-" + Format(IIf(wresto1 > 9, 0, wresto1), "0")
         End If
      Case "carteira2"
         If Not tbparcelas.EOF Then Valor = IIf(tbbancos!carteira = 1, "01", "SR")
      Case "valordoc2"
         If Not tbparcelas.EOF Then Valor = tbparcelas!Valor
      Case "formando2"
         Valor = wnome
      Case "barra12"
         If Not tbparcelas.EOF Then
            calcdigitao
            wcampolivre = "2171260" + Mid(Format(tbparcelas!boleto, "000000000000000"), 1, 3) + "2" + Mid(Format(tbparcelas!boleto, "000000000000000"), 4, 3) + "4" + Mid(Format(tbparcelas!boleto, "000000000000000"), 7, 9)
            wnro = 0
            j = 2
            For i = 24 To 1 Step -1
               wcalc = CInt(Mid(wcampolivre, i, 1)) * j
               wnro = wnro + wcalc
               If j = 9 Then
                  j = 2
               Else
                  j = j + 1
               End If
            Next
            wresto = wnro Mod 11
            wresto = 11 - wresto
            resultado = "<"
            resultado1 = "1049" + Format(wresto1, "0") + Format(wfatorvcto, "0000") + Format(tbparcelas!Valor * 100, "0000000000") + "2171260" + Mid(Format(tbparcelas!boleto, "000000000000000"), 1, 3) + "2" + Mid(Format(tbparcelas!boleto, "000000000000000"), 4, 3) + "4" + Mid(Format(tbparcelas!boleto, "000000000000000"), 7, 9) + Format(IIf(wresto > 9, 0, wresto), "0")
            geracodbar
            Valor = resultado + ">"
         End If
      Case "barra22"
         If Not tbparcelas.EOF Then
            calcdigitao
            wcampolivre = "2171260" + Mid(Format(tbparcelas!boleto, "000000000000000"), 1, 3) + "2" + Mid(Format(tbparcelas!boleto, "000000000000000"), 4, 3) + "4" + Mid(Format(tbparcelas!boleto, "000000000000000"), 7, 9)
            wnro = 0
            j = 2
            For i = 24 To 1 Step -1
               wcalc = CInt(Mid(wcampolivre, i, 1)) * j
               wnro = wnro + wcalc
               If j = 9 Then
                  j = 2
               Else
                  j = j + 1
               End If
            Next
            wresto = wnro Mod 11
            wresto = 11 - wresto
            resultado = "<"
            resultado1 = "1049" + Format(wresto1, "0") + Format(wfatorvcto, "0000") + Format(tbparcelas!Valor * 100, "0000000000") + "2171260" + Mid(Format(tbparcelas!boleto, "000000000000000"), 1, 3) + "2" + Mid(Format(tbparcelas!boleto, "000000000000000"), 4, 3) + "4" + Mid(Format(tbparcelas!boleto, "000000000000000"), 7, 9) + Format(IIf(wresto > 9, 0, wresto), "0")
            geracodbar
            Valor = resultado + ">"
            tbparcelas.MoveNext
         End If
      Case "numero3"
         If Not tbparcelas.EOF Then
            verparc
            If Not tbparc.EOF Then Valor = Format(tbparc!contrato, "") + "-" + Format(tbparc!Numero, "")
         End If
      Case "Parcela3"
         If Not tbparcelas.EOF Then
            verparc
            If Not tbparc.EOF Then Valor = Format(tbparcelas!cheque, "00") + "/" + Format(tbparcnum!cheque, "00")
            wnome = IIf(Not IsNull(tbficha!nomesac) And tbficha!nomesac <> "", tbficha!nomesac, tbficha!formando)
         End If
      Case "formando3"
         Valor = wnome
      Case "dtvcto3"
         If Not tbparcelas.EOF Then
            verparc
            If Not tbparc.EOF Then Valor = tbparcelas!dtvcto
         End If
      Case "bloco9"
         If Not tbparcelas.EOF Then
            wcampolivre = "104921712"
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
            Valor = "10492.1712" + Format(IIf(wresto1 = 10, 0, wresto1), "0")
         End If
      Case "bloco10"
         If Not tbparcelas.EOF Then
            wcampolivre = "60" + Mid(Format(tbparcelas!boleto, "000000000000000"), 1, 3) + "2" + Mid(Format(tbparcelas!boleto, "000000000000000"), 4, 3) + "4"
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
            Valor = "60" + Mid(Format(tbparcelas!boleto, "000000000000000"), 1, 3) + ".2" + Mid(Format(tbparcelas!boleto, "000000000000000"), 4, 3) + "4" + Format(IIf(wresto1 = 10, 0, wresto1), "0")
         End If
      Case "bloco11"
         If Not tbparcelas.EOF Then
            wcampolivre = "2171260" + Mid(Format(tbparcelas!boleto, "000000000000000"), 1, 3) + "2" + Mid(Format(tbparcelas!boleto, "000000000000000"), 4, 3) + "4" + Mid(Format(tbparcelas!boleto, "000000000000000"), 7, 9)
            wnro = 0
            j = 2
            For i = 24 To 1 Step -1
               wcalc = CInt(Mid(wcampolivre, i, 1)) * j
               wnro = wnro + wcalc
               If j = 9 Then
                  j = 2
               Else
                  j = j + 1
               End If
            Next
            wresto = wnro Mod 11
            wresto = 11 - wresto
            wcampolivre = Mid(Format(tbparcelas!boleto, "000000000000000"), 7, 9) + Format(IIf(wresto > 9, 0, wresto), "0")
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
            Valor = Mid(Format(tbparcelas!boleto, "000000000000000"), 7, 5) + "." + Mid(Format(tbparcelas!boleto, "000000000000000"), 12, 4) + Format(IIf(wresto > 9, 0, wresto), "0") + Format(IIf(wresto1 > 9, 0, wresto1), "0")
         End If
      Case "digitao3"
         If Not tbparcelas.EOF Then
            calcdigitao
            Valor = Format(wresto1, "0")
         End If
      Case "bloco12"
         If Not tbparcelas.EOF Then Valor = Format(wfatorvcto, "0000") + Format(tbparcelas!Valor * 100, "0000000000")
      Case "agcodced3"
         If Not tbparcelas.EOF Then Valor = Format(tbbancos!agencia, "0000") + "/" + "217126-0"
      Case "nossonumero3"
         If Not tbparcelas.EOF Then
            wcampolivre = "24" + Format(tbparcelas!boleto, "000000000000000")
            wnro = 0
            j = 2
            For i = 17 To 1 Step -1
               wcalc = CInt(Mid(wcampolivre, i, 1)) * j
               wnro = wnro + wcalc
               If j = 9 Then
                  j = 2
               Else
                  j = j + 1
               End If
            Next
            wresto1 = wnro Mod 11
            wresto1 = 11 - wresto1
            Valor = "24/" + Format(tbparcelas!boleto, "000000000000000") + "-" + Format(IIf(wresto1 > 9, 0, wresto1), "0")
         End If
      Case "carteira3"
         If Not tbparcelas.EOF Then Valor = IIf(tbbancos!carteira = 1, "01", "SR")
      Case "valordoc3"
         If Not tbparcelas.EOF Then Valor = tbparcelas!Valor
      Case "barra13"
         If Not tbparcelas.EOF Then
            calcdigitao
            wcampolivre = "2171260" + Mid(Format(tbparcelas!boleto, "000000000000000"), 1, 3) + "2" + Mid(Format(tbparcelas!boleto, "000000000000000"), 4, 3) + "4" + Mid(Format(tbparcelas!boleto, "000000000000000"), 7, 9)
            wnro = 0
            j = 2
            For i = 24 To 1 Step -1
               wcalc = CInt(Mid(wcampolivre, i, 1)) * j
               wnro = wnro + wcalc
               If j = 9 Then
                  j = 2
               Else
                  j = j + 1
               End If
            Next
            wresto = wnro Mod 11
            wresto = 11 - wresto
            resultado = "<"
            resultado1 = "1049" + Format(wresto1, "0") + Format(wfatorvcto, "0000") + Format(tbparcelas!Valor * 100, "0000000000") + "2171260" + Mid(Format(tbparcelas!boleto, "000000000000000"), 1, 3) + "2" + Mid(Format(tbparcelas!boleto, "000000000000000"), 4, 3) + "4" + Mid(Format(tbparcelas!boleto, "000000000000000"), 7, 9) + Format(IIf(wresto > 9, 0, wresto), "0")
            geracodbar
            Valor = resultado + ">"
         End If
      Case "barra23"
         If Not tbparcelas.EOF Then
            calcdigitao
            wcampolivre = "2171260" + Mid(Format(tbparcelas!boleto, "000000000000000"), 1, 3) + "2" + Mid(Format(tbparcelas!boleto, "000000000000000"), 4, 3) + "4" + Mid(Format(tbparcelas!boleto, "000000000000000"), 7, 9)
            wnro = 0
            j = 2
            For i = 24 To 1 Step -1
               wcalc = CInt(Mid(wcampolivre, i, 1)) * j
               wnro = wnro + wcalc
               If j = 9 Then
                  j = 2
               Else
                  j = j + 1
               End If
            Next
            wresto = wnro Mod 11
            wresto = 11 - wresto
            resultado = "<"
            resultado1 = "1049" + Format(wresto1, "0") + Format(wfatorvcto, "0000") + Format(tbparcelas!Valor * 100, "0000000000") + "2171260" + Mid(Format(tbparcelas!boleto, "000000000000000"), 1, 3) + "2" + Mid(Format(tbparcelas!boleto, "000000000000000"), 4, 3) + "4" + Mid(Format(tbparcelas!boleto, "000000000000000"), 7, 9) + Format(IIf(wresto > 9, 0, wresto), "0")
            geracodbar
            Valor = resultado + ">"
         End If
   End Select
End Sub

Private Sub txtcontrato_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then cmbtipocont.SetFocus
End Sub

Private Sub txtficha1_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then txtficha2.SetFocus
End Sub

Private Sub txtficha2_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then txtcontrato.SetFocus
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

Private Sub gerararquivo()
   Open "caixa" + Format(Now, "ddmm") + Format(Time, "hhmmss") + ".txt" For Output As #1
   Set tbmensagem = bdcountry.OpenRecordset("select * from mensagem")
   Set tbbancos = bdcountry.OpenRecordset("select * " _
                        & "from contcor " _
                        & "where contcor = " & cmbcontcor & "")
   Set tblote_arq = bdcountry.OpenRecordset("select * from lote_arq where contcorarq = " & cmbcontcor & " order by lotearq desc")
   Set tblote_reg = bdcountry.OpenRecordset("select * from lote_reg where contcorreg = " & cmbcontcor & " order by lote_reg desc")
   'header de arquivo - 0
   Print #1, "10400000         2010772780001200000000000000000000000318221712600000000IVAN SANTOS DE OLIVEIRA - ME  CAIXA ECONOMICA FEDERAL                 1" + Format(Now, "ddmmyyyy") + Format(Time, "hhmmss") + _
            Format(tblote_reg!lote_reg, "000000") + "05000000" + Space(20) + "REMESSA-TESTE" + Space(36)
   'header de lote - 1
   Print #1, "104" + Format(tblote_arq!lotearq, "0000") + "1R0200030 20010772780001202171260000000000000000318221712600000000IVAN SANTOS DE OLIVEIRA - ME                                                                                  00000001" + Format(Now, "ddmmyyyy") + "00000000" + Space(33)
   If txtrelat <> "" Then
      Set tbparcelas = bdcountry.OpenRecordset("select * " _
                           & "from (parcelas INNER JOIN numficha ON parcelas.numero = numficha.fichanum) " _
                           & "INNER JOIN ficha ON parcelas.numero = ficha.ficha " _
                           & "where relatorio = " & txtrelat & " and " _
                           & "devolucao <> 'E' and formpag = 'Boleto' " _
                           & "order by [numero], [dtvcto]")
   Else
       Set tbparcelas = bdcountry.OpenRecordset("select * " _
                           & "from parcelas inner join ficha on parcelas.numero = ficha.ficha " _
                           & "where numero >= " & txtficha1 & " and numero <= " & txtficha2 & " and " _
                           & "contrato = " & txtcontrato & " and tipocontparc = '" & cmbtipocont & "' and " _
                           & "devolucao <> 'E' and formpag = 'Boleto' " _
                           & "order by [numero], [dtvcto]")
   End If
   If Not tbparcelas.EOF Then
      bdcountry.Execute "update parcelas set " _
                       & "contcorparc = '" & cmbcontcor & "' " _
                       & "where numero = " & tbparcelas!Numero & " and " _
                       & "contrato = " & tbparcelas!contrato & " and " _
                       & "tipocontparc = '" & tbparcelas!tipocontparc & "' and " _
                       & "formpag = 'Boleto'"
      Set tbmensagem_recibo = bdcountry.OpenRecordset("select * from mensagem_recibo")
      i = 1
      Do While Not tbparcelas.EOF
'         wnumero1 = Format(tbbancos!contcor, "0000000000000")
         Set tbparc = bdcountry.OpenRecordset("select * " _
                              & "from parcelas inner join ficha on parcelas.numero = ficha.ficha " _
                              & "where numero = " & tbparcelas!Numero & " and formpag = 'Boleto' and " _
                              & "contrato = " & tbparcelas!contrato & " and " _
                              & "tipocontparc = '" & tbparcelas!tipocontparc & "' " _
                              & "order by [cheque]desc")
         If Not tbparc.EOF Then
            wdoc = Format(tbparcelas!cheque, "00") + "/" + Format(tbparc!cheque, "00")
         Else
            wdoc = ""
         End If
         If Not IsNull(tbparc!nomesac) And tbparc!nomesac <> "" Then
            wnome = tbparc!nomesac
            wendereco = tbparc!endsac
            wbairro = Mid(tbparc!bairrosac, 1, 15)
            wcid = Mid(tbparc!cidadesac, 1, 15)
            wuf = tbparc!ufsac
         Else
            wnome = tbparc!formando
            wendereco = tbparc!endres
            wbairro = Mid(tbparc!bairrores, 1, 15)
            wcid = Mid(tbparc!cidaderes, 1, 15)
            wuf = tbparc!ufres
         End If
         vtexconv = "": removeacentos (wnome)
         vtexconv1 = "": removeacentos1 (wendereco)
         vtexconv2 = "": removeacentos2 (wbairro)
         'detalhe segmento P - 3
         Print #1, "104" + Format(tblote_arq!lotearq, "0000") + "3" + Format(i, "00000") + "P 010031822171260000000000024" + Format(tbparcelas!boleto, "000000000000000") + "12220" + _
                  Trim(Format(tbparcelas!Numero, "######")) + Trim(wdoc) + Space(11 - Len(Trim(Format(tbparcelas!Numero, "######")) + Trim(wdoc))) + "    " + Format(tbparcelas!dtvcto, "ddmmyyyy") + Format(tbparc!Valor * 100, "000000000000000") + "00318202N" + _
                  Format(Now, "ddmmyyyy") + "2" + Format(tbparcelas!dtvcto, "ddmmyyyy") + Format(6, "000000000000000") + "000000000" + _
                  Format(0, "000000000000000") + Format(0, "000000000000000") + Format(0, "000000000000000") + _
                  Trim(Format(tbparcelas!Numero, "######")) + Trim(wdoc) + Space(25 - Len(Trim(Format(tbparcelas!Numero, "######")) + Trim(wdoc))) + "301103009" + "0000000000" + " "
         i = i + 1
         'detalhe segmento Q - 3
         Print #1, "104" + Format(tblote_arq!lotearq, "0000") + "3" + Format(i, "00000") + "Q 011" + IIf(tbparc!cpfsac <> "   .   .   -  ", "0000" + Mid(tbparc!cpfsac, 1, 3) + Mid(tbparc!cpfsac, 5, 3) + Mid(tbparc!cpfsac, 9, 3) + Mid(tbparc!cpfsac, 13, 2), _
                  IIf(tbparc!cpf <> "   .   .   -  ", "0000" + Mid(tbparc!cpf, 1, 3) + Mid(tbparc!cpf, 5, 3) + Mid(tbparc!cpf, 9, 3) + Mid(tbparc!cpf, 13, 2), "000000000000000")) + wnome + wendereco + wbairro + _
                  IIf(Not IsNull(tbparc!nomesac) And tbparc!nomesac <> "", Mid(tbparc!cepsac, 1, 5) + Mid(tbparc!cepsac, 7, 3), Mid(tbparc!cepres, 1, 5) + Mid(tbparc!cepres, 7, 3)) + _
                  wcid + wuf + "2001077278000120" + "IVAN SANTOS DE OLIVEIRA - ME            " + "000" + Space(28)
         If Not tbmensagem_recibo.EOF And Not IsNull(tbmensagem_recibo!mens1) Then
            wmens1 = tbmensagem_recibo!mens1
         Else
            wmens1 = ""
         End If
         If Not tbmensagem_recibo.EOF And Not IsNull(tbmensagem_recibo!mens2) Then
            wmens2 = tbmensagem_recibo!mens2
         Else
            wmens2 = ""
         End If
         If Not tbmensagem_recibo.EOF And Not IsNull(tbmensagem_recibo!mens3) Then
            wmens3 = tbmensagem_recibo!mens3
         Else
            wmens3 = ""
         End If
         If Not tbmensagem_recibo.EOF And Not IsNull(tbmensagem_recibo!mens4) Then
            wmens4 = tbmensagem_recibo!mens4
         Else
            wmens4 = ""
         End If
         If Not tbmensagem_recibo.EOF And Not IsNull(tbmensagem_recibo!mens5) Then
            wmens5 = tbmensagem_recibo!mens5
         Else
            wmens5 = ""
         End If
         'detalhe segmento S - 3
         i = i + 1
         Print #1, "104" + Format(tblote_arq!lotearq, "0000") + "3" + Format(i, "00000") + "S 013" + Trim(wmens1) + Trim(wmens2) + Trim(wmens3) + Trim(wmens4) + Trim(wmens5) + _
                  Space(200 - Len(Trim(wmens1)) - Len(Trim(wmens2)) - Len(Trim(wmens3)) - Len(Trim(wmens4)) - Len(Trim(wmens5))) + Space(22)
         i = i + 1
         tbparcelas.MoveNext
      Loop
      i = i - 1
      'trailer de lote - 5
      Print #1, "104" + Format(tblote_arq!lotearq, "0000") + "5         " + Format(i + 2, "000000") + "000000000000000000000000000000000000000000000000000000000000000000000" + Space(148)
      'trailer de arquivo - 9
      Print #1, "10499999         000001" + Format(i + 4, "000000") + Space(211)
      bdcountry.Execute "update lote_reg set " _
                     & "lote_reg = lote_reg + 1 " _
                     & "where contcorreg = " & cmbcontcor & ""
   End If
   Close #1
End Sub

Private Sub txtrelat_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then txtficha1.SetFocus
End Sub

Private Sub calcdigitao()
   wcampolivre = "2171260" + Mid(Format(tbparcelas!boleto, "000000000000000"), 1, 3) + "2" + Mid(Format(tbparcelas!boleto, "000000000000000"), 4, 3) + "4" + Mid(Format(tbparcelas!boleto, "000000000000000"), 7, 9)
   wnro = 0
   j = 2
   For i = 24 To 1 Step -1
      wcalc = CInt(Mid(wcampolivre, i, 1)) * j
      wnro = wnro + wcalc
      If j = 9 Then
         j = 2
      Else
         j = j + 1
      End If
   Next
   wresto1 = wnro Mod 11
   wresto1 = 11 - wresto1
   wfatorvcto = 1000 + (CDate(tbparcelas!dtvcto) - CDate("03/07/2000"))
   wnnumero = "1049" + Format(wfatorvcto, "0000") + Format(tbparcelas!Valor * 100, "0000000000") + "2171260" + Mid(Format(tbparcelas!boleto, "000000000000000"), 1, 3) + "2" + Mid(Format(tbparcelas!boleto, "000000000000000"), 4, 3) + "4" + Mid(Format(tbparcelas!boleto, "000000000000000"), 7, 9) + Format(IIf(wresto1 > 9, 0, wresto1), "0")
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

Private Sub verparc()
   If Not tbparcelas.EOF Then
      Set tbparc = bdcountry.OpenRecordset("select * " _
                           & "from parcelas  " _
                           & "where numero = " & tbparcelas!Numero & " and formpag = 'Boleto' and " _
                           & "contrato = " & tbparcelas!contrato & " and tipocontparc = '" & tbparcelas!tipocontparc & "' and cheque = '" & tbparcelas!cheque & "'")
   End If
End Sub
