VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{D2618305-B2BB-11D2-925E-444553540000}#1.5#0"; "ReportX.ocx"
Begin VB.Form frmcaixa 
   ClientHeight    =   3915
   ClientLeft      =   2610
   ClientTop       =   2850
   ClientWidth     =   7410
   LinkTopic       =   "Form1"
   ScaleHeight     =   6.906
   ScaleMode       =   7  'Centimeter
   ScaleWidth      =   13.07
   Begin ReportX.ReportSection rptcabsocpend 
      Height          =   7125
      Left            =   8790
      Top             =   180
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   12568
      Tipo            =   2
      Begin ReportX.ReportField ReportField11 
         Height          =   240
         Left            =   5190
         TabIndex        =   37
         Top             =   5040
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   423
         Campo           =   "resqtpatmens"
         Formato         =   "####"
         Caption         =   ""
         TipoCampo       =   6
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
      Begin ReportX.ReportField ReportField8 
         Height          =   240
         Left            =   3465
         TabIndex        =   36
         Top             =   5040
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   423
         Campo           =   "respatmens"
         Formato         =   "###,##0.00"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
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
         Left            =   3450
         TabIndex        =   31
         Top             =   4065
         Width           =   1890
         _ExtentX        =   3334
         _ExtentY        =   423
         Campo           =   "chqpremens"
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
      Begin ReportX.ReportField ReportField1 
         Height          =   240
         Left            =   3450
         TabIndex        =   27
         Top             =   2025
         Width           =   1890
         _ExtentX        =   3334
         _ExtentY        =   423
         Campo           =   "dinmens"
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
      Begin ReportX.ReportField ReportField2 
         Height          =   240
         Left            =   3450
         TabIndex        =   28
         Top             =   2370
         Width           =   1890
         _ExtentX        =   3334
         _ExtentY        =   423
         Campo           =   "cheqmens"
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
      Begin ReportX.ReportField ReportField3 
         Height          =   240
         Left            =   3450
         TabIndex        =   29
         Top             =   3300
         Width           =   1890
         _ExtentX        =   3334
         _ExtentY        =   423
         Campo           =   "cobbcmens"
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
      Begin ReportX.ReportField ReportField4 
         Height          =   240
         Left            =   3450
         TabIndex        =   30
         Top             =   3630
         Width           =   1890
         _ExtentX        =   3334
         _ExtentY        =   423
         Campo           =   "subtotmens"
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
      Begin ReportX.ReportField ReportField6 
         Height          =   240
         Left            =   8970
         TabIndex        =   32
         Top             =   2175
         Width           =   1890
         _ExtentX        =   3334
         _ExtentY        =   423
         Campo           =   "dintit"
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
      Begin ReportX.ReportField ReportField7 
         Height          =   240
         Left            =   8970
         TabIndex        =   33
         Top             =   2520
         Width           =   1890
         _ExtentX        =   3334
         _ExtentY        =   423
         Campo           =   "cheqtit"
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
      Begin ReportX.ReportField ReportField9 
         Height          =   240
         Left            =   8970
         TabIndex        =   34
         Top             =   3525
         Width           =   1890
         _ExtentX        =   3334
         _ExtentY        =   423
         Campo           =   "subtottit"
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
      Begin ReportX.ReportField ReportField10 
         Height          =   240
         Left            =   8970
         TabIndex        =   35
         Top             =   4065
         Width           =   1890
         _ExtentX        =   3334
         _ExtentY        =   423
         Campo           =   "chqpretit"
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
      Begin ReportX.ReportField ReportField12 
         Height          =   240
         Left            =   3465
         TabIndex        =   38
         Top             =   5640
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   423
         Campo           =   "resindmens"
         Formato         =   "###,##0.00"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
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
      Begin ReportX.ReportField ReportField13 
         Height          =   240
         Left            =   5190
         TabIndex        =   39
         Top             =   5640
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   423
         Campo           =   "resqtindmens"
         Formato         =   "####"
         Caption         =   ""
         TipoCampo       =   6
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
      Begin ReportX.ReportField ReportField16 
         Height          =   240
         Left            =   9015
         TabIndex        =   40
         Top             =   5220
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   423
         Campo           =   "respattit"
         Formato         =   "###,##0.00"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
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
      Begin ReportX.ReportField ReportField17 
         Height          =   240
         Left            =   10755
         TabIndex        =   41
         Top             =   5220
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   423
         Campo           =   "resqtpattit"
         Formato         =   "####"
         Caption         =   ""
         TipoCampo       =   6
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
      Begin ReportX.ReportField ReportField22 
         Height          =   240
         Left            =   9030
         TabIndex        =   51
         Top             =   5520
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   423
         Campo           =   "resindtit"
         Formato         =   "###,##0.00"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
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
      Begin ReportX.ReportField ReportField23 
         Height          =   240
         Left            =   10755
         TabIndex        =   52
         Top             =   5520
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   423
         Campo           =   "resqtindtit"
         Formato         =   "####"
         Caption         =   ""
         TipoCampo       =   6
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
      Begin ReportX.ReportField ReportField14 
         Height          =   240
         Left            =   3465
         TabIndex        =   68
         Top             =   5940
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   423
         Campo           =   "resextmens"
         Formato         =   "###,##0.00"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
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
      Begin ReportX.ReportField ReportField15 
         Height          =   240
         Left            =   5190
         TabIndex        =   69
         Top             =   5940
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   423
         Campo           =   "resqtextmens"
         Formato         =   "####"
         Caption         =   ""
         TipoCampo       =   6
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
      Begin ReportX.ReportField ReportField31 
         Height          =   240
         Left            =   5190
         TabIndex        =   71
         Top             =   5340
         Width           =   645
         _ExtentX        =   1138
         _ExtentY        =   423
         Campo           =   "resqtfammens"
         Formato         =   "####"
         Caption         =   ""
         TipoCampo       =   6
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
      Begin ReportX.ReportField ReportField32 
         Height          =   240
         Left            =   3465
         TabIndex        =   72
         Top             =   5340
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   423
         Campo           =   "resfammens"
         Formato         =   "###,##0.00"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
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
      Begin ReportX.ReportField ReportField33 
         Height          =   240
         Left            =   3450
         TabIndex        =   74
         Top             =   2700
         Width           =   1890
         _ExtentX        =   3334
         _ExtentY        =   423
         Campo           =   "cartcredmens"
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
      Begin ReportX.ReportField ReportField34 
         Height          =   240
         Left            =   3450
         TabIndex        =   75
         Top             =   3015
         Width           =   1890
         _ExtentX        =   3334
         _ExtentY        =   423
         Campo           =   "cartdebmens"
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
      Begin ReportX.ReportField ReportField35 
         Height          =   240
         Left            =   8970
         TabIndex        =   78
         Top             =   2850
         Width           =   1890
         _ExtentX        =   3334
         _ExtentY        =   423
         Campo           =   "cartcredtit"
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
      Begin ReportX.ReportField ReportField36 
         Height          =   240
         Left            =   8970
         TabIndex        =   79
         Top             =   3165
         Width           =   1890
         _ExtentX        =   3334
         _ExtentY        =   423
         Campo           =   "cartdebtit"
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
      Begin VB.Label Label42 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cartão Créd"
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
         Left            =   8925
         TabIndex        =   83
         Top             =   6870
         Width           =   1320
      End
      Begin VB.Label Label41 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cartão Déb"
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
         Left            =   10635
         TabIndex        =   82
         Top             =   6870
         Width           =   1200
      End
      Begin VB.Label Label40 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cartão Crédito......:"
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
         Left            =   6405
         TabIndex        =   81
         Top             =   2880
         Width           =   2520
      End
      Begin VB.Label Label39 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cartão Débito.......:"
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
         Left            =   6405
         TabIndex        =   80
         Top             =   3165
         Width           =   2520
      End
      Begin VB.Label Label38 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cartão Crédito......:"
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
         Left            =   885
         TabIndex        =   77
         Top             =   2700
         Width           =   2520
      End
      Begin VB.Label Label37 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cartão Débito.......:"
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
         Left            =   885
         TabIndex        =   76
         Top             =   3015
         Width           =   2520
      End
      Begin VB.Label Label36 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Familiar............:"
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
         Left            =   885
         TabIndex        =   73
         Top             =   5340
         Width           =   2520
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Extranumerário......:"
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
         Left            =   885
         TabIndex        =   70
         Top             =   5940
         Width           =   2520
      End
      Begin VB.Label Label29 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Individual..........:"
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
         Left            =   6450
         TabIndex        =   53
         Top             =   5520
         Width           =   2520
      End
      Begin VB.Label Label28 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Chq a prazo"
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
         Left            =   7260
         TabIndex        =   46
         Top             =   6870
         Width           =   1320
      End
      Begin VB.Label Label27 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Chq à vista"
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
         Left            =   5400
         TabIndex        =   45
         Top             =   6870
         Width           =   1320
      End
      Begin VB.Label Label26 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Dinheiro"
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
         Left            =   4095
         TabIndex        =   44
         Top             =   6885
         Width           =   960
      End
      Begin VB.Label Label25 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Descrição das taxas"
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
         Left            =   120
         TabIndex        =   43
         Top             =   6870
         Width           =   2280
      End
      Begin VB.Label Label24 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Recebimento de outras taxas"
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
         Left            =   4635
         TabIndex        =   42
         Top             =   6540
         Width           =   3240
      End
      Begin VB.Line Line5 
         BorderStyle     =   3  'Dot
         X1              =   0
         X2              =   12200
         Y1              =   6405
         Y2              =   6405
      End
      Begin VB.Label Label23 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Qtde"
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
         Left            =   10845
         TabIndex        =   26
         Top             =   4965
         Width           =   480
      End
      Begin VB.Label Label22 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor"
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
         Left            =   9780
         TabIndex        =   25
         Top             =   4965
         Width           =   600
      End
      Begin VB.Label Label21 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Patrimonial.........:"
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
         Left            =   6450
         TabIndex        =   24
         Top             =   5205
         Width           =   2520
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Resumo por categoria"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   8145
         TabIndex        =   23
         Top             =   4470
         Width           =   2400
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Qtde"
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
         Left            =   5280
         TabIndex        =   22
         Top             =   4770
         Width           =   480
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor"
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
         TabIndex        =   21
         Top             =   4770
         Width           =   600
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Individual..........:"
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
         Left            =   885
         TabIndex        =   20
         Top             =   5640
         Width           =   2520
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Patrimonial.........:"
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
         Left            =   885
         TabIndex        =   19
         Top             =   5040
         Width           =   2520
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Resumo por categoria"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   1575
         TabIndex        =   18
         Top             =   4395
         Width           =   2400
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cheques pré-datados.:"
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
         Left            =   6450
         TabIndex        =   17
         Top             =   4050
         Width           =   2520
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cheques pré-datados.:"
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
         Left            =   885
         TabIndex        =   16
         Top             =   4050
         Width           =   2520
      End
      Begin VB.Line Line4 
         BorderStyle     =   3  'Dot
         X1              =   0
         X2              =   12200
         Y1              =   4350
         Y2              =   4350
      End
      Begin VB.Line Line3 
         BorderStyle     =   3  'Dot
         X1              =   0
         X2              =   12200
         Y1              =   3930
         Y2              =   3930
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sub-total...........:"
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
         Left            =   6450
         TabIndex        =   15
         Top             =   3525
         Width           =   2520
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cheques.............:"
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
         Left            =   6450
         TabIndex        =   14
         Top             =   2520
         Width           =   2520
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Dinheiro............:"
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
         Left            =   6450
         TabIndex        =   13
         Top             =   2175
         Width           =   2520
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sub-total...........:"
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
         Left            =   885
         TabIndex        =   12
         Top             =   3630
         Width           =   2520
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cobrança banco dinh.:"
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
         Left            =   885
         TabIndex        =   11
         Top             =   3300
         Width           =   2520
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cheques.............:"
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
         Left            =   885
         TabIndex        =   10
         Top             =   2370
         Width           =   2520
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Dinheiro............:"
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
         Left            =   885
         TabIndex        =   9
         Top             =   2025
         Width           =   2520
      End
      Begin VB.Line Line1 
         X1              =   6240
         X2              =   6240
         Y1              =   1485
         Y2              =   6405
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Recebimento de títulos"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   8100
         TabIndex        =   8
         Top             =   1545
         Width           =   2640
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Recebimento de mensalidades"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   1605
         TabIndex        =   7
         Top             =   1560
         Width           =   3240
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "* * *  L I N S   C O U N T R Y   C L U B   * * *"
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
         Left            =   2160
         TabIndex        =   5
         Top             =   435
         Width           =   7935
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
         TabIndex        =   4
         Top             =   960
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
         Left            =   9840
         TabIndex        =   3
         Top             =   960
         Width           =   120
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Relatório resumo do caixa - Data ref:"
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
         TabIndex        =   2
         Top             =   735
         Width           =   12195
      End
      Begin VB.Line Line2 
         BorderStyle     =   3  'Dot
         X1              =   0
         X2              =   12200
         Y1              =   1485
         Y2              =   1485
      End
   End
   Begin ReportX.ReportSection ReportSection1 
      Height          =   2340
      Left            =   2430
      Top             =   7920
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   4128
      Tipo            =   7
      Begin ReportX.ReportField ReportField24 
         Height          =   240
         Left            =   105
         TabIndex        =   59
         Top             =   1350
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   423
         Campo           =   "wtotchv"
         Formato         =   "###,##0.00"
         Caption         =   ""
         TipoCampo       =   6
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
      Begin ReportX.ReportField ReportField25 
         Height          =   240
         Left            =   1965
         TabIndex        =   60
         Top             =   1350
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   423
         Campo           =   "wtotdin"
         Formato         =   "###,##0.00"
         Caption         =   ""
         TipoCampo       =   6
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
      Begin ReportX.ReportField ReportField26 
         Height          =   240
         Left            =   4095
         TabIndex        =   61
         Top             =   1350
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   423
         Campo           =   "wtotchp"
         Formato         =   "###,##0.00"
         Caption         =   ""
         TipoCampo       =   6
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
      Begin ReportX.ReportField ReportField27 
         Height          =   240
         Left            =   10005
         TabIndex        =   62
         Top             =   1350
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   423
         Campo           =   "wtotgeral"
         Formato         =   "###,##0.00"
         Caption         =   ""
         TipoCampo       =   6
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
      Begin ReportX.ReportField ReportField28 
         Height          =   240
         Left            =   6945
         TabIndex        =   64
         Top             =   150
         Width           =   1665
         _ExtentX        =   2937
         _ExtentY        =   423
         Campo           =   "wchqmovpre"
         Formato         =   "###,##0.00"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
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
      Begin ReportX.ReportField ReportField29 
         Height          =   240
         Left            =   5205
         TabIndex        =   65
         Top             =   150
         Width           =   1560
         _ExtentX        =   2752
         _ExtentY        =   423
         Campo           =   "wchqmovvista"
         Formato         =   "###,##0.00"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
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
      Begin ReportX.ReportField ReportField30 
         Height          =   240
         Left            =   3585
         TabIndex        =   66
         Top             =   150
         Width           =   1470
         _ExtentX        =   2593
         _ExtentY        =   423
         Campo           =   "wdinmov"
         Formato         =   "###,##0.00"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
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
      Begin ReportX.ReportField ReportField37 
         Height          =   240
         Left            =   8760
         TabIndex        =   84
         Top             =   150
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   423
         Campo           =   "wcartmovc"
         Formato         =   "###,##0.00"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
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
      Begin ReportX.ReportField ReportField38 
         Height          =   240
         Left            =   10350
         TabIndex        =   85
         Top             =   150
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   423
         Campo           =   "wcartmovd"
         Formato         =   "###,##0.00"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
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
      Begin ReportX.ReportField ReportField41 
         Height          =   240
         Left            =   6195
         TabIndex        =   88
         Top             =   1350
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   423
         Campo           =   "wtotcartc"
         Formato         =   "###,##0.00"
         Caption         =   ""
         TipoCampo       =   6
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
      Begin ReportX.ReportField ReportField42 
         Height          =   240
         Left            =   8115
         TabIndex        =   89
         Top             =   1350
         Width           =   1695
         _ExtentX        =   2990
         _ExtentY        =   423
         Campo           =   "wtotcartd"
         Formato         =   "###,##0.00"
         Caption         =   ""
         TipoCampo       =   6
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
      Begin VB.Label Label44 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cartão Créd"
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
         Left            =   6345
         TabIndex        =   91
         Top             =   1065
         Width           =   1320
      End
      Begin VB.Label Label43 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cartão Déb"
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
         Left            =   8310
         TabIndex        =   90
         Top             =   1065
         Width           =   1200
      End
      Begin VB.Label Label35 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Totais geral taxas =====>"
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
         Left            =   450
         TabIndex        =   63
         Top             =   150
         Width           =   3000
      End
      Begin VB.Line Line7 
         BorderWidth     =   2
         X1              =   0
         X2              =   12200
         Y1              =   525
         Y2              =   525
      End
      Begin VB.Line Line6 
         BorderWidth     =   2
         X1              =   0
         X2              =   12200
         Y1              =   15
         Y2              =   15
      End
      Begin VB.Label Label34 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total geral"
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
         Left            =   10185
         TabIndex        =   58
         Top             =   1065
         Width           =   1320
      End
      Begin VB.Label Label33 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cheques pré-datados"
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
         Left            =   3765
         TabIndex        =   57
         Top             =   1065
         Width           =   2280
      End
      Begin VB.Label Label32 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Dinheiro"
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
         Left            =   2415
         TabIndex        =   56
         Top             =   1065
         Width           =   960
      End
      Begin VB.Label Label31 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Cheques"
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
         Left            =   540
         TabIndex        =   55
         Top             =   1065
         Width           =   840
      End
      Begin VB.Label Label30 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total geral de recebimentos"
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
         Left            =   4635
         TabIndex        =   54
         Top             =   555
         Width           =   3240
      End
   End
   Begin ReportX.ReportSection rptdetrelcaixa 
      Height          =   330
      Left            =   2310
      Top             =   7590
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   582
      Begin ReportX.ReportField ReportField21 
         Height          =   240
         Left            =   6945
         TabIndex        =   50
         Top             =   30
         Width           =   1665
         _ExtentX        =   2937
         _ExtentY        =   423
         Campo           =   "chqmovpre"
         Formato         =   "###,##0.00"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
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
      Begin ReportX.ReportField ReportField20 
         Height          =   240
         Left            =   5190
         TabIndex        =   49
         Top             =   30
         Width           =   1575
         _ExtentX        =   2778
         _ExtentY        =   423
         Campo           =   "chqmovvista"
         Formato         =   "###,##0.00"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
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
      Begin ReportX.ReportField ReportField19 
         Height          =   240
         Left            =   3570
         TabIndex        =   48
         Top             =   30
         Width           =   1485
         _ExtentX        =   2619
         _ExtentY        =   423
         Campo           =   "dinmov"
         Formato         =   "###,##0.00"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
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
      Begin ReportX.ReportField ReportField18 
         Height          =   240
         Left            =   60
         TabIndex        =   47
         Top             =   30
         Width           =   3300
         _ExtentX        =   5821
         _ExtentY        =   423
         Campo           =   "taxa"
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
      Begin ReportX.ReportField ReportField39 
         Height          =   240
         Left            =   8775
         TabIndex        =   86
         Top             =   30
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   423
         Campo           =   "cartmovc"
         Formato         =   "###,##0.00"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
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
      Begin ReportX.ReportField ReportField40 
         Height          =   240
         Left            =   10365
         TabIndex        =   87
         Top             =   30
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   423
         Campo           =   "cartmovd"
         Formato         =   "###,##0.00"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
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
   End
   Begin VB.Frame Frame5 
      Caption         =   "Data do caixa"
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
      Height          =   1050
      Left            =   2820
      TabIndex        =   0
      Top             =   1395
      Width           =   1950
      Begin MSMask.MaskEdBox mskdtcaixa 
         Height          =   300
         Left            =   75
         TabIndex        =   1
         Top             =   225
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   529
         _Version        =   393216
         BorderStyle     =   0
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
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   " "
      End
      Begin MSMask.MaskEdBox mskdtcaixa1 
         Height          =   300
         Left            =   75
         TabIndex        =   67
         Top             =   645
         Width           =   1800
         _ExtentX        =   3175
         _ExtentY        =   529
         _Version        =   393216
         BorderStyle     =   0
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
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   " "
      End
   End
   Begin ReportX.ReportMain rptrelcaixa 
      Height          =   480
      Left            =   1125
      TabIndex        =   6
      Top             =   4410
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
      Height          =   3870
      Left            =   0
      Picture         =   "frmcaixa.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   7455
   End
End
Attribute VB_Name = "frmcaixa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbarqmov As New ADODB.Recordset
Dim tbtaxas As New ADODB.Recordset
Dim tbcheques As New ADODB.Recordset
Dim wdinmens, wcheqmens, wcartcmens, wcartdmens, wcobbcmens, wchqpremens, wsubmens As Double
Dim wdintit, wcheqtit, wcartctit, wcartdtit, wchqpretit, wsubtit As Double
Dim wrespmens, wresimens, wresemens, wresfmens, wqtpmens, wqtimens, wqtemens, wqtfmens As Double
Dim wresptit, wresitit, wqtptit, wqtitit As Double
Dim wtotdintx, wtotchqvtx, wtotchqptx, wtotcartctx, wtotcartdtx As Double
Dim wcodsoc As Double

Private Sub mskdtcaixa_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then mskdtcaixa1.SetFocus
End Sub

Private Sub mensalidade()
   If Mid(tbarqmov!codsoc, 1, 1) = 1 Then
      wrespmens = wrespmens + tbarqmov!vlpgto
      wqtpmens = wqtpmens + 1
   ElseIf Mid(tbarqmov!codsoc, 1, 1) = 2 Then
      wresfmens = wresfmens + tbarqmov!vlpgto
      wqtfmens = wqtfmens + 1
   ElseIf Mid(tbarqmov!codsoc, 1, 1) = 3 Then
      wresimens = wresimens + tbarqmov!vlpgto
      wqtimens = wqtimens + 1
   ElseIf Mid(tbarqmov!codsoc, 1, 1) = 5 Then
      wresemens = wresemens + tbarqmov!vlpgto
      wqtemens = wqtemens + 1
   End If
End Sub

Private Sub titulo()
   If Mid(tbarqmov!codsoc, 1, 1) = 1 Then
      wresptit = wresptit + tbarqmov!vlpgto
      wqtptit = wqtptit + 1
   ElseIf Mid(tbarqmov!codsoc, 1, 1) = 3 Then
      wresitit = wresitit + tbarqmov!vlpgto
      wqtitit = wqtitit + 1
   End If
End Sub

Private Sub mskdtcaixa1_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      fechaarqmov
      tbarqmov.Open "select * from pesqarqmovdtm ('" & Format(mskdtcaixa, "yyyy/mm/dd") & "', '" & Format(mskdtcaixa1, "yyyy/mm/dd") & "')", BancoSQL
      If Not tbarqmov.EOF Then
         tbarqmov.MoveFirst
         wdinmens = 0
         wcheqmens = 0
         wcartcmens = 0
         wcartdmens = 0
         wcobbcmens = 0
         wchqpremens = 0
         wdintit = 0
         wcheqtit = 0
         wcartctit = 0
         wcartdtit = 0
         wchqpretit = 0
         wrespmens = 0
         wresimens = 0
         wresemens = 0
         wresfmens = 0
         wresptit = 0
         wresitit = 0
         wqtpmens = 0
         wqtimens = 0
         wqtemens = 0
         wqtfmens = 0
         wqtptit = 0
         wqtitit = 0
         wsubmens = 0
         wsubtit = 0
         wtotdintx = 0
         wtotchqvtx = 0
         wtotchqptx = 0
         Do
            If (tbarqmov!tipmov = "C" Or tbarqmov!tipmov = "D") And tbarqmov!tipgto = "D" And tbarqmov!aviso = 0 Then
               wdinmens = wdinmens + tbarqmov!vlpgto
               mensalidade
            ElseIf (tbarqmov!tipmov = "C" Or tbarqmov!tipmov = "D") And tbarqmov!tipgto = "C" And tbarqmov!aviso = 0 Then
               wcheqmens = wcheqmens + tbarqmov!vlpgto
               mensalidade
            ElseIf (tbarqmov!tipmov = "C" Or tbarqmov!tipmov = "D") And tbarqmov!tipgto = "R" And tbarqmov!aviso = 0 Then
               wcartcmens = wcartcmens + tbarqmov!vlpgto
               mensalidade
            ElseIf (tbarqmov!tipmov = "C" Or tbarqmov!tipmov = "D") And tbarqmov!tipgto = "T" And tbarqmov!aviso = 0 Then
               wcartdmens = wcartdmens + tbarqmov!vlpgto
               mensalidade
            ElseIf (tbarqmov!tipmov = "C" Or tbarqmov!tipmov = "D") And tbarqmov!aviso <> 0 Then
               wcobbcmens = wcobbcmens + tbarqmov!vlpgto
               mensalidade
            ElseIf tbarqmov!tipmov = "T" And tbarqmov!tipgto = "D" Then
               wdintit = wdintit + tbarqmov!vlpgto
               titulo
            ElseIf tbarqmov!tipmov = "T" And tbarqmov!tipgto = "C" Then
               wcheqtit = wcheqtit + tbarqmov!vlpgto
               titulo
            ElseIf tbarqmov!tipmov = "T" And tbarqmov!tipgto = "R" Then
               wcartctit = wcartctit + tbarqmov!vlpgto
               titulo
            ElseIf tbarqmov!tipmov = "T" And tbarqmov!tipgto = "T" Then
               wcartdtit = wcartdtit + tbarqmov!vlpgto
               titulo
            End If
            tbarqmov.MoveNext
         Loop Until tbarqmov.EOF
         wsubmens = wdinmens + wcheqmens + wcobbcmens + wcartcmens + wcartdmens
         wsubtit = wdintit + wcheqtit + wcartctit + wcartdtit
         fechacheques
         tbcheques.Open "select * from pesqchequedtmdtv ('" & Format(mskdtcaixa, "yyyy/mm/dd") & "', " _
                        & "'" & Format(mskdtcaixa1, "yyyy/mm/dd") & "')", BancoSQL
         If Not tbcheques.EOF Then
            tbcheques.MoveFirst
            Do
               fechaarqmov
               tbarqmov.Open "select * from pesqarqmovcodmov ('" & tbcheques!codmov & "')", BancoSQL
               If Not tbarqmov.EOF Then
                  If tbarqmov!tipmov = "C" Or tbarqmov!tipmov = "D" Then
                     wchqpremens = wchqpremens + tbcheques!Valor
                  ElseIf tbarqmov!tipmov = "T" Then
                     wchqpretit = wchqpretit + tbcheques!Valor
                  End If
               End If
               tbcheques.MoveNext
            Loop Until tbcheques.EOF
         End If
         fechaarqmov
         tbarqmov.Open "select * from pesqarqmovdtmxp ('" & Format(mskdtcaixa, "yyyy/mm/dd") & "', '" & Format(mskdtcaixa1, "yyyymmdd") & "')", BancoSQL
         If tbarqmov.EOF Then
            fechaarqmov
            tbarqmov.Open "select * from pesqarqmovdtm ('" & Format(mskdtcaixa, "yyyy/mm/dd") & "', '" & Format(mskdtcaixa1, "yyyymmdd") & "')", BancoSQL
            If Not tbarqmov.EOF Then
               wcodsoc = tbarqmov!codsoc
               fechaarqmov
               tbarqmov.Open "select * from pesqarqmovdtmcodsoc ('" & Format(mskdtcaixa, "yyyy/mm/dd") & "', '" & Format(mskdtcaixa1, "yyyymmdd") & "', '" & wcodsoc & "')", BancoSQL
            End If
         End If
         If Not tbarqmov.EOF Then
            lbldata = "Data: " + Format(Now, "dd/mm/yyyy")
            lblhora = "Hora: " + Format(Time, "hh:mm:ss")
            Label2 = Label2 + Format(mskdtcaixa, "dd/mm/yyyy")
            Set rptrelcaixa.Recordset = tbarqmov
            rptrelcaixa.Ativar
         End If
      End If
   End If
End Sub

Private Sub rptrelcaixa_FormulaCampo(ByVal Campo As String, Valor As Variant)
   Select Case Campo
      Case "dinmens"
         Valor = wdinmens
      Case "dintit"
         Valor = wdintit
      Case "cheqmens"
         Valor = wcheqmens
      Case "cheqtit"
         Valor = wcheqtit
      Case "cartcredmens"
         Valor = wcartcmens
      Case "cartcredtit"
         Valor = wcartctit
      Case "cartdebmens"
         Valor = wcartdmens
      Case "cartdebtit"
         Valor = wcartdtit
      Case "cobbcmens"
         Valor = wcobbcmens
      Case "subtotmens"
         Valor = wsubmens
      Case "subtottit"
         Valor = wsubtit
      Case "chqpremens"
         Valor = wchqpremens
      Case "chqpretit"
         Valor = wchqpretit
      Case "respatmens"
         Valor = wrespmens
      Case "resqtpatmens"
         Valor = wqtpmens
      Case "resindmens"
         Valor = wresimens
      Case "resqtindmens"
         Valor = wqtimens
      Case "resextmens"
         Valor = wresemens
      Case "resqtextmens"
         Valor = wqtemens
      Case "resfammens"
         Valor = wresfmens
      Case "resqtfammens"
         Valor = wqtfmens
      Case "respattit"
         Valor = wresptit
      Case "resqtpattit"
         Valor = wqtptit
      Case "resindtit"
         Valor = wresitit
      Case "resqtindtit"
         Valor = wqtitit
      Case "taxa"
         If Not IsNull(tbarqmov!codtax) Then
            fechataxas
            tbtaxas.Open "select * from pesqtaxacod ('" & tbarqmov!codtax & "')", BancoSQL
            If Not tbtaxas.EOF Then If Not IsNull(tbtaxas!Descr) Then Valor = Trim(tbtaxas!Descr)
         End If
      Case "dinmov"
         If tbarqmov!tipgto = "D" And Not IsNull(tbarqmov!codtax) And tbarqmov!codtax <> 0 Then
            Valor = tbarqmov!vlpgto
            wtotdintx = wtotdintx + tbarqmov!vlpgto
         End If
      Case "cartmovc"
         If tbarqmov!tipgto = "R" And Not IsNull(tbarqmov!codtax) And tbarqmov!codtax <> 0 Then
            Valor = tbarqmov!vlpgto
            wtotcartctx = wtotcartctx + tbarqmov!vlpgto
         End If
      Case "cartmovd"
         If tbarqmov!tipgto = "T" And Not IsNull(tbarqmov!codtax) And tbarqmov!codtax <> 0 Then
            Valor = tbarqmov!vlpgto
            wtotcartdtx = wtotcartdtx + tbarqmov!vlpgto
         End If
      Case "chqmovvista"
         If tbarqmov!tipgto = "C" And Not IsNull(tbarqmov!codtax) And tbarqmov!codtax <> 0 Then
            fechacheques
            tbcheques.Open "select * from pesqchequecm ('" & tbarqmov!codmov & "')", BancoSQL
            If Not tbcheques.EOF Then
               If tbcheques!dtvenc = tbarqmov!dtmov Then
                  Valor = tbarqmov!vlpgto
                  wtotchqvtx = wtotchqvtx + tbarqmov!vlpgto
               End If
            End If
         End If
      Case "chqmovpre"
         If tbarqmov!tipgto = "C" And Not IsNull(tbarqmov!codtax) And tbarqmov!codtax <> 0 Then
            fechacheques
            tbcheques.Open "select * from pesqchequecm ('" & tbarqmov!codmov & "')", BancoSQL
            If Not tbcheques.EOF Then
               If tbcheques!dtvenc > tbarqmov!dtmov Then
                  Valor = tbarqmov!vlpgto
                  wtotchqptx = wtotchqptx + tbarqmov!vlpgto
               End If
            End If
         End If
      Case "wdinmov"
         Valor = wtotdintx
      Case "wchqmovvista"
         Valor = wtotchqvtx
      Case "wchqmovpre"
         Valor = wtotchqptx
      Case "wcartmovc"
         Valor = wtotcartctx
      Case "wcartmovd"
         Valor = wtotcartdtx
      Case "wtotchv"
         Valor = wcheqmens + wcheqtit + wtotchqvtx
      Case "wtotdin"
         Valor = wdinmens + wdintit + wtotdintx
      Case "wtotchp"
         Valor = wchqpremens + wchqpretit + wtotchqptx
      Case "wtotcartc"
         Valor = wcartcmens + wcartctit + wtotcartctx
      Case "wtotcartd"
         Valor = wcartdmens + wcartdtit + wtotcartdtx
      Case "wtotgeral"
         Valor = wcheqmens + wcheqtit + wtotchqvtx + wtotchqptx + wdinmens + wdintit + wtotdintx + wcartcmens + wcartctit + wtotcartctx + wcartdmens + wcartdtit + wtotcartdtx
   End Select
End Sub

Private Sub fechataxas()
   On Error GoTo sai
   tbtaxas.Close
sai:
End Sub

Private Sub fechaarqmov()
   On Error GoTo sai
   tbarqmov.Close
sai:
End Sub

Private Sub fechacheques()
   On Error GoTo sai
   tbcheques.Close
sai:
End Sub
