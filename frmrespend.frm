VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{D2618305-B2BB-11D2-925E-444553540000}#1.5#0"; "ReportX.ocx"
Begin VB.Form frmrespend 
   ClientHeight    =   6960
   ClientLeft      =   765
   ClientTop       =   1800
   ClientWidth     =   9585
   LinkTopic       =   "Form1"
   ScaleHeight     =   12.277
   ScaleMode       =   7  'Centimeter
   ScaleWidth      =   16.907
   Begin ReportX.ReportSection rptdetrespend 
      Height          =   11910
      Left            =   10170
      Top             =   1500
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   21008
      Begin ReportX.ReportField ReportField42 
         Height          =   240
         Left            =   6885
         TabIndex        =   66
         Top             =   10755
         Width           =   2265
         _ExtentX        =   3995
         _ExtentY        =   423
         Campo           =   "totgeral%"
         Formato         =   "##0.00%"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField41 
         Height          =   240
         Left            =   6885
         TabIndex        =   65
         Top             =   10290
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "totgervc%"
         Formato         =   "##0.00%"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField40 
         Height          =   240
         Left            =   6885
         TabIndex        =   64
         Top             =   9870
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "totgeravc%"
         Formato         =   "##0.00%"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField39 
         Height          =   240
         Left            =   4365
         TabIndex        =   63
         Top             =   10755
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "totgeral"
         Formato         =   "standard"
         Caption         =   ""
         TipoCampo       =   1
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField38 
         Height          =   240
         Left            =   4365
         TabIndex        =   62
         Top             =   10290
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "totgervc"
         Formato         =   "standard"
         Caption         =   ""
         TipoCampo       =   1
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField37 
         Height          =   240
         Left            =   4365
         TabIndex        =   61
         Top             =   9870
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "totgeravc"
         Formato         =   "standard"
         Caption         =   ""
         TipoCampo       =   1
         Formula         =   -1  'True
         Alignment       =   1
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
         Left            =   4410
         TabIndex        =   10
         Top             =   795
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "patrimavc"
         Formato         =   "Standard"
         Caption         =   ""
         TipoCampo       =   1
         Formula         =   -1  'True
         Alignment       =   1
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
         Left            =   4410
         TabIndex        =   11
         Top             =   1140
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "indivavc"
         Formato         =   "Standard"
         Caption         =   ""
         TipoCampo       =   1
         Formula         =   -1  'True
         Alignment       =   1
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
         Left            =   4410
         TabIndex        =   12
         Top             =   1500
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "extnumavc"
         Formato         =   "Standard"
         Caption         =   ""
         TipoCampo       =   1
         Formula         =   -1  'True
         Alignment       =   1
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
         Left            =   6930
         TabIndex        =   13
         Top             =   795
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "patrimavc%"
         Formato         =   "##0.00%"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
         Alignment       =   1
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
         Left            =   6930
         TabIndex        =   14
         Top             =   1140
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "indivavc%"
         Formato         =   "##0.00%"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField6 
         Height          =   240
         Left            =   6930
         TabIndex        =   15
         Top             =   1500
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "extnumavc%"
         Formato         =   "##0.00%"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField7 
         Height          =   240
         Left            =   4410
         TabIndex        =   17
         Top             =   1920
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "subtotavc"
         Formato         =   "Standard"
         Caption         =   ""
         TipoCampo       =   1
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField8 
         Height          =   240
         Left            =   6930
         TabIndex        =   18
         Top             =   1920
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "subtotavc%"
         Formato         =   "##0.00%"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField9 
         Height          =   240
         Left            =   4395
         TabIndex        =   23
         Top             =   2970
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "patrimvc"
         Formato         =   "standard"
         Caption         =   ""
         TipoCampo       =   1
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField10 
         Height          =   240
         Left            =   4395
         TabIndex        =   24
         Top             =   3315
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "indivvc"
         Formato         =   "standard"
         Caption         =   ""
         TipoCampo       =   1
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField11 
         Height          =   240
         Left            =   4395
         TabIndex        =   25
         Top             =   3675
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "extnumvc"
         Formato         =   "standard"
         Caption         =   ""
         TipoCampo       =   1
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField12 
         Height          =   240
         Left            =   6915
         TabIndex        =   26
         Top             =   2970
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "patrimvc%"
         Formato         =   "##0.00%"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField13 
         Height          =   240
         Left            =   6915
         TabIndex        =   27
         Top             =   3315
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "indivvc%"
         Formato         =   "##0.00%"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField14 
         Height          =   240
         Left            =   6915
         TabIndex        =   28
         Top             =   3675
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "extnumvc%"
         Formato         =   "##0.00%"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField15 
         Height          =   240
         Left            =   4395
         TabIndex        =   30
         Top             =   4095
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "subtotvc"
         Formato         =   "standard"
         Caption         =   ""
         TipoCampo       =   1
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField16 
         Height          =   240
         Left            =   6915
         TabIndex        =   31
         Top             =   4095
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "subtotvc%"
         Formato         =   "##0.00%"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField17 
         Height          =   240
         Left            =   4380
         TabIndex        =   35
         Top             =   5610
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "patrimpavc"
         Formato         =   "standard"
         Caption         =   ""
         TipoCampo       =   1
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField18 
         Height          =   240
         Left            =   4380
         TabIndex        =   36
         Top             =   5955
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "indivpavc"
         Formato         =   "standard"
         Caption         =   ""
         TipoCampo       =   1
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField20 
         Height          =   240
         Left            =   6900
         TabIndex        =   37
         Top             =   5610
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "patrimpavc%"
         Formato         =   "##0.00%"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField21 
         Height          =   240
         Left            =   6900
         TabIndex        =   38
         Top             =   5955
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "indivpavc%"
         Formato         =   "##0.00%"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField23 
         Height          =   240
         Left            =   4380
         TabIndex        =   40
         Top             =   6735
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "subtotpavc"
         Formato         =   "standard"
         Caption         =   ""
         TipoCampo       =   1
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField24 
         Height          =   240
         Left            =   6900
         TabIndex        =   41
         Top             =   6735
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "subtotpavc%"
         Formato         =   "##0.00%"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField25 
         Height          =   240
         Left            =   4365
         TabIndex        =   45
         Top             =   7785
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "patrimpvc"
         Formato         =   "standard"
         Caption         =   ""
         TipoCampo       =   1
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField26 
         Height          =   240
         Left            =   4365
         TabIndex        =   46
         Top             =   8130
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "indivpvc"
         Formato         =   "standard"
         Caption         =   ""
         TipoCampo       =   1
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField28 
         Height          =   240
         Left            =   6885
         TabIndex        =   47
         Top             =   7785
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "patrimpvc%"
         Formato         =   "##0.00%"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField29 
         Height          =   240
         Left            =   6885
         TabIndex        =   48
         Top             =   8130
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "indivpvc%"
         Formato         =   "##0.00%"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField31 
         Height          =   240
         Left            =   4365
         TabIndex        =   50
         Top             =   8910
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "subtotpvc"
         Formato         =   "standard"
         Caption         =   ""
         TipoCampo       =   1
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField32 
         Height          =   240
         Left            =   6885
         TabIndex        =   51
         Top             =   8910
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "subtotpvc%"
         Formato         =   "##0.00%"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField33 
         Height          =   240
         Left            =   4395
         TabIndex        =   53
         Top             =   4530
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "totvc"
         Formato         =   "standard"
         Caption         =   ""
         TipoCampo       =   1
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField34 
         Height          =   240
         Left            =   6915
         TabIndex        =   54
         Top             =   4530
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "totvc%"
         Formato         =   "##0.00%"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField35 
         Height          =   240
         Left            =   4365
         TabIndex        =   56
         Top             =   9360
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "totpvc"
         Formato         =   "standard"
         Caption         =   ""
         TipoCampo       =   1
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin ReportX.ReportField ReportField36 
         Height          =   240
         Left            =   6885
         TabIndex        =   57
         Top             =   9360
         Width           =   2250
         _ExtentX        =   3969
         _ExtentY        =   423
         Campo           =   "totpvc%"
         Formato         =   "##0.00%"
         Caption         =   ""
         TipoCampo       =   6
         Formula         =   -1  'True
         Alignment       =   1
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
      Begin VB.Line Line8 
         BorderWidth     =   2
         X1              =   12200
         X2              =   12200
         Y1              =   0
         Y2              =   11090
      End
      Begin VB.Line Line7 
         BorderWidth     =   2
         X1              =   0
         X2              =   12200
         Y1              =   11085
         Y2              =   11085
      End
      Begin VB.Label Label27 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total geral....:"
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
         Left            =   2355
         TabIndex        =   60
         Top             =   10755
         Width           =   1920
      End
      Begin VB.Label Label26 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total vencidas.:"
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
         Left            =   2355
         TabIndex        =   59
         Top             =   10290
         Width           =   1920
      End
      Begin VB.Label Label25 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total a vencer.:"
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
         Left            =   2355
         TabIndex        =   58
         Top             =   9870
         Width           =   1920
      End
      Begin VB.Line Line6 
         BorderStyle     =   5  'Dash-Dot-Dot
         X1              =   -15
         X2              =   12185
         Y1              =   9660
         Y2              =   9660
      End
      Begin VB.Label Label24 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total..........:"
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
         Left            =   2355
         TabIndex        =   55
         Top             =   9360
         Width           =   1920
      End
      Begin VB.Line Line5 
         BorderStyle     =   5  'Dash-Dot-Dot
         X1              =   -15
         X2              =   12185
         Y1              =   9285
         Y2              =   9285
      End
      Begin VB.Line Line4 
         BorderStyle     =   5  'Dash-Dot-Dot
         X1              =   0
         X2              =   12200
         Y1              =   4830
         Y2              =   4830
      End
      Begin VB.Label Label23 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total..........:"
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
         Left            =   2385
         TabIndex        =   52
         Top             =   4530
         Width           =   1920
      End
      Begin VB.Line Line3 
         BorderStyle     =   5  'Dash-Dot-Dot
         X1              =   0
         X2              =   12200
         Y1              =   4455
         Y2              =   4455
      End
      Begin VB.Label Label22 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sub_total......:"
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
         Left            =   2355
         TabIndex        =   49
         Top             =   8910
         Width           =   1920
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Individual.....:"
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
         Left            =   2355
         TabIndex        =   44
         Top             =   8130
         Width           =   1920
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Patrimonial....:"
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
         Left            =   2355
         TabIndex        =   43
         Top             =   7785
         Width           =   1920
      End
      Begin VB.Label Label18 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "PROMISSÓRIAS VENCIDAS"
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
         Left            =   4785
         TabIndex        =   42
         Top             =   7305
         Width           =   2535
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sub_total......:"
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
         Left            =   2370
         TabIndex        =   39
         Top             =   6735
         Width           =   1920
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Individual.....:"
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
         Left            =   2370
         TabIndex        =   34
         Top             =   5955
         Width           =   1920
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Patrimonial....:"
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
         Left            =   2370
         TabIndex        =   33
         Top             =   5610
         Width           =   1920
      End
      Begin VB.Label Label13 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "PROMISSÓRIAS A VENCER"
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
         Left            =   4800
         TabIndex        =   32
         Top             =   5130
         Width           =   2535
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sub_total......:"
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
         Left            =   2385
         TabIndex        =   29
         Top             =   4095
         Width           =   1920
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Extranumerário.:"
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
         Left            =   2385
         TabIndex        =   22
         Top             =   3675
         Width           =   1920
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Individual.....:"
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
         Left            =   2385
         TabIndex        =   21
         Top             =   3315
         Width           =   1920
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Patrimonial....:"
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
         Left            =   2385
         TabIndex        =   20
         Top             =   2970
         Width           =   1920
      End
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "MENSALIDADES VENCIDAS"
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
         Left            =   4815
         TabIndex        =   19
         Top             =   2490
         Width           =   2535
      End
      Begin VB.Line Line2 
         BorderWidth     =   2
         X1              =   15
         X2              =   15
         Y1              =   0
         Y2              =   11090
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Sub_total......:"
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
         Left            =   2400
         TabIndex        =   16
         Top             =   1920
         Width           =   1920
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Extranumerário.:"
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
         Left            =   2400
         TabIndex        =   9
         Top             =   1500
         Width           =   1920
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Individual.....:"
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
         Left            =   2400
         TabIndex        =   8
         Top             =   1140
         Width           =   1920
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Patrimonial....:"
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
         Left            =   2400
         TabIndex        =   7
         Top             =   795
         Width           =   1920
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "MENSALIDADES A VENCER"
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
         Left            =   4830
         TabIndex        =   6
         Top             =   315
         Width           =   2535
      End
   End
   Begin ReportX.ReportSection rptcabrespend 
      Height          =   1275
      Left            =   9015
      Top             =   105
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   2249
      Tipo            =   2
      Begin VB.Line Line1 
         BorderWidth     =   2
         X1              =   0
         X2              =   11900
         Y1              =   1245
         Y2              =   1245
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Resumo das pendências - Data ref:"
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
         Left            =   30
         TabIndex        =   5
         Top             =   330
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
         Left            =   9465
         TabIndex        =   4
         Top             =   870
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
         TabIndex        =   3
         Top             =   870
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
         TabIndex        =   2
         Top             =   60
         Width           =   7785
      End
   End
   Begin ReportX.ReportMain rptrespend 
      Height          =   480
      Left            =   210
      TabIndex        =   1
      Top             =   5010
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
   Begin MSMask.MaskEdBox mskdtref 
      Height          =   300
      Left            =   3975
      TabIndex        =   0
      Top             =   3255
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
   Begin VB.Label Label16 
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
      Left            =   3975
      TabIndex        =   67
      Top             =   3045
      Width           =   1410
   End
   Begin VB.Image Image1 
      Height          =   6900
      Left            =   0
      Picture         =   "frmrespend.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   9600
   End
End
Attribute VB_Name = "frmrespend"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbmenscarn As New ADODB.Recordset
Dim tbmenstit As New ADODB.Recordset
Dim tbdivida As New ADODB.Recordset
Dim tbmensal As New ADODB.Recordset
Dim tbrecibo As New ADODB.Recordset
Dim wsubmavc As Double, wtotmavc As Double, wpatrmavc As Double, windmavc As Double, wextrmavc As Double
Dim wsubmvc As Double, wtotmvc As Double, wpatrmvc As Double, windmvc As Double, wextrmvc As Double
Dim wsubpvc As Double, wtotpvc As Double, wpatrpvc As Double, windpvc As Double
Dim wsubpavc As Double, wtotpavc As Double, wpatrpavc As Double, windpavc As Double
Dim wtotavc As Double, wtotvc As Double, wtotger As Double, wtotal As Double

Private Sub mskdtref_KeyDown(KeyCode As Integer, Shift As Integer)
   Dim wdtref
   If KeyCode = vbKeyReturn Then
      If IsDate(mskdtref) Then
         mskdtref = Format(mskdtref, "dd/mm/yyyy")
         wtotmvc = 0
         wpatrmavc = 0
         windmavc = 0
         wextrmavc = 0
         wtotavc = 0
         wtotger = 0
         wsubmavc = 0
         wdtref = Format(CDate(mskdtref) + 30, "yyyy/mm") + "/0" + "1"
         fechamenscarn
         tbmenscarn.Open "select * from pesqmenscarndtvctoref ('" & Format(mskdtref, "yyyy/mm/dd") & "', '" & wdtref & "')", BancoSQL
         If Not tbmenscarn.EOF Then
            tbmenscarn.MoveFirst
            Do
               If Mid(tbmenscarn!codsoc, 1, 1) = 1 Then
                  wpatrmavc = wpatrmavc + tbmenscarn!Vlmensal
               ElseIf Mid(tbmenscarn!codsoc, 1, 1) = 3 Then
                  windmavc = windmavc + tbmenscarn!Vlmensal
               ElseIf Mid(tbmenscarn!codsoc, 1, 1) = 5 Then
                  wextrmavc = wextrmavc + tbmenscarn!Vlmensal
               End If
               wsubmavc = wsubmavc + tbmenscarn!Vlmensal
               wtotmvc = wtotmvc + tbmenscarn!Vlmensal
               wtotavc = wtotavc + tbmenscarn!Vlmensal
               wtotger = wtotger + tbmenscarn!Vlmensal
               tbmenscarn.MoveNext
            Loop Until tbmenscarn.EOF
         End If
         wsubmvc = 0
         wpatrmvc = 0
         windmvc = 0
         wextrmvc = 0
         wtotvc = 0
         fechamenscarn
         tbmenscarn.Open "select * from pesqmenscarndtv ('" & Format(mskdtref, "yyyy/mm/dd") & "')", BancoSQL
         If Not tbmenscarn.EOF Then
            tbmenscarn.MoveFirst
            wtotal = 0
            Do
               fechamensal
               tbmensal.Open "select * from pesqmenscodamdtr ('" & Mid(tbmenscarn!codsoc, 1, 1) & "', '" & Format(Date, "yyyymm") & "')", BancoSQL
               If Not tbmensal.EOF Then
                  If CDate(Date) - tbmenscarn!dtvcto > 0 Then
                     wtotal = Format(tbmenscarn!Vlmensal + (tbmenscarn!Vlmensal * (((CDate(Date) - tbmenscarn!dtvcto) * tbmensal!pct_mult)) / 100), "##0.00")
                  Else
                     wtotal = Format(tbmenscarn!Vlmensal, "##0.00")
                  End If
               End If
               If Mid(tbmenscarn!codsoc, 1, 1) = 1 Then
                  wpatrmvc = wpatrmvc + wtotal
               ElseIf Mid(tbmenscarn!codsoc, 1, 1) = 3 Then
                  windmvc = windmvc + wtotal
               ElseIf Mid(tbmenscarn!codsoc, 1, 1) = 5 Then
                  wextrmvc = wextrmvc + wtotal
               End If
               wsubmvc = wsubmvc + wtotal
               wtotmvc = wtotmvc + wtotal
               wtotvc = wtotvc + wtotal
               wtotger = wtotger + wtotal
               tbmenscarn.MoveNext
            Loop Until tbmenscarn.EOF
         End If
         fechadivida
         tbdivida.Open "select * from pesqdivdtv ('" & Format(mskdtref, "yyyy/mm/dd") & "')", BancoSQL
         If Not tbdivida.EOF Then
            tbdivida.MoveFirst
            wtotal = 0
            Do
               If Mid(tbdivida!codsoc, 1, 1) = 1 Then
                  wpatrmvc = wpatrmvc + wtotal
               ElseIf Mid(tbdivida!codsoc, 1, 1) = 3 Then
                  windmvc = windmvc + wtotal
               ElseIf Mid(tbdivida!codsoc, 1, 1) = 5 Then
                  wextrmvc = wextrmvc + wtotal
               End If
               wsubmvc = wsubmvc + wtotal
               wtotmvc = wtotmvc + wtotal
               wtotvc = wtotvc + wtotal
               wtotger = wtotger + wtotal
               tbdivida.MoveNext
            Loop Until tbdivida.EOF
         End If
         wtotpvc = 0
         wpatrpavc = 0
         windpavc = 0
         wtotpavc = 0
         wsubpavc = 0
         fechamenstit
         tbmenstit.Open "select * from pesqmenstitdtvref ('" & Format(mskdtref, "yyyy/mm/dd") & "', '" & wdtref & "')", BancoSQL
         If Not tbmenstit.EOF Then
            tbmenstit.MoveFirst
            Do
               If Mid(tbmenstit!codsoc, 1, 1) = 1 Then
                  wpatrpavc = wpatrpavc + tbmenstit!Vlparc
               ElseIf Mid(tbmenstit!codsoc, 1, 1) = 3 Then
                  windpavc = windpavc + tbmenstit!Vlparc
               End If
               wsubpavc = wsubpavc + tbmenstit!Vlparc
               wtotpvc = wtotpvc + tbmenstit!Vlparc
               wtotavc = wtotpavc + tbmenstit!Vlparc
               wtotger = wtotger + tbmenstit!Vlparc
               tbmenstit.MoveNext
            Loop Until tbmenstit.EOF
         End If
         wsubpvc = 0
         wpatrpvc = 0
         windpvc = 0
         fechamenstit
         tbmenstit.Open "select * from pesqmenstitdtv ('" & Format(mskdtref, "yyyy/mm/dd") & "')", BancoSQL
         If Not tbmenstit.EOF Then
            wtotal = 0
            Do
               If CDate(Date) - tbmenstit!dtvenc > 0 Then
                  wtotal = Format(tbmenstit!Vlparc + (tbmenstit!Vlparc * (((CDate(Date) - tbmenstit!dtvenc) * tbmenstit!pctmult)) / 100), "##0.00")
               Else
                  wtotal = Format(tbmenstit!Vlparc, "##0.00")
               End If
               If Mid(tbmenstit!codsoc, 1, 1) = 1 Then
                  wpatrpvc = wpatrpvc + wtotal
               ElseIf Mid(tbmenstit!codsoc, 1, 1) = 3 Then
                  windpvc = windpvc + wtotal
               End If
               wsubpvc = wsubpvc + wtotal
               wtotpvc = wtotpvc + wtotal
               wtotvc = wtotvc + wtotal
               wtotger = wtotger + wtotal
               tbmenstit.MoveNext
            Loop Until tbmenstit.EOF
         End If
         fecharecibo
         tbrecibo.Open "select * from recibo", BancoSQL
         If Not tbrecibo.EOF Then
            lbldata = "Data: " + Format(Now, "dd/mm/yyyy")
            lblhora = "Hora: " + Format(Time, "hh:mm:ss")
            Label2 = Label2 + Format(mskdtref, "mm/yyyy")
            Set rptrespend.Recordset = tbrecibo
            rptrespend.Ativar
            Unload Me
         End If
      End If
   End If
End Sub

Private Sub rptrespend_FormulaCampo(ByVal Campo As String, Valor As Variant)
   Select Case Campo
      Case "patrimavc"
         Valor = wpatrmavc
      Case "indivavc"
         Valor = windmavc
      Case "extnumavc"
         Valor = wextrmavc
      Case "subtotavc"
         Valor = wsubmavc
      Case "patrimavc%"
         If wsubmavc > 0 Then Valor = wpatrmavc / wsubmavc
      Case "indivavc%"
         If wsubmavc > 0 Then Valor = windmavc / wsubmavc
      Case "extnumavc%"
         If wsubmavc > 0 Then Valor = wextrmavc / wsubmavc
      Case "subtotavc%"
         If wsubmavc > 0 Then Valor = wsubmavc / wsubmavc
      Case "patrimvc"
         Valor = wpatrmvc
      Case "indivvc"
         Valor = windmvc
      Case "extnumvc"
         Valor = wextrmvc
      Case "subtotvc"
         Valor = wsubmvc
      Case "totvc"
         Valor = wtotmvc
      Case "patrimvc%"
         If wsubmvc > 0 Then Valor = wpatrmvc / wsubmvc
      Case "indivvc%"
         If wsubmvc > 0 Then Valor = windmvc / wsubmvc
      Case "extnumvc%"
         If wsubmvc > 0 Then Valor = wextrmvc / wsubmvc
      Case "subtotvc%"
         If wsubmvc > 0 Then Valor = wsubmvc / wsubmvc
      Case "totvc%"
         If wsubmvc > 0 Or wsubpvc > 0 Or wsubmavc > 0 Or wsubpavc > 0 Then Valor = wtotmvc / (wsubmvc + wsubpvc + wsubmavc + wsubpavc)
      Case "patrimpavc"
         Valor = wpatrpavc
      Case "indivpavc"
         Valor = windpavc
      Case "subtotpavc"
         Valor = wsubpavc
      Case "patrimpavc%"
         If wsubpavc > 0 Then Valor = wpatrpavc / wsubpavc
      Case "indivpavc%"
         If wsubpavc > 0 Then Valor = windpavc / wsubpavc
      Case "subtotpavc%"
         If wsubpavc > 0 Then Valor = wsubpavc / wsubpavc
      Case "patrimpvc"
         Valor = wpatrpvc
      Case "indivpvc"
         Valor = windpvc
      Case "subtotpvc"
         Valor = wsubpvc
      Case "totpvc"
         Valor = wtotpvc
      Case "patrimpvc%"
         If wsubpvc > 0 Then Valor = wpatrpvc / wsubpvc
      Case "indivpvc%"
         If wsubpvc > 0 Then Valor = windpvc / wsubpvc
      Case "subtotpvc%"
         If wsubpvc > 0 Then Valor = wsubpvc / wsubpvc
      Case "totpvc%"
         If wsubmvc > 0 Or wsubpvc > 0 Or wsubmavc > 0 Or wsubpavc > 0 Then Valor = wtotpvc / (wsubmvc + wsubpvc + wsubmavc + wsubpavc)
      Case "totgervc"
         Valor = wsubmvc + wsubpvc
      Case "totgervc%"
         If wsubmvc > 0 Or wsubpvc > 0 Or wsubmavc > 0 Or wsubpavc > 0 Then Valor = (wsubmvc + wsubpvc) / (wsubmvc + wsubpvc + wsubmavc + wsubpavc)
      Case "totgeravc"
         Valor = wsubmavc + wsubpavc
      Case "totgeravc%"
         If wsubmvc > 0 Or wsubpvc > 0 Or wsubmavc > 0 Or wsubpavc > 0 Then Valor = (wsubmavc + wsubpavc) / (wsubmvc + wsubpvc + wsubmavc + wsubpavc)
      Case "totgeral"
         Valor = wsubmvc + wsubpvc + wsubmavc + wsubpavc
      Case "totgeral%"
         If wsubmvc > 0 Or wsubpvc > 0 Or wsubmavc > 0 Or wsubpavc > 0 Then Valor = (wsubmvc + wsubpvc + wsubmavc + wsubpavc) / (wsubmvc + wsubpvc + wsubmavc + wsubpavc)
   End Select
End Sub

Private Sub fechamenscarn()
   On Error GoTo sai
   tbmenscarn.Close
sai:
End Sub

Private Sub fechamenstit()
   On Error GoTo sai
   tbmenstit.Close
sai:
End Sub

Private Sub fechadivida()
   On Error GoTo sai
   tbdivida.Close
sai:
End Sub

Private Sub fechamensal()
   On Error GoTo sai
   tbmensal.Close
sai:
End Sub

Private Sub fecharecibo()
   On Error GoTo sai
   tbrecibo.Close
sai:
End Sub
