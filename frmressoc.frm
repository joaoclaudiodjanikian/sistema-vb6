VERSION 5.00
Object = "{D2618305-B2BB-11D2-925E-444553540000}#1.5#0"; "ReportX.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmressoc 
   ClientHeight    =   6900
   ClientLeft      =   1350
   ClientTop       =   2250
   ClientWidth     =   9600
   LinkTopic       =   "Form1"
   ScaleHeight     =   12.171
   ScaleMode       =   7  'Centimeter
   ScaleWidth      =   16.933
   Begin ReportX.ReportSection rptdetsocpend 
      Height          =   2385
      Left            =   2625
      Top             =   4200
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   4207
      Begin ReportX.ReportField ReportField2 
         Height          =   240
         Left            =   5025
         TabIndex        =   0
         Top             =   45
         Width           =   870
         _ExtentX        =   1535
         _ExtentY        =   423
         Campo           =   "qttotind"
         Formato         =   "0"
         Caption         =   ""
         TipoCampo       =   5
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
         Left            =   1575
         TabIndex        =   1
         Top             =   45
         Width           =   810
         _ExtentX        =   1429
         _ExtentY        =   423
         Campo           =   "qttotpat"
         Formato         =   "0"
         Caption         =   ""
         TipoCampo       =   5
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
      Begin ReportX.ReportField ReportField3 
         Height          =   240
         Left            =   9540
         TabIndex        =   9
         Top             =   45
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   423
         Campo           =   "qttothon"
         Formato         =   "0"
         Caption         =   ""
         TipoCampo       =   5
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
      Begin ReportX.ReportField ReportField4 
         Height          =   240
         Left            =   7305
         TabIndex        =   10
         Top             =   45
         Width           =   810
         _ExtentX        =   1429
         _ExtentY        =   423
         Campo           =   "qttotext"
         Formato         =   "0"
         Caption         =   ""
         TipoCampo       =   5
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
      Begin ReportX.ReportField ReportField5 
         Height          =   240
         Left            =   5670
         TabIndex        =   13
         Top             =   465
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   423
         Campo           =   "qttotindint"
         Formato         =   "0"
         Caption         =   ""
         TipoCampo       =   5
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
      Begin ReportX.ReportField ReportField6 
         Height          =   240
         Left            =   3480
         TabIndex        =   14
         Top             =   465
         Width           =   810
         _ExtentX        =   1429
         _ExtentY        =   423
         Campo           =   "qttotpatint"
         Formato         =   "0"
         Caption         =   ""
         TipoCampo       =   5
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
      Begin ReportX.ReportField ReportField7 
         Height          =   240
         Left            =   8700
         TabIndex        =   17
         Top             =   465
         Width           =   810
         _ExtentX        =   1429
         _ExtentY        =   423
         Campo           =   "qttotextint"
         Formato         =   "0"
         Caption         =   ""
         TipoCampo       =   5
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
      Begin ReportX.ReportField ReportField8 
         Height          =   240
         Left            =   5670
         TabIndex        =   20
         Top             =   930
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   423
         Campo           =   "qttotind50"
         Formato         =   "0"
         Caption         =   ""
         TipoCampo       =   5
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
      Begin ReportX.ReportField ReportField9 
         Height          =   240
         Left            =   3480
         TabIndex        =   21
         Top             =   930
         Width           =   810
         _ExtentX        =   1429
         _ExtentY        =   423
         Campo           =   "qttotpat50"
         Formato         =   "0"
         Caption         =   ""
         TipoCampo       =   5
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
      Begin ReportX.ReportField ReportField10 
         Height          =   240
         Left            =   8700
         TabIndex        =   24
         Top             =   930
         Width           =   810
         _ExtentX        =   1429
         _ExtentY        =   423
         Campo           =   "qttotext50"
         Formato         =   "0"
         Caption         =   ""
         TipoCampo       =   5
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
      Begin ReportX.ReportField ReportField11 
         Height          =   240
         Left            =   5670
         TabIndex        =   27
         Top             =   1335
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   423
         Campo           =   "qttotindise"
         Formato         =   "0"
         Caption         =   ""
         TipoCampo       =   5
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
      Begin ReportX.ReportField ReportField12 
         Height          =   240
         Left            =   3480
         TabIndex        =   28
         Top             =   1335
         Width           =   810
         _ExtentX        =   1429
         _ExtentY        =   423
         Campo           =   "qttotpatise"
         Formato         =   "0"
         Caption         =   ""
         TipoCampo       =   5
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
      Begin ReportX.ReportField ReportField13 
         Height          =   240
         Left            =   8700
         TabIndex        =   31
         Top             =   1335
         Width           =   810
         _ExtentX        =   1429
         _ExtentY        =   423
         Campo           =   "qttotextise"
         Formato         =   "0"
         Caption         =   ""
         TipoCampo       =   5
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
      Begin ReportX.ReportField ReportField14 
         Height          =   240
         Left            =   3285
         TabIndex        =   34
         Top             =   45
         Width           =   810
         _ExtentX        =   1429
         _ExtentY        =   423
         Campo           =   "qttotfam"
         Formato         =   "0"
         Caption         =   ""
         TipoCampo       =   5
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
      Begin ReportX.ReportField ReportField15 
         Height          =   240
         Left            =   5670
         TabIndex        =   36
         Top             =   1755
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   423
         Campo           =   "qttothondep"
         Formato         =   "0"
         Caption         =   ""
         TipoCampo       =   5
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
      Begin ReportX.ReportField ReportField16 
         Height          =   240
         Left            =   3480
         TabIndex        =   37
         Top             =   1755
         Width           =   810
         _ExtentX        =   1429
         _ExtentY        =   423
         Campo           =   "qttotpatdep"
         Formato         =   "0"
         Caption         =   ""
         TipoCampo       =   5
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
      Begin VB.Label Label22 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "patrimoniais:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   2085
         TabIndex        =   40
         Top             =   1755
         Width           =   1350
      End
      Begin VB.Label Label21 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "honorários:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   4425
         TabIndex        =   39
         Top             =   1755
         Width           =   1185
      End
      Begin VB.Label Label20 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "dependentes:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   420
         TabIndex        =   38
         Top             =   1755
         Width           =   1440
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "famil:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   2565
         TabIndex        =   35
         Top             =   30
         Width           =   570
      End
      Begin VB.Label Label18 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "isentos:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   1035
         TabIndex        =   33
         Top             =   1335
         Width           =   825
      End
      Begin VB.Label Label17 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "extranumerários:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   6900
         TabIndex        =   32
         Top             =   1335
         Width           =   1740
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "individuais:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   4425
         TabIndex        =   30
         Top             =   1335
         Width           =   1200
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "patrimoniais:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   2085
         TabIndex        =   29
         Top             =   1335
         Width           =   1350
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "50%:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   1350
         TabIndex        =   26
         Top             =   930
         Width           =   510
      End
      Begin VB.Label Label13 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "extranumerários:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   6900
         TabIndex        =   25
         Top             =   930
         Width           =   1740
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "individuais:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   4425
         TabIndex        =   23
         Top             =   930
         Width           =   1200
      End
      Begin VB.Label Label11 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "patrimoniais:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   2085
         TabIndex        =   22
         Top             =   930
         Width           =   1350
      End
      Begin VB.Label Label10 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "integral:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   1020
         TabIndex        =   19
         Top             =   465
         Width           =   855
      End
      Begin VB.Label Label9 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "extranumerários:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   6900
         TabIndex        =   18
         Top             =   465
         Width           =   1740
      End
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "individuais:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   4425
         TabIndex        =   16
         Top             =   465
         Width           =   1200
      End
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "patrimoniais:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   2085
         TabIndex        =   15
         Top             =   465
         Width           =   1350
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "honorários:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   8325
         TabIndex        =   12
         Top             =   45
         Width           =   1185
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "extranum:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   6030
         TabIndex        =   11
         Top             =   45
         Width           =   1005
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "indiv:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   4260
         TabIndex        =   8
         Top             =   45
         Width           =   570
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "patrim:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   690
         TabIndex        =   7
         Top             =   45
         Width           =   720
      End
   End
   Begin ReportX.ReportSection rptcabsocpend 
      Height          =   1830
      Left            =   6195
      Top             =   1980
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   3228
      Tipo            =   2
      Begin VB.Line Line1 
         BorderWidth     =   2
         X1              =   0
         X2              =   11900
         Y1              =   1800
         Y2              =   1800
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Relatório de resumo do quadro associativo"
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
         Left            =   60
         TabIndex        =   5
         Top             =   645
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
         Left            =   9315
         TabIndex        =   4
         Top             =   1185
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
         Top             =   1185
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
         Top             =   360
         Width           =   7785
      End
   End
   Begin MSComDlg.CommonDialog comdial 
      Left            =   1140
      Top             =   4995
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin ReportX.ReportMain rptrespend 
      Height          =   480
      Left            =   240
      TabIndex        =   6
      Top             =   4995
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
      PaginaReal      =   -1  'True
      Registrado      =   0   'False
   End
   Begin VB.Image Image1 
      Height          =   6900
      Left            =   0
      Picture         =   "frmressoc.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   9600
   End
End
Attribute VB_Name = "frmressoc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim wtotpat, wtotfam, wtotind, wtotext, wtothon As Integer
Dim wtotpatint, wtotindint, wtotextint As Integer
Dim wtotpat50, wtotind50, wtotext50 As Integer
Dim wtotpatise, wtotindise, wtotextise As Integer
Dim wtotpatdep, wtothondep As Integer
Dim tbsocios As New ADODB.Recordset
Dim tbrecibo As New ADODB.Recordset
Dim wcat As String * 2
Dim i As Double

Private Sub Form_Activate()
   Dim pgi, pgf, nrocp, i
   fechasocios
   tbsocios.Open "select * from pesqsoctodos ('1')", BancoSQL
   If Not tbsocios.EOF Then
      tbsocios.MoveLast
      wtotpat = tbsocios.RecordCount
      fechasocios
      tbsocios.Open "select * from pesqdeptodos ('1')", BancoSQL
      If Not tbsocios.EOF Then
         tbsocios.MoveLast
         wtotpatdep = tbsocios.RecordCount
      End If
   End If
   fechasocios
   tbsocios.Open "select * from pesqsoctodos ('2')", BancoSQL
   If Not tbsocios.EOF Then
      tbsocios.MoveLast
      wtotfam = tbsocios.RecordCount
   End If
   fechasocios
   tbsocios.Open "select * from pesqsoctodos ('3')", BancoSQL
   If Not tbsocios.EOF Then
      tbsocios.MoveLast
      wtotind = tbsocios.RecordCount
   End If
   fechasocios
   tbsocios.Open "select * from pesqsoctodos ('5')", BancoSQL
   If Not tbsocios.EOF Then
      tbsocios.MoveLast
      wtotext = tbsocios.RecordCount
   End If
   fechasocios
   tbsocios.Open "select * from pesqsoctodos ('6')", BancoSQL
   If Not tbsocios.EOF Then
      tbsocios.MoveLast
      wtothon = tbsocios.RecordCount
      fechasocios
      tbsocios.Open "select * from pesqdeptodos ('6')", BancoSQL
      If Not tbsocios.EOF Then
         tbsocios.MoveLast
         wtothondep = tbsocios.RecordCount
      End If
   End If
   wcat = "01"
   fechasocios
   tbsocios.Open "select * from pesqsoccat ('1', '" & wcat & "')", BancoSQL
   If Not tbsocios.EOF Then
      tbsocios.MoveLast
      wtotpatint = tbsocios.RecordCount
   End If
   wcat = "15"
   fechasocios
   tbsocios.Open "select * from pesqsoccat ('1', '" & wcat & "')", BancoSQL
   If Not tbsocios.EOF Then
      tbsocios.MoveLast
      wtotpat50 = tbsocios.RecordCount
   End If
   wcat = "10"
   fechasocios
   tbsocios.Open "select * from pesqsoccat ('1', '" & wcat & "')", BancoSQL
   If Not tbsocios.EOF Then
      tbsocios.MoveLast
      wtotpatise = tbsocios.RecordCount
   End If
   wcat = "01"
   fechasocios
   tbsocios.Open "select * from pesqsoccat ('3', '" & wcat & "')", BancoSQL
   If Not tbsocios.EOF Then
      tbsocios.MoveLast
      wtotindint = tbsocios.RecordCount
   End If
   wcat = "15"
   wtotind50 = 0
   fechasocios
   tbsocios.Open "select * from pesqsoccat ('3', '" & wcat & "')", BancoSQL
   If Not tbsocios.EOF Then
      tbsocios.MoveLast
      wtotind50 = tbsocios.RecordCount
   End If
   wcat = "10"
   fechasocios
   tbsocios.Open "select * from pesqsoccat ('3', '" & wcat & "')", BancoSQL
   If Not tbsocios.EOF Then
      tbsocios.MoveLast
      wtotindise = tbsocios.RecordCount
   End If
   wcat = "01"
   fechasocios
   tbsocios.Open "select * from pesqsoccat ('5', '" & wcat & "')", BancoSQL
   If Not tbsocios.EOF Then
      tbsocios.MoveLast
      wtotextint = tbsocios.RecordCount
   End If
   wcat = "15"
   fechasocios
   tbsocios.Open "select * from pesqsoccat ('5', '" & wcat & "')", BancoSQL
   If Not tbsocios.EOF Then
      tbsocios.MoveLast
      wtotext50 = tbsocios.RecordCount
   End If
   wcat = "10"
   fechasocios
   tbsocios.Open "select * from pesqsoccat ('5', '" & wcat & "')", BancoSQL
   If Not tbsocios.EOF Then
      tbsocios.MoveLast
      wtotextise = tbsocios.RecordCount
   End If
   fecharecibo
   tbrecibo.Open "select * from recibo", BancoSQL
   If Not tbrecibo.EOF Then
      If MsgBox("Imprime em jato de tinta", vbQuestion + vbYesNo, "Impressão") = vbYes Then
         Set rptrespend.Recordset = tbrecibo
         lbldata = "Data: " + Format(Now, "dd/mm/yyyy")
         lblhora = "Hora: " + Format(Time, "hh:mm:ss")
         Label2 = Label2
         rptrespend.Ativar
         Unload Me
      Else
         comdial.CancelError = True
         On Error GoTo trataerro
         comdial.ShowPrinter
         pgi = comdial.FromPage
         pgf = comdial.ToPage
         nrocp = comdial.Copies
         For i = 1 To nrocp
            tbrecibo.MoveFirst
            Open "lpt1:" For Output As #1
            Print #1, Chr(27) + "C" + Chr(66)
            Print #1, "------------------------------------------------------------------------------"
            Print #1, "|                                                                            |"
            Print #1, "|                * * *  L I N S  C O U N T R Y  C L U B  * * *               |"
            Print #1, "|                                                                            |"
            Print #1, "------------------------------------------------------------------------------"
            Print #1, "|                                                                            |"
            Print #1, "|               Relatorio de resumo do quadro associativo"; Tab(78); "|"
            Print #1, "|"; Tab(78); "|"
            Print #1, "| " + "Data: " + Format(Now, "dd/mm/yyyy"); Tab(60); "Hora: " + Format(Time, "hh:mm:ss"); Tab(78); "|"
            Print #1, "|"; Tab(78); "|"
            Print #1, "|                                                                            |"
            Print #1, "------------------------------------------------------------------------------"
                      '12345678901234567890123456789012345678901234567890123456789012345678901234567890
            Print #1, "Patrim: " + Format(wtotpat, "####0") + "Famil: " + Format(wtotfam, "####0") + " Indiv: " + Format(wtotind, "####0") + _
                      " Extranum: " + Format(wtotext, "####0") + " Honorarios: " + Format(wtothon, "####0")
            Print #1, "    Integral: " + "Patrimoniais: " + Format(wtotpatint, "####0") + " Individuais: " + Format(wtotindint, "####0") + _
                      " Extranumerarios: " + Format(wtotextint, "####0")
            Print #1, "         50%: " + "Patrimoniais: " + Format(wtotpat50, "####0") + " Individuais: " + Format(wtotind50, "####0") + _
                      " Extranumerarios: " + Format(wtotext50, "####0")
            Print #1, "      isento: " + "Patrimoniais: " + Format(wtotpatise, "####0") + " Individuais: " + Format(wtotindise, "####0") + _
                      " Extranumerarios: " + Format(wtotextise, "####0")
            Print #1, " Dependentes: " + "Patrimoniais: " + Format(wtotpatdep, "####0") + " Honorarios: " + Format(wtothondep, "####0")
            Close #1
         Next
trataerro:
      End If
   End If
End Sub

Private Sub rptrespend_FormulaCampo(ByVal Campo As String, Valor As Variant)
   Select Case Campo
      Case "qttotpat"
         Valor = wtotpat
      Case "qttotfam"
         Valor = wtotfam
      Case "qttotind"
         Valor = wtotind
      Case "qttotext"
         Valor = wtotext
      Case "qttothon"
         Valor = wtothon
      Case "qttotpatint"
         Valor = wtotpatint
      Case "qttotindint"
         Valor = wtotindint
      Case "qttotextint"
         Valor = wtotextint
      Case "qttotpat50"
         Valor = wtotpat50
      Case "qttotind50"
         Valor = wtotind50
      Case "qttotext50"
         Valor = wtotext50
      Case "qttotpatise"
         Valor = wtotpatise
      Case "qttotindise"
         Valor = wtotindise
      Case "qttotextise"
         Valor = wtotextise
      Case "qttotpatdep"
         Valor = wtotpatdep
      Case "qttothondep"
         Valor = wtothondep
   End Select
End Sub

Private Sub fechasocios()
   On Error GoTo sai
   tbsocios.Close
sai:
End Sub

Private Sub fecharecibo()
   On Error GoTo sai
   tbrecibo.Close
sai:
End Sub
