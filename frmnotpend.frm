VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{D2618305-B2BB-11D2-925E-444553540000}#1.5#0"; "ReportX.ocx"
Begin VB.Form frmnotpend 
   ClientHeight    =   3915
   ClientLeft      =   2970
   ClientTop       =   1965
   ClientWidth     =   6585
   LinkTopic       =   "Form1"
   ScaleHeight     =   6.906
   ScaleMode       =   7  'Centimeter
   ScaleWidth      =   11.615
   Begin ReportX.ReportSection ReportSection1 
      Height          =   12435
      Left            =   6495
      Top             =   -2805
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   21934
      Ordem           =   1
      Begin ReportX.ReportField ReportField19 
         Height          =   240
         Left            =   915
         TabIndex        =   33
         Top             =   5490
         Width           =   2940
         _ExtentX        =   5186
         _ExtentY        =   423
         Campo           =   "sexo1"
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
      Begin ReportX.ReportField ReportField18 
         Height          =   240
         Left            =   5940
         TabIndex        =   32
         Top             =   4890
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
         Left            =   4035
         TabIndex        =   30
         Top             =   3600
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
         Left            =   4035
         TabIndex        =   29
         Top             =   3285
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
         Left            =   3840
         TabIndex        =   17
         Top             =   2190
         Width           =   1170
         _ExtentX        =   2064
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
         Left            =   7140
         TabIndex        =   15
         Top             =   690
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
         Left            =   5595
         TabIndex        =   13
         Top             =   690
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
         Left            =   4890
         TabIndex        =   11
         Top             =   690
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
         Left            =   5115
         TabIndex        =   18
         Top             =   2190
         Width           =   1170
         _ExtentX        =   2064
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
         Left            =   6375
         TabIndex        =   19
         Top             =   2190
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   423
         Campo           =   "mes3"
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
         Left            =   7650
         TabIndex        =   20
         Top             =   2190
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   423
         Campo           =   "mes4"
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
         Left            =   8910
         TabIndex        =   21
         Top             =   2190
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   423
         Campo           =   "mes5"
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
      Begin ReportX.ReportField ReportField9 
         Height          =   240
         Left            =   10185
         TabIndex        =   22
         Top             =   2190
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   423
         Campo           =   "mes6"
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
         Left            =   3840
         TabIndex        =   23
         Top             =   2520
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   423
         Campo           =   "mes7"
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
         Left            =   5115
         TabIndex        =   24
         Top             =   2520
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   423
         Campo           =   "mes8"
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
      Begin ReportX.ReportField ReportField12 
         Height          =   240
         Left            =   6375
         TabIndex        =   25
         Top             =   2520
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   423
         Campo           =   "mes9"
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
         Left            =   7650
         TabIndex        =   26
         Top             =   2520
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   423
         Campo           =   "mes10"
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
      Begin ReportX.ReportField ReportField14 
         Height          =   240
         Left            =   8910
         TabIndex        =   27
         Top             =   2520
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   423
         Campo           =   "mes11"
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
      Begin ReportX.ReportField ReportField15 
         Height          =   240
         Left            =   10185
         TabIndex        =   28
         Top             =   2520
         Width           =   1170
         _ExtentX        =   2064
         _ExtentY        =   423
         Campo           =   "mes12"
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
      Begin ReportX.ReportField ReportField20 
         Height          =   240
         Left            =   4035
         TabIndex        =   49
         Top             =   3915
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
      Begin ReportX.ReportField ReportField21 
         Height          =   240
         Left            =   6720
         TabIndex        =   50
         Top             =   3915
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
      Begin ReportX.ReportField ReportField22 
         Height          =   240
         Left            =   4035
         TabIndex        =   51
         Top             =   4215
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
      Begin ReportX.ReportField ReportField23 
         Height          =   240
         Left            =   4035
         TabIndex        =   52
         Top             =   4515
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
      Begin VB.Label Label29 
         BackStyle       =   0  'Transparent
         Caption         =   $"frmnotpend.frx":0000
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   690
         Left            =   900
         TabIndex        =   53
         Top             =   7545
         Width           =   10455
         WordWrap        =   -1  'True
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
         Left            =   5565
         TabIndex        =   46
         Top             =   11520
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
         Left            =   5115
         TabIndex        =   45
         Top             =   11295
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
         Left            =   5145
         TabIndex        =   44
         Top             =   9900
         Width           =   1800
      End
      Begin VB.Label Label23 
         BackStyle       =   0  'Transparent
         Caption         =   "                                   Certo  de  contarmos  com  o  atendimento  no  prazo assinalado, somos gratos."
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
         Left            =   930
         TabIndex        =   43
         Top             =   9060
         Width           =   10455
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label22 
         BackStyle       =   0  'Transparent
         Caption         =   $"frmnotpend.frx":00C7
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   690
         Left            =   930
         TabIndex        =   42
         Top             =   8235
         Width           =   10455
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label21 
         BackStyle       =   0  'Transparent
         Caption         =   "letra (a) do Estatuto, sob pena de eliminação do quadro associativo."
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
         Left            =   915
         TabIndex        =   41
         Top             =   7305
         Width           =   8160
      End
      Begin VB.Label Label20 
         BackStyle       =   0  'Transparent
         Caption         =   "o pagamento de seu débito, conforme consta no artigo 26"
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
         Left            =   4785
         TabIndex        =   40
         Top             =   7035
         Width           =   6600
      End
      Begin VB.Label Label19 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "PRAZO DE QUINZE(15) DIAS, "
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   915
         TabIndex        =   39
         Top             =   7035
         Width           =   3900
      End
      Begin VB.Label Label18 
         BackStyle       =   0  'Transparent
         Caption         =   "Portanto,  solicitamos  a V.Sª, que efetue dentro do"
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
         Left            =   5145
         TabIndex        =   38
         Top             =   6795
         Width           =   6240
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label17 
         BackStyle       =   0  'Transparent
         Caption         =   $"frmnotpend.frx":0191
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
         Left            =   915
         TabIndex        =   37
         Top             =   6090
         Width           =   10470
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label16 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "a V.Sª,  que"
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
         Left            =   9945
         TabIndex        =   36
         Top             =   5865
         Width           =   1440
      End
      Begin VB.Label Label15 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "NOTIFICAR"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   8550
         TabIndex        =   35
         Top             =   5865
         Width           =   1350
      End
      Begin VB.Label Label14 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Servimo-nos da presente para"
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
         Left            =   5130
         TabIndex        =   34
         Top             =   5865
         Width           =   3360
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
         TabIndex        =   31
         Top             =   4890
         Width           =   1800
      End
      Begin VB.Label Label12 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "REF.: Pendências de mensalidades"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   4350
         TabIndex        =   16
         Top             =   1785
         Width           =   4800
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
         Left            =   6825
         TabIndex        =   14
         Top             =   690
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
         Left            =   5280
         TabIndex        =   12
         Top             =   690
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
         Left            =   4260
         TabIndex        =   10
         Top             =   690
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
         TabIndex        =   9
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
         TabIndex        =   8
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
         TabIndex        =   7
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
         TabIndex        =   6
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
         TabIndex        =   5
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
         Left            =   705
         TabIndex        =   4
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
         TabIndex        =   3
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
         TabIndex        =   2
         Top             =   2490
         Width           =   2040
      End
      Begin VB.Image Image2 
         Height          =   1890
         Left            =   720
         Picture         =   "frmnotpend.frx":0241
         Stretch         =   -1  'True
         Top             =   555
         Width           =   2550
      End
   End
   Begin ReportX.ReportMain rptnotpend 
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
      Left            =   2655
      TabIndex        =   0
      Top             =   1935
      Width           =   1530
      _ExtentX        =   2699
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
   Begin VB.Label Label28 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   14.25
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   405
      Left            =   420
      TabIndex        =   48
      Top             =   2430
      Width           =   120
   End
   Begin VB.Label Label27 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Data referência"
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
      Left            =   2655
      TabIndex        =   47
      Top             =   1725
      Width           =   1335
   End
   Begin VB.Image Image1 
      Height          =   3900
      Left            =   0
      Picture         =   "frmnotpend.frx":589E
      Stretch         =   -1  'True
      Top             =   0
      Width           =   6630
   End
End
Attribute VB_Name = "frmnotpend"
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

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "NOTIFICAÇÃO DE PENDÊNCIAS"
End Sub

Private Sub mskdtref_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn And IsDate(mskdtref) Then
      BancoSQL.Execute "create table rolsoc " _
                  & "(codsoc numeric, dtvcto1 date, dtvcto2 date, dtvcto3 date, dtvcto4 date, dtvcto5 date, dtvcto6 date, dtvcto7 date, dtvcto8 date, dtvcto9 date, dtvcto10 date, dtvcto11 date, dtvcto12 date, valor12 numeric, tipo1 character (1), tipo2 character (1), tipo3 character (1), tipo4 character (1), tipo5 character (1), tipo6 character (1), tipo7 character (1), tipo8 character (1), tipo9 character (1), tipo10 character (1), tipo11 character (1), tipo12 character (1))"
      BancoSQL.Execute "create table rol " _
                  & "(codsoc numeric, dtvcto date, tipo character (1))"
      fechamenscarn
      tbmenscarn.Open "select * from pesqmenscarndtvcto ('" & Format(CDate(mskdtref) - 30, "yyyymm") + "15" & "')", BancoSQL
      fechadivida
      tbdivida.Open "select * from pesqdivdtvcto ('" & Format(CDate(mskdtref) - 30, "yyyymm") + "15" & "')", BancoSQL
      fechamenstit
      tbmenstit.Open "select * from pesqmenstitdtvcto ('" & Format(CDate(mskdtref) - 30, "yyyymm") + "15" & "')", BancoSQL
      fecharol
      tbrol.Open "select * from rol", BancoSQL
      If Not tbmenscarn.EOF Then
         Do
            BancoSQL.Execute "insert into rol " _
            & "(codsoc, dtvcto, tipo) values ('" & tbmenscarn!codsoc & "', " _
            & "'" & Format(tbmenscarn!dtvcto, "yyyy/mm/dd") & "', 'C')"
            tbmenscarn.MoveNext
         Loop Until tbmenscarn.EOF
      End If
      If Not tbdivida.EOF Then
         Do
            BancoSQL.Execute "insert into rol " _
            & "(codsoc, dtvcto, tipo) values ('" & tbdivida!codsoc & "', " _
            & "'" & Format(tbdivida!dtvcto, "yyyy/mm/dd") & "', 'C')"
            tbdivida.MoveNext
         Loop Until tbdivida.EOF
      End If
      If Not tbmenstit.EOF Then
         Do
            BancoSQL.Execute "insert into rol " _
            & "(codsoc, dtvcto, tipo) values ('" & tbmenstit!codsoc & "', " _
            & "'" & Format(tbmenstit!dtvenc, "yyyy/mm/dd") & "', 'T')"
            tbmenstit.MoveNext
         Loop Until tbmenstit.EOF
      End If
      fecharol
      tbrol.Open "select * from rol order by codsoc, dtvcto", BancoSQL
      If Not tbrol.EOF Then
         Do
            fecharolsoc
            tbrolsoc.Open "select * " _
                     & "from rolsoc " _
                     & "where codsoc = " & tbrol!codsoc & "", BancoSQL
            If tbrolsoc.EOF Then
               BancoSQL.Execute "insert into rolsoc " _
                              & "(codsoc, dtvcto1, tipo1) values ('" & tbrol!codsoc & "', " _
                              & "'" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', '" & tbrol!Tipo & "')"
            Else
               With tbrolsoc
                  If IsNull(!dtvcto2) Then
                     BancoSQL.Execute "update rolsoc " _
                              & "set dtvcto2 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "tipo2 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto3) Then
                     BancoSQL.Execute "update rolsoc " _
                              & "set dtvcto3 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "tipo3 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto4) Then
                     BancoSQL.Execute "update rolsoc " _
                              & "set dtvcto4 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "tipo4 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto5) Then
                     BancoSQL.Execute "update rolsoc " _
                              & "set dtvcto5 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "tipo5 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto6) Then
                     BancoSQL.Execute "update rolsoc " _
                              & "set dtvcto6 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "tipo6 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto7) Then
                     BancoSQL.Execute "update rolsoc " _
                              & "set dtvcto7 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "tipo7 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto8) Then
                     BancoSQL.Execute "update rolsoc " _
                              & "set dtvcto8 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "tipo8 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto9) Then
                     BancoSQL.Execute "update rolsoc " _
                              & "set dtvcto9 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "tipo9 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto10) Then
                     BancoSQL.Execute "update rolsoc " _
                              & "set dtvcto10 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "tipo10 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto11) Then
                     BancoSQL.Execute "update rolsoc " _
                              & "set dtvcto11 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "tipo11 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto12) Then
                     BancoSQL.Execute "update rolsoc " _
                              & "set dtvcto12 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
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
               & "from rolsoc " _
               & "where to_char(dtvcto3, 'yyyymmdd') <> '" & Format("1111/11/11", "yyyymmdd") & "'", BancoSQL
      If Not tbrolsoc.EOF Then
         Set rptnotpend.Recordset = tbrolsoc
         rptnotpend.Ativar
      End If
      tbrolsoc.Close
      tbrol.Close
      BancoSQL.Execute "drop table rolsoc"
      BancoSQL.Execute "drop table rol"
   ElseIf KeyCode = vbKeyF2 Then
      On Error GoTo pula
      BancoSQL.Execute "drop table rolsoc"
pula:
   ElseIf KeyCode = vbKeyF3 Then
      On Error GoTo pula1
      BancoSQL.Execute "drop table rol"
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
      Case "mes1"
         Valor = tbrolsoc!tipo1 + "-" + Format(tbrolsoc!dtvcto1, "mm/yyyy")
      Case "mes2"
         Valor = tbrolsoc!tipo2 + "-" + Format(tbrolsoc!dtvcto2, "mm/yyyy")
      Case "mes3"
         Valor = tbrolsoc!tipo3 + "-" + Format(tbrolsoc!dtvcto3, "mm/yyyy")
      Case "mes4"
         Valor = tbrolsoc!tipo4 + "-" + Format(tbrolsoc!dtvcto4, "mm/yyyy")
      Case "mes5"
         Valor = tbrolsoc!tipo5 + "-" + Format(tbrolsoc!dtvcto5, "mm/yyyy")
      Case "mes6"
         Valor = tbrolsoc!tipo6 + "-" + Format(tbrolsoc!dtvcto6, "mm/yyyy")
      Case "mes7"
         Valor = tbrolsoc!tipo7 + "-" + Format(tbrolsoc!dtvcto7, "mm/yyyy")
      Case "mes8"
         Valor = tbrolsoc!tipo8 + "-" + Format(tbrolsoc!dtvcto8, "mm/yyyy")
      Case "mes9"
         Valor = tbrolsoc!tipo9 + "-" + Format(tbrolsoc!dtvcto9, "mm/yyyy")
      Case "mes10"
         Valor = tbrolsoc!tipo10 + "-" + Format(tbrolsoc!dtvcto10, "mm/yyyy")
      Case "mes11"
         Valor = tbrolsoc!tipo11 + "-" + Format(tbrolsoc!dtvcto11, "mm/yyyy")
      Case "mes12"
         Valor = tbrolsoc!tipo12 + "-" + Format(tbrolsoc!dtvcto12, "mm/yyyy")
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
      Case "sexo1"
         If tbsocio!sexo = "M" Then
            Valor = "Prezado associado"
         ElseIf tbsocio!sexo = "F" Then
            Valor = "Prezada associada"
         End If
   End Select
End Sub

Private Sub fecharol()
   On Error GoTo sai
   tbrol.Close
sai:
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
