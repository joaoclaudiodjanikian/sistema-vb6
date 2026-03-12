VERSION 5.00
Object = "{D2618305-B2BB-11D2-925E-444553540000}#1.5#0"; "ReportX.ocx"
Begin VB.Form frmsoccancel 
   Caption         =   "Relatório de sócios cancelados"
   ClientHeight    =   5715
   ClientLeft      =   240
   ClientTop       =   1545
   ClientWidth     =   6585
   LinkTopic       =   "Form1"
   ScaleHeight     =   10.081
   ScaleMode       =   7  'Centimeter
   ScaleWidth      =   11.615
   WindowState     =   2  'Maximized
   Begin ReportX.ReportSection rptrdpsoccancel 
      Height          =   555
      Left            =   6090
      Top             =   6270
      Visible         =   0   'False
      Width           =   12000
      _ExtentX        =   21167
      _ExtentY        =   979
      Tipo            =   7
   End
   Begin ReportX.ReportSection rptdetsoccancel 
      Height          =   285
      Left            =   6090
      Top             =   5985
      Visible         =   0   'False
      Width           =   12000
      _ExtentX        =   21167
      _ExtentY        =   503
      Begin ReportX.ReportField ReportField1 
         Height          =   240
         Left            =   450
         TabIndex        =   7
         Top             =   15
         Width           =   1050
         _ExtentX        =   1852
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
         Left            =   1740
         TabIndex        =   8
         Top             =   15
         Width           =   7800
         _ExtentX        =   13758
         _ExtentY        =   423
         Campo           =   "nome"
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
      Begin ReportX.ReportField ReportField3 
         Height          =   240
         Left            =   9840
         TabIndex        =   9
         Top             =   15
         Width           =   1545
         _ExtentX        =   2725
         _ExtentY        =   423
         Campo           =   "valor"
         Formato         =   "currency"
         Caption         =   ""
         TipoCampo       =   1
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
      Begin VB.Line Line2 
         X1              =   0
         X2              =   11450
         Y1              =   255
         Y2              =   255
      End
   End
   Begin ReportX.ReportSection rptcabsoccancel 
      Height          =   1935
      Left            =   6105
      Top             =   4065
      Visible         =   0   'False
      Width           =   12000
      _ExtentX        =   21167
      _ExtentY        =   3413
      Tipo            =   2
      Begin VB.Line Line1 
         BorderWidth     =   2
         X1              =   0
         X2              =   11450
         Y1              =   1905
         Y2              =   1905
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total"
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
         Left            =   10545
         TabIndex        =   6
         Top             =   1680
         Width           =   750
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nome"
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
         Left            =   1725
         TabIndex        =   5
         Top             =   1680
         Width           =   600
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Número"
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
         Left            =   495
         TabIndex        =   4
         Top             =   1680
         Width           =   900
      End
      Begin VB.Label lblhora 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         Left            =   9015
         TabIndex        =   3
         Top             =   975
         Width           =   120
      End
      Begin VB.Label lbldata 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         Left            =   435
         TabIndex        =   2
         Top             =   975
         Width           =   120
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "RELATÓRIO DE SÓCIOS CANCELADOS"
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
         Left            =   3240
         TabIndex        =   1
         Top             =   300
         Width           =   4965
      End
   End
   Begin ReportX.ReportMain rptsoccancel 
      Height          =   480
      Left            =   330
      TabIndex        =   0
      Top             =   7275
      Visible         =   0   'False
      Width           =   480
      _ExtentX        =   847
      _ExtentY        =   847
      Pagina          =   9
      Divisao         =   1
      Regua           =   -1  'True
      Escala          =   7
      Titulo          =   ""
      Registrado      =   0   'False
   End
End
Attribute VB_Name = "frmsoccancel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbdeldivida As New ADODB.Recordset
Dim tbdeltitulo As New ADODB.Recordset
Dim tbdelsocios As New ADODB.Recordset
Dim tbdelmenscarn As New ADODB.Recordset
Dim wvalor As Double, wvalor1 As Double, wvalor2 As Double
Dim i As Integer

Private Sub Form_Activate()
   fechadelsocios
   tbdelsocios.Open "select * from pesqdelsocordnome()", BancoSQL
   If Not tbdelsocios.EOF Then
      Set rptsoccancel.Recordset = tbdelsocios
      lbldata = "Data: " + Format(Now, "dd/mm/yyyy")
      lblhora = "Hora: " + Format(Time, "hh:mm:ss")
      rptsoccancel.Ativar
   End If
   Unload Me
End Sub

Private Sub rptsoccancel_FormulaCampo(ByVal Campo As String, Valor As Variant)
   Select Case Campo
      Case "valor"
         wvalor = 0
         wvalor1 = 0
         wvalor2 = 0
         i = 0
         fechadeldivida
         tbdeldivida.Open "select * from pesqdeldivcddtvvaz('" & tbdelsocios!codsoc & "')", BancoSQL
         If Not tbdeldivida.EOF Then
            Do
              If i = 3 Then Exit Do
              wvalor = wvalor + tbdeldivida!Valor
              i = i + 1
              tbdeldivida.MoveNext
            Loop Until tbdeldivida.EOF
         End If
         fechadeltitulo
         tbdeltitulo.Open "select * from pesqdelmenstitcoddtvvaz ('" & tbdelsocios!codsoc & "')", BancoSQL
         i = 0
         If Not tbdeltitulo.EOF Then
            Do
              If i = 3 Then Exit Do
              wvalor1 = wvalor1 + tbdeltitulo!vlparc
              i = i + 1
              tbdeltitulo.MoveNext
            Loop Until tbdeltitulo.EOF
         End If
         fechadelmenscarn
         tbdelmenscarn.Open "select * from pesqdelmenscarncddtvvaz ('" & tbdelsocios!codsoc & "')", BancoSQL
         i = 0
         If Not tbdelmenscarn.EOF Then
            Do
              If i = 3 Then Exit Do
              wvalor2 = wvalor2 + tbdelmenscarn!Vlmensal
              i = i + 1
              tbdelmenscarn.MoveNext
            Loop Until tbdelmenscarn.EOF
         End If
         Valor = wvalor + wvalor1 + wvalor2
   End Select
End Sub

Private Sub fechadelsocios()
   On Error GoTo sai
   tbdelsocios.Close
sai:
End Sub

Private Sub fechadelmenscarn()
   On Error GoTo sai
   tbdelmenscarn.Close
sai:
End Sub

Private Sub fechadeltitulo()
   On Error GoTo sai
   tbdeltitulo.Close
sai:
End Sub

Private Sub fechadeldivida()
   On Error GoTo sai
   tbdeldivida.Close
sai:
End Sub

