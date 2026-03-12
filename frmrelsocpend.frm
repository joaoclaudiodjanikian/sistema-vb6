VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{D2618305-B2BB-11D2-925E-444553540000}#1.5#0"; "ReportX.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmrelsocpend 
   ClientHeight    =   6915
   ClientLeft      =   1425
   ClientTop       =   2340
   ClientWidth     =   9600
   LinkTopic       =   "Form1"
   ScaleHeight     =   12.197
   ScaleMode       =   7  'Centimeter
   ScaleWidth      =   16.933
   Begin MSComDlg.CommonDialog comdial 
      Left            =   1140
      Top             =   4890
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin ReportX.ReportSection rptrdpsocpend 
      Height          =   315
      Left            =   4845
      Top             =   9540
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   556
      Tipo            =   7
      Begin ReportX.ReportField ReportField21 
         Height          =   240
         Left            =   3150
         TabIndex        =   11
         Top             =   15
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   423
         Campo           =   "wtotsoc"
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
      Begin ReportX.ReportField ReportField22 
         Height          =   240
         Left            =   7095
         TabIndex        =   13
         Top             =   15
         Width           =   1425
         _ExtentX        =   2514
         _ExtentY        =   423
         Campo           =   "total"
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
      Begin VB.Label Label8 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Valor total  ===>"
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
         Left            =   4950
         TabIndex        =   12
         Top             =   15
         Width           =   2040
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total de sócios ===>"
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
         Left            =   615
         TabIndex        =   10
         Top             =   15
         Width           =   2400
      End
   End
   Begin ReportX.ReportSection rptcabsocpend 
      Height          =   2025
      Left            =   4845
      Top             =   7245
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   3572
      Tipo            =   2
      Begin VB.Label Label7 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Total"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   10920
         TabIndex        =   9
         Top             =   1755
         Width           =   525
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Qtde"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   10080
         TabIndex        =   8
         Top             =   1755
         Width           =   420
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nome do sócio"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   1215
         TabIndex        =   7
         Top             =   1755
         Width           =   1365
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Código"
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   390
         TabIndex        =   6
         Top             =   1755
         Width           =   630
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
         Left            =   0
         TabIndex        =   4
         Top             =   120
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
         TabIndex        =   3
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
         Left            =   9015
         TabIndex        =   2
         Top             =   960
         Width           =   120
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Relatório de sócios pendentes - Data ref:"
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
         TabIndex        =   1
         Top             =   420
         Width           =   11895
      End
      Begin VB.Line Line1 
         BorderWidth     =   2
         X1              =   0
         X2              =   11900
         Y1              =   1995
         Y2              =   1995
      End
   End
   Begin ReportX.ReportMain rptrespend 
      Height          =   480
      Left            =   240
      TabIndex        =   5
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
   Begin ReportX.ReportSection rptdetsocpend 
      Height          =   285
      Left            =   4845
      Top             =   9255
      Visible         =   0   'False
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   503
      Begin ReportX.ReportField ReportField10 
         Height          =   210
         Left            =   10515
         TabIndex        =   14
         Top             =   30
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   370
         Campo           =   "total1"
         Formato         =   "Standard"
         Caption         =   ""
         TipoCampo       =   1
         Formula         =   -1  'True
         Alignment       =   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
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
         Left            =   10140
         TabIndex        =   15
         Top             =   30
         Width           =   330
         _ExtentX        =   582
         _ExtentY        =   370
         Campo           =   "qtde1"
         Caption         =   ""
         Formula         =   -1  'True
         Alignment       =   2
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField rptmes2 
         Height          =   210
         Left            =   5625
         TabIndex        =   16
         Top             =   30
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   370
         Campo           =   "mes2"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField rptmes1 
         Height          =   210
         Left            =   4695
         TabIndex        =   17
         Top             =   30
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   370
         Campo           =   "mes1"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField ReportField2 
         Height          =   210
         Left            =   1185
         TabIndex        =   18
         Top             =   30
         Width           =   3405
         _ExtentX        =   6006
         _ExtentY        =   370
         Campo           =   "nomesoc1"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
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
         Height          =   210
         Left            =   375
         TabIndex        =   19
         Top             =   30
         Width           =   705
         _ExtentX        =   1244
         _ExtentY        =   370
         Campo           =   "codsoc1"
         Formato         =   "#-####"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField rptmes3 
         Height          =   210
         Left            =   6525
         TabIndex        =   20
         Top             =   30
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   370
         Campo           =   "mes3"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField rptmes4 
         Height          =   210
         Left            =   7425
         TabIndex        =   21
         Top             =   30
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   370
         Campo           =   "mes4"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField rptmes5 
         Height          =   210
         Left            =   8325
         TabIndex        =   22
         Top             =   30
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   370
         Campo           =   "mes5"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
      Begin ReportX.ReportField rptmes6 
         Height          =   210
         Left            =   9225
         TabIndex        =   23
         Top             =   30
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   370
         Campo           =   "mes6"
         Caption         =   ""
         Formula         =   -1  'True
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   -2147483630
      End
   End
   Begin MSMask.MaskEdBox mskdtref 
      Height          =   300
      Left            =   3900
      TabIndex        =   0
      Top             =   3285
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
      Left            =   3900
      TabIndex        =   24
      Top             =   3075
      Width           =   1410
   End
   Begin VB.Image Image1 
      Height          =   6900
      Left            =   0
      Picture         =   "frmrelsocpend.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   9600
   End
End
Attribute VB_Name = "frmrelsocpend"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbmenscarn As New ADODB.Recordset
Dim tbmenstit As New ADODB.Recordset
Dim tbdivida As New ADODB.Recordset
Dim tbsocio As New ADODB.Recordset
Dim tbmensal As New ADODB.Recordset
Dim tbrolsoc As New ADODB.Recordset
Dim tbrolsoc1 As New ADODB.Recordset
Dim tbrol As New ADODB.Recordset
Dim wcodsoc, wtotal, wqt, wtotsoc, wtotger, wqtger, wtotqt, wqttot As Double
Dim wval1, wval2, wval3, wval4, wval5, wval6
Dim wval7, wval8, wval9, wval10, wval11, wval12
Dim wqtcod, wmes, j, K As Integer
Dim wnome1, mudou As String * 1
Private Sub mskdtref_KeyDown(KeyCode As Integer, Shift As Integer)
   Dim pgi, pgf, nrocp, i
   If KeyCode = vbKeyReturn And IsDate(mskdtref) Then
      mskdtref = Format(mskdtref, "dd/mm/yyyy")
      BancoSQL.Execute "create table rolsoc" + Trim(wnome) _
                  & " (codsoc numeric, dtvcto1 date, valor1 numeric, dtvcto2 date, valor2 numeric, dtvcto3 date, valor3 numeric, dtvcto4 date, valor4 numeric, dtvcto5 date, valor5 numeric, dtvcto6 date, valor6 numeric, tipo1 character(1), tipo2 character(1), tipo3 character(1), tipo4 character(1), tipo5 character(1), tipo6 character(1), qtmes numeric)"
      BancoSQL.Execute "create table rol" + Trim(wnome) _
                  & " (codsoc numeric, dtvcto date, valor numeric, tipo character(1))"
      fechamenscarn
      tbmenscarn.Open "select * from pesqmenscarndtvcto ('" & Format(mskdtref, "yyyy/mm/dd") & "')", BancoSQL
      fechadivida
      tbdivida.Open "select * from pesqdivdtvcto ('" & Format(mskdtref, "yyyy/mm/dd") & "')", BancoSQL
      fechamenstit
      tbmenstit.Open "select * from pesqmenstitdtvcto ('" & Format(mskdtref, "yyyy/mm/dd") & "')", BancoSQL
      fecharol
      tbrol.Open "select * from rol" + Trim(wnome), BancoSQL
      If Not tbmenscarn.EOF Then
         Do
            BancoSQL.Execute "insert into rol" + Trim(wnome) _
                     & " (codsoc, dtvcto, valor, tipo) values ('" & tbmenscarn!codsoc & "', '" & Format(tbmenscarn!dtvcto, "yyyy/mm/dd") & "', " _
                     & "'" & Replace(tbmenscarn!Vlmensal, ",", ".") & "', 'C')"
            tbmenscarn.MoveNext
         Loop Until tbmenscarn.EOF
      End If
      If Not tbmenstit.EOF Then
         Do
            BancoSQL.Execute "insert into rol" + Trim(wnome) _
                     & " (codsoc, dtvcto, valor, tipo) values ('" & tbmenstit!codsoc & "', '" & Format(tbmenstit!dtvenc, "yyyy/mm/dd") & "', " _
                     & "'" & Replace(tbmenstit!Vlparc, ",", ".") & "', 'T')"
            tbmenstit.MoveNext
         Loop Until tbmenstit.EOF
      End If
      If Not tbdivida.EOF Then
         Do
            BancoSQL.Execute "insert into rol" + Trim(wnome) _
                     & " (codsoc, dtvcto, valor, tipo) values ('" & tbdivida!codsoc & "', '" & Format(tbdivida!dtvcto, "yyyy/mm/dd") & "', " _
                     & "'" & Replace(tbdivida!Valor, ",", ".") & "', 'D')"
            tbdivida.MoveNext
         Loop Until tbdivida.EOF
      End If
      fecharol
      tbrol.Open "select * from rol" + Trim(wnome) _
               & " order by codsoc, dtvcto", BancoSQL
      If Not tbrol.EOF Then
         Do
            fecharolsoc
            tbrolsoc.Open "select * " _
                     & "from rolsoc" + Trim(wnome) _
                     & " where codsoc = " & tbrol!codsoc & "", BancoSQL
            If tbrolsoc.EOF Then
               j = 1
               BancoSQL.Execute "insert into rolsoc" + Trim(wnome) _
                              & "(codsoc, dtvcto1, tipo1, valor1, qtmes) values ('" & tbrol!codsoc & "', " _
                              & "'" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', '" & tbrol!Tipo & "', '" & Replace(tbrol!Valor, ",", ".") & "', '" & j & "')"
            Else
               j = j + 1
               With tbrolsoc
                  If !dtvcto6 = "11/11/1111" Or IsNull(!dtvcto6) Then
                     If !dtvcto2 = "11/11/1111" Or IsNull(!dtvcto2) Then
                        BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                 & " set dtvcto2 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                 & "tipo2 = '" & tbrol!Tipo & "', " _
                                 & "valor2 = '" & Replace(tbrol!Valor, ",", ".") & "', qtmes = '" & j & "' " _
                                 & "where codsoc = " & tbrol!codsoc & ""
                     ElseIf !dtvcto3 = "11/11/1111" Or IsNull(!dtvcto3) Then
                        BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                 & " set dtvcto3 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                 & "tipo3 = '" & tbrol!Tipo & "', " _
                                 & "valor3 = '" & Replace(tbrol!Valor, ",", ".") & "', qtmes = '" & j & "' " _
                                 & "where codsoc = " & tbrol!codsoc & ""
                     ElseIf !dtvcto4 = "11/11/1111" Or IsNull(!dtvcto4) Then
                        BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                 & " set dtvcto4 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                 & "tipo4 = '" & tbrol!Tipo & "', " _
                                 & "valor4 = '" & Replace(tbrol!Valor, ",", ".") & "', qtmes = '" & j & "' " _
                                 & "where codsoc = " & tbrol!codsoc & ""
                     ElseIf !dtvcto5 = "11/11/1111" Or IsNull(!dtvcto5) Then
                        BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                 & " set dtvcto5 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                 & "tipo5 = '" & tbrol!Tipo & "', " _
                                 & "valor5 = '" & Replace(tbrol!Valor, ",", ".") & "', qtmes = '" & j & "' " _
                                 & "where codsoc = " & tbrol!codsoc & ""
                     ElseIf !dtvcto6 = "11/11/1111" Or IsNull(!dtvcto6) Then
                        BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                 & " set dtvcto6 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                 & "tipo6 = '" & tbrol!Tipo & "', " _
                                 & "valor6 = '" & Replace(tbrol!Valor, ",", ".") & "', qtmes = '" & j & "' " _
                                 & "where codsoc = " & tbrol!codsoc & ""
                     End If
                  Else
                     j = j + 1
                     tbrolsoc.MoveNext
                     If tbrolsoc.EOF Then
                        BancoSQL.Execute "insert into rolsoc" + Trim(wnome) _
                                       & " (codsoc, dtvcto1, tipo1, valor1, qtmes) values ('" & tbrol!codsoc & "', " _
                                       & "'" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', '" & tbrol!Tipo & "', '" & Replace(tbrol!Valor, ",", ".") & "', '" & j & "')"
                     Else
                        With tbrolsoc
                           If !dtvcto6 = "11/11/1111" Or IsNull(!dtvcto6) Then
                              If !dtvcto2 = "11/11/1111" Or IsNull(!dtvcto2) Then
                                 BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                          & " set dtvcto2 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                          & "tipo2 = '" & tbrol!Tipo & "', " _
                                          & "valor2 = '" & Replace(tbrol!Valor, ",", ".") & "', qtmes = '" & j & "' " _
                                          & "where codsoc = " & tbrol!codsoc & ""
                              ElseIf !dtvcto3 = "11/11/1111" Or IsNull(!dtvcto3) Then
                                 BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                          & " set dtvcto3 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                          & "tipo3 = '" & tbrol!Tipo & "', " _
                                          & "valor3 = '" & Replace(tbrol!Valor, ",", ".") & "', qtmes = '" & j & "' " _
                                          & "where codsoc = " & tbrol!codsoc & ""
                              ElseIf !dtvcto4 = "11/11/1111" Or IsNull(!dtvcto4) Then
                                 BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                          & " set dtvcto4 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                          & "tipo4 = '" & tbrol!Tipo & "', " _
                                          & "valor4 = '" & Replace(tbrol!Valor, ",", ".") & "', qtmes = '" & j & "' " _
                                          & "where codsoc = " & tbrol!codsoc & ""
                              ElseIf !dtvcto5 = "11/11/1111" Or IsNull(!dtvcto5) Then
                                 BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                          & " set dtvcto5 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                          & "tipo5 = '" & tbrol!Tipo & "', " _
                                          & "valor5 = '" & Replace(tbrol!Valor, ",", ".") & "', qtmes = '" & j & "' " _
                                          & "where codsoc = " & tbrol!codsoc & ""
                              ElseIf !dtvcto6 = "11/11/1111" Or IsNull(!dtvcto6) Then
                                 BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                          & " set dtvcto6 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                          & "tipo6 = '" & tbrol!Tipo & "', " _
                                          & "valor6 = '" & Replace(tbrol!Valor, ",", ".") & "', qtmes = '" & j & "' " _
                                          & "where codsoc = " & tbrol!codsoc & ""
                              End If
                           End If
                        End With
                     End If
                  End If
               End With
            End If
            tbrol.MoveNext
         Loop Until tbrol.EOF
      End If
      fecharolsoc
      tbrolsoc.Open "select * from rolsoc" + Trim(wnome) + " order by qtmes desc, codsoc", BancoSQL
      If Not tbrolsoc.EOF Then
         If MsgBox("Imprime com os totais das quantidades", vbQuestion + vbYesNo, "Impressão") = vbNo Then
            Set rptrespend.Recordset = tbrolsoc
            lbldata = "Data: " + Format(Now, "dd/mm/yyyy")
            lblhora = "Hora: " + Format(Time, "hh:mm:ss")
            Label2 = Label2 + Format(mskdtref, "mm/yyyy")
            wcodsoc = 0
            wtotsoc = 0
            wtotal = 0
            wtotger = 0
            rptrespend.Ativar
            Unload Me
            fecharolsoc
            fecharolsoc1
            fecharol
            BancoSQL.Execute "drop table rolsoc" + Trim(wnome)
            BancoSQL.Execute "drop table rol" + Trim(wnome)
         Else
'            comdial.CancelError = True
'            On Error GoTo trataerro
'            comdial.ShowPrinter
'            pgi = comdial.FromPage
'            pgf = comdial.ToPage
'            nrocp = comdial.Copies
            j = 0
            wqt = 0
            wqttot = tbrolsoc!qtmes
            wval1 = Empty
            wval2 = Empty
            wval3 = Empty
            wval4 = Empty
            wval5 = Empty
            wval6 = Empty
            wval7 = Empty
            wval8 = Empty
            wval9 = Empty
            wval10 = Empty
            wval11 = Empty
            wval12 = Empty
            wtotal = 0
            wtotger = 0
            wtotsoc = 0
            For i = 1 To 1
               tbrolsoc.MoveFirst
               'Open "lpt1:" For Output As #1
               'Print #1, Chr(27) + "C" + Chr(66)
               Printer.FontName = "Courier New"
               Printer.FontSize = 7
               Printer.FontBold = True
               wcodsoc = tbrolsoc!codsoc
               fechasocio
               tbsocio.Open "select * from pesqsoccod ('" & wcodsoc & "')", BancoSQL
               If Not tbsocio.EOF Then
                  vtexconv = "": removeacentos (tbsocio!nome)
               Else
                  vtexconv = "socio sem registro"
               End If
               wnome1 = vtexconv
               imprap
               tbrolsoc.MoveNext
               If Not tbrolsoc.EOF Then
                  Do
                     If j = 0 Or j >= 85 Then
                        If j >= 85 Then
'                           Print #1, Chr(12)
                           Printer.NewPage
                           j = 0
                        End If
                        cabecalho
                     End If
                     If wcodsoc <> tbrolsoc!codsoc Then
                        If wnome1 <> "socio sem registro" Then
                           If wval7 = Empty Then
'                              Print #1, Chr(27) + Chr(15) + Format(wcodsoc, "#-####") + " " + wnome1; Tab(50); IIf(wval1 <> Empty, wval1, "       ") + " " + _
                              IIf(wval2 <> Empty, wval2, "       ") + " " + IIf(wval3 <> Empty, wval3, "       ") + " " + IIf(wval4 <> Empty, wval4, "       ") + " " + _
                              IIf(wval5 <> Empty, wval5, "       ") + " " + IIf(wval6 <> Empty, wval6, "       "); Tab(118); Format(wqt, "##"); Tab(124); Format(Format(wtotal, "#,##0.00"), "@@@@@@@@") + Chr(18)
                              Printer.Print Format(wcodsoc, "#-####") + " " + wnome1; Tab(50); IIf(wval1 <> Empty, wval1, "       ") + " " + _
                              IIf(wval2 <> Empty, wval2, "       ") + " " + IIf(wval3 <> Empty, wval3, "       ") + " " + IIf(wval4 <> Empty, wval4, "       ") + " " + _
                              IIf(wval5 <> Empty, wval5, "       ") + " " + IIf(wval6 <> Empty, wval6, "       "); Tab(118); Format(wqt, "##"); Tab(124); Format(Format(wtotal, "#,##0.00"), "@@@@@@@@")
                           Else
'                              Print #1, Chr(27) + Chr(15) + Format(wcodsoc, "#-####") + " " + wnome1; Tab(50); IIf(wval1 <> Empty, wval1, "       ") + " " + _
                              IIf(wval2 <> Empty, wval2, "       ") + " " + IIf(wval3 <> Empty, wval3, "       ") + " " + IIf(wval4 <> Empty, wval4, "       ") + " " + _
                              IIf(wval5 <> Empty, wval5, "       ") + " " + IIf(wval6 <> Empty, wval6, "       ") + Chr(18)
'                              Print #1, Chr(27) + Chr(15); Tab(50); IIf(wval7 <> Empty, wval7, "       ") + " " + _
                              IIf(wval8 <> Empty, wval8, "       ") + " " + IIf(wval9 <> Empty, wval9, "       ") + " " + IIf(wval10 <> Empty, wval10, "       ") + " " + _
                              IIf(wval11 <> Empty, wval11, "       ") + " " + IIf(wval12 <> Empty, wval12, "       "); Tab(118); Format(wqt, "##"); Tab(124); Format(Format(wtotal, "#,##0.00"), "@@@@@@@@") + Chr(18)
                              Printer.Print Format(wcodsoc, "#-####") + " " + wnome1; Tab(50); IIf(wval1 <> Empty, wval1, "       ") + " " + _
                              IIf(wval2 <> Empty, wval2, "       ") + " " + IIf(wval3 <> Empty, wval3, "       ") + " " + IIf(wval4 <> Empty, wval4, "       ") + " " + _
                              IIf(wval5 <> Empty, wval5, "       ") + " " + IIf(wval6 <> Empty, wval6, "       ")
                              Printer.Print Tab(50); IIf(wval7 <> Empty, wval7, "       ") + " " + _
                              IIf(wval8 <> Empty, wval8, "       ") + " " + IIf(wval9 <> Empty, wval9, "       ") + " " + IIf(wval10 <> Empty, wval10, "       ") + " " + _
                              IIf(wval11 <> Empty, wval11, "       ") + " " + IIf(wval12 <> Empty, wval12, "       "); Tab(118); Format(wqt, "##"); Tab(124); Format(Format(wtotal, "#,##0.00"), "@@@@@@@@")
                           End If
                           wtotqt = wtotqt + wtotal
                        Else
                           If wval7 = Empty Then
'                              Print #1, Chr(27) + Chr(15); Tab(50); IIf(wval1 <> Empty, wval1, "       ") + " " + _
                              IIf(wval2 <> Empty, wval2, "       ") + " " + IIf(wval3 <> Empty, wval3, "       ") + " " + IIf(wval4 <> Empty, wval4, "       ") + " " + _
                              IIf(wval5 <> Empty, wval5, "       ") + " " + IIf(wval6 <> Empty, wval6, "       "); Tab(118); Format(wqt, "##"); Tab(124); Format(Format(wtotal, "#,##0.00"), "@@@@@@@@") + Chr(18)
                              Printer.Print Tab(50); IIf(wval1 <> Empty, wval1, "       ") + " " + _
                              IIf(wval2 <> Empty, wval2, "       ") + " " + IIf(wval3 <> Empty, wval3, "       ") + " " + IIf(wval4 <> Empty, wval4, "       ") + " " + _
                              IIf(wval5 <> Empty, wval5, "       ") + " " + IIf(wval6 <> Empty, wval6, "       "); Tab(118); Format(wqt, "##"); Tab(124); Format(Format(wtotal, "#,##0.00"), "@@@@@@@@")
                           Else
'                              Print #1, Chr(27) + Chr(15); Tab(50); IIf(wval1 <> Empty, wval1, "       ") + " " + _
                              IIf(wval2 <> Empty, wval2, "       ") + " " + IIf(wval3 <> Empty, wval3, "       ") + " " + IIf(wval4 <> Empty, wval4, "       ") + " " + _
                              IIf(wval5 <> Empty, wval5, "       ") + " " + IIf(wval6 <> Empty, wval6, "       "); Tab(118); Format(wqt, "##"); Tab(124); Format(Format(wtotal, "#,##0.00"), "@@@@@@@@") + Chr(18)
'                              Print #1, Chr(27) + Chr(15); Tab(50); IIf(wval7 <> Empty, wval7, "       ") + " " + _
                              IIf(wval8 <> Empty, wval8, "       ") + " " + IIf(wval9 <> Empty, wval9, "       ") + " " + IIf(wval10 <> Empty, wval10, "       ") + " " + _
                              IIf(wval11 <> Empty, wval11, "       ") + " " + IIf(wval12 <> Empty, wval12, "       "); Tab(118); Format(wqt, "##"); Tab(124); Format(Format(wtotal, "#,##0.00"), "@@@@@@@@") + Chr(18)
                              Printer.Print Tab(50); IIf(wval1 <> Empty, wval1, "       ") + " " + _
                              IIf(wval2 <> Empty, wval2, "       ") + " " + IIf(wval3 <> Empty, wval3, "       ") + " " + IIf(wval4 <> Empty, wval4, "       ") + " " + _
                              IIf(wval5 <> Empty, wval5, "       ") + " " + IIf(wval6 <> Empty, wval6, "       "); Tab(118); Format(wqt, "##"); Tab(124); Format(Format(wtotal, "#,##0.00"), "@@@@@@@@")
                              Printer.Print Tab(50); IIf(wval7 <> Empty, wval7, "       ") + " " + _
                              IIf(wval8 <> Empty, wval8, "       ") + " " + IIf(wval9 <> Empty, wval9, "       ") + " " + IIf(wval10 <> Empty, wval10, "       ") + " " + _
                              IIf(wval11 <> Empty, wval11, "       ") + " " + IIf(wval12 <> Empty, wval12, "       "); Tab(118); Format(wqt, "##"); Tab(124); Format(Format(wtotal, "#,##0.00"), "@@@@@@@@")
                           End If
                           wtotqt = wtotqt + wtotal
                        End If
                        wcodsoc = tbrolsoc!codsoc
                        fechasocio
                        tbsocio.Open "select * from pesqsoccod ('" & wcodsoc & "')", BancoSQL
                        If Not tbsocio.EOF Then
                           vtexconv = "": removeacentos (tbsocio!nome)
                        Else
                           vtexconv = "socio sem registro"
                        End If
                        wnome1 = vtexconv
                        wtotger = wtotger + wtotal
                        wtotsoc = wtotsoc + 1
                        wtotal = 0
                        wval1 = Empty
                        wval2 = Empty
                        wval3 = Empty
                        wval4 = Empty
                        wval5 = Empty
                        wval6 = Empty
                        wval7 = Empty
                        wval8 = Empty
                        wval9 = Empty
                        wval10 = Empty
                        wval11 = Empty
                        wval12 = Empty
                        wqt = 0
                        imprap
                        If wqttot <> tbrolsoc!qtmes Then
                           Printer.Print Tab(124); "========"
                           Printer.Print Tab(124); Format(Format(wtotqt, "#,##0.00"), "@@@@@@@@")
                           Printer.Print
                           wqttot = tbrolsoc!qtmes
                           wtotqt = 0
                        End If
                     Else
                        wval7 = Empty
                        wval8 = Empty
                        wval9 = Empty
                        wval10 = Empty
                        wval11 = Empty
                        wval12 = Empty
                        fechasocio
                        tbsocio.Open "select * from pesqsoccod ('" & wcodsoc & "')", BancoSQL
                        imprap1
                        If wqttot <> tbrolsoc!qtmes Then
                           Printer.Print Tab(124); "========"
                           Printer.Print Tab(124); Format(Format(wtotqt, "#,##0.00"), "@@@@@@@@")
                           Printer.Print
                           wqttot = tbrolsoc!qtmes
                           wtotqt = 0
                        End If
                     End If
                     j = j + 1
                     tbrolsoc.MoveNext
                  Loop Until tbrolsoc.EOF
                  wtotger = wtotger + wtotal
                  wtotsoc = wtotsoc + 1
                  If wnome1 <> "socio sem registro" Then
                     If wval7 = Empty Then
'                        Print #1, Chr(27) + Chr(15) + Format(wcodsoc, "#-####") + " " + wnome1; Tab(50); IIf(wval1 <> Empty, wval1, "       ") + " " + _
                        IIf(wval2 <> Empty, wval2, "       ") + " " + IIf(wval3 <> Empty, wval3, "       ") + " " + IIf(wval4 <> Empty, wval4, "       ") + " " + _
                        IIf(wval5 <> Empty, wval5, "       ") + " " + IIf(wval6 <> Empty, wval6, "       "); Tab(118); Format(wqt, "##"); Tab(124); Format(Format(wtotal, "#,##0.00"), "@@@@@@@@") + Chr(18)
                        Printer.Print Format(wcodsoc, "#-####") + " " + wnome1; Tab(50); IIf(wval1 <> Empty, wval1, "       ") + " " + _
                        IIf(wval2 <> Empty, wval2, "       ") + " " + IIf(wval3 <> Empty, wval3, "       ") + " " + IIf(wval4 <> Empty, wval4, "       ") + " " + _
                        IIf(wval5 <> Empty, wval5, "       ") + " " + IIf(wval6 <> Empty, wval6, "       "); Tab(118); Format(wqt, "##"); Tab(124); Format(Format(wtotal, "#,##0.00"), "@@@@@@@@")
                     Else
'                        Print #1, Chr(27) + Chr(15) + Format(wcodsoc, "#-####") + " " + wnome1; Tab(50); IIf(wval1 <> Empty, wval1, "       ") + " " + _
                        IIf(wval2 <> Empty, wval2, "       ") + " " + IIf(wval3 <> Empty, wval3, "       ") + " " + IIf(wval4 <> Empty, wval4, "       ") + " " + _
                        IIf(wval5 <> Empty, wval5, "       ") + " " + IIf(wval6 <> Empty, wval6, "       ") + Chr(18)
'                        Print #1, Chr(27) + Chr(15); Tab(50); IIf(wval7 <> Empty, wval7, "       ") + " " + _
                        IIf(wval8 <> Empty, wval8, "       ") + " " + IIf(wval9 <> Empty, wval9, "       ") + " " + IIf(wval10 <> Empty, wval10, "       ") + " " + _
                        IIf(wval11 <> Empty, wval11, "       ") + " " + IIf(wval12 <> Empty, wval12, "       "); Tab(118); Format(wqt, "##"); Tab(124); Format(Format(wtotal, "#,##0.00"), "@@@@@@@@") + Chr(18)
                        Printer.Print Format(wcodsoc, "#-####") + " " + wnome1; Tab(50); IIf(wval1 <> Empty, wval1, "       ") + " " + _
                        IIf(wval2 <> Empty, wval2, "       ") + " " + IIf(wval3 <> Empty, wval3, "       ") + " " + IIf(wval4 <> Empty, wval4, "       ") + " " + _
                        IIf(wval5 <> Empty, wval5, "       ") + " " + IIf(wval6 <> Empty, wval6, "       ")
                        Printer.Print Tab(50); IIf(wval7 <> Empty, wval7, "       ") + " " + _
                        IIf(wval8 <> Empty, wval8, "       ") + " " + IIf(wval9 <> Empty, wval9, "       ") + " " + IIf(wval10 <> Empty, wval10, "       ") + " " + _
                        IIf(wval11 <> Empty, wval11, "       ") + " " + IIf(wval12 <> Empty, wval12, "       "); Tab(118); Format(wqt, "##"); Tab(124); Format(Format(wtotal, "#,##0.00"), "@@@@@@@@")
                     End If
                     wtotqt = wtotqt + wtotal
                  Else
                     If wval7 = Empty Then
'                        Print #1, Chr(27) + Chr(15); Tab(50); IIf(wval1 <> Empty, wval1, "       ") + " " + _
                        IIf(wval2 <> Empty, wval2, "       ") + " " + IIf(wval3 <> Empty, wval3, "       ") + " " + IIf(wval4 <> Empty, wval4, "       ") + " " + _
                        IIf(wval5 <> Empty, wval5, "       ") + " " + IIf(wval6 <> Empty, wval6, "       "); Tab(118); Format(wqt, "##"); Tab(124); Format(Format(wtotal, "#,##0.00"), "@@@@@@@@") + Chr(18)
                        Printer.Print Tab(50); IIf(wval1 <> Empty, wval1, "       ") + " " + _
                        IIf(wval2 <> Empty, wval2, "       ") + " " + IIf(wval3 <> Empty, wval3, "       ") + " " + IIf(wval4 <> Empty, wval4, "       ") + " " + _
                        IIf(wval5 <> Empty, wval5, "       ") + " " + IIf(wval6 <> Empty, wval6, "       "); Tab(118); Format(wqt, "##"); Tab(124); Format(Format(wtotal, "#,##0.00"), "@@@@@@@@")
                     Else
'                        Print #1, Chr(27) + Chr(15); Tab(50); IIf(wval1 <> Empty, wval1, "       ") + " " + _
                        IIf(wval2 <> Empty, wval2, "       ") + " " + IIf(wval3 <> Empty, wval3, "       ") + " " + IIf(wval4 <> Empty, wval4, "       ") + " " + _
                        IIf(wval5 <> Empty, wval5, "       ") + " " + IIf(wval6 <> Empty, wval6, "       "); Tab(118); Format(wqt, "##"); Tab(124); Format(Format(wtotal, "#,##0.00"), "@@@@@@@@") + Chr(18)
'                        Print #1, Chr(27) + Chr(15); Tab(50); IIf(wval7 <> Empty, wval7, "       ") + " " + _
                        IIf(wval8 <> Empty, wval8, "       ") + " " + IIf(wval9 <> Empty, wval9, "       ") + " " + IIf(wval10 <> Empty, wval10, "       ") + " " + _
                        IIf(wval11 <> Empty, wval11, "       ") + " " + IIf(wval12 <> Empty, wval12, "       "); Tab(118); Format(wqt, "##"); Tab(124); Format(Format(wtotal, "#,##0.00"), "@@@@@@@@") + Chr(18)
                        Printer.Print Tab(50); IIf(wval1 <> Empty, wval1, "       ") + " " + _
                        IIf(wval2 <> Empty, wval2, "       ") + " " + IIf(wval3 <> Empty, wval3, "       ") + " " + IIf(wval4 <> Empty, wval4, "       ") + " " + _
                        IIf(wval5 <> Empty, wval5, "       ") + " " + IIf(wval6 <> Empty, wval6, "       "); Tab(118); Format(wqt, "##"); Tab(124); Format(Format(wtotal, "#,##0.00"), "@@@@@@@@")
                        Printer.Print Tab(50); IIf(wval7 <> Empty, wval7, "       ") + " " + _
                        IIf(wval8 <> Empty, wval8, "       ") + " " + IIf(wval9 <> Empty, wval9, "       ") + " " + IIf(wval10 <> Empty, wval10, "       ") + " " + _
                        IIf(wval11 <> Empty, wval11, "       ") + " " + IIf(wval12 <> Empty, wval12, "       "); Tab(118); Format(wqt, "##"); Tab(124); Format(Format(wtotal, "#,##0.00"), "@@@@@@@@")
                     End If
                     wtotqt = wtotqt + wtotal
                  End If
               End If
               If j >= 85 Then
'                  Print #1, Chr(12)
                  Printer.NewPage
                  j = 0
                  cabecalho
               End If
               Printer.Print Tab(124); "========"
               Printer.Print Tab(124); Format(Format(wtotqt, "#,##0.00"), "@@@@@@@@")
               wtotqt = 0
               For K = 1 To 2
'                  Print #1,
                  Printer.Print
                  j = j + 1
                  If j >= 85 Then
                     'Print #1, Chr(12)
                     Printer.NewPage
                     j = 0
                     cabecalho
                  End If
               Next
               'Print #1, "Total de socios ==>> " + Format(wtotsoc, "####") + "    Valor total ==>> " + Format(wtotger, "###,##0.00")
               Printer.Print "Total de socios ==>> " + Format(wtotsoc, "####") + "    Valor total ==>> " + Format(wtotger, "###,##0.00")
               j = j + 1
               If j >= 85 Then
                  'Print #1, Chr(12)
                  Printer.NewPage
                  j = 0
                  cabecalho
               End If
               'Print #1, "------------------------------------------------------------------------------"
               Printer.Print "------------------------------------------------------------------------------"
               'Close #1
               Printer.EndDoc
            Next
            fecharolsoc
            fecharol
            BancoSQL.Execute "drop table rolsoc" + Trim(wnome)
            BancoSQL.Execute "drop table rol" + Trim(wnome)
         End If
      End If
trataerro:
   ElseIf KeyCode = vbKeyF1 Then
      mskdtref = Format(mskdtref, "dd/mm/yyyy")
      BancoSQL.Execute "create table rolsoc" + Trim(wnome) _
                  & " (codsoc numeric, dtvcto1 date, valor1 numeric, dtvcto2 date, valor2 numeric, dtvcto3 date, valor3 numeric, dtvcto4 date, valor4 numeric, dtvcto5 date, valor5 numeric, dtvcto6 date, valor6 numeric, tipo1 character(1), tipo2 character(1), tipo3 character(1), tipo4 character(1), tipo5 character(1), tipo6 character(1), qtmes numeric)"
      BancoSQL.Execute "create table rol" + Trim(wnome) _
                  & " (codsoc numeric, dtvcto date, valor numeric, tipo character(1))"
      fechamenscarn
      tbmenscarn.Open "select * from pesqmenscarndtvigual ('" & Format(mskdtref, "yyyy/mm/dd") & "')", BancoSQL
      fechadivida
      tbdivida.Open "select * from pesqdivdtvctoigual ('" & Format(mskdtref, "yyyy/mm/dd") & "')", BancoSQL
      fechamenstit
      tbmenstit.Open "select * from pesqmenstitdtvigual ('" & Format(mskdtref, "yyyy/mm/dd") & "')", BancoSQL
      fecharol
      tbrol.Open "select * from rol" + Trim(wnome), BancoSQL
      If Not tbmenscarn.EOF Then
         Do
            BancoSQL.Execute "insert into rol" + Trim(wnome) _
            & " (codsoc, dtvcto, valor, tipo) values ('" & tbmenscarn!codsoc & "', " _
            & "'" & Format(tbmenscarn!dtvcto, "yyyy/mm/dd") & "', '" & Replace(CDbl(tbmenscarn!Vlmensal), ",", ".") & "', 'C')"
            tbmenscarn.MoveNext
         Loop Until tbmenscarn.EOF
      End If
      If Not tbdivida.EOF Then
         Do
            BancoSQL.Execute "insert into rol" + Trim(wnome) _
            & " (codsoc, dtvcto, valor, tipo) values ('" & tbdivida!codsoc & "', " _
            & "'" & Format(tbdivida!dtvcto, "yyyy/mm/dd") & "',  '" & Replace(CDbl(tbdivida!Valor), ",", ".") & "', 'C')"
            tbdivida.MoveNext
         Loop Until tbdivida.EOF
      End If
      If Not tbmenstit.EOF Then
         Do
            BancoSQL.Execute "insert into rol" + Trim(wnome) _
            & " (codsoc, dtvcto, valor, tipo) values ('" & tbmenstit!codsoc & "', " _
            & "'" & Format(tbmenstit!dtvenc, "yyyy/mm/dd") & "', '" & Replace(CDbl(tbmenstit!Vlparc), ",", ".") & "', 'T')"
            tbmenstit.MoveNext
         Loop Until tbmenstit.EOF
      End If
      fecharol
      tbrol.Open "select * from rol" + Trim(wnome) _
               & " order by codsoc, dtvcto", BancoSQL
      If Not tbrol.EOF Then
         Do
            fecharolsoc
            tbrolsoc.Open "select * " _
                     & "from rolsoc" + Trim(wnome) _
                     & " where codsoc = " & tbrol!codsoc & "", BancoSQL
            If tbrolsoc.EOF Then
               j = 1
               BancoSQL.Execute "insert into rolsoc" + Trim(wnome) _
                              & "(codsoc, dtvcto1, valor1, tipo1, qtmes) values ('" & tbrol!codsoc & "', " _
                              & "'" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', '" & Replace(tbrol!Valor, ",", ".") & "', '" & tbrol!Tipo & "', '" & j & "')"
            Else
               j = j + 1
               With tbrolsoc
                  If IsNull(!dtvcto6) Then
                     If IsNull(!dtvcto2) Then
                        BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                 & " set dtvcto2 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                 & "valor2 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                                 & "tipo2 = '" & tbrol!Tipo & "', qtmes = '" & j & "' " _
                                 & "where codsoc = " & tbrol!codsoc & ""
                     ElseIf IsNull(!dtvcto3) Then
                        BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                 & " set dtvcto3 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                 & "valor3 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                                 & "tipo3 = '" & tbrol!Tipo & "', qtmes = '" & j & "' " _
                                 & "where codsoc = " & tbrol!codsoc & ""
                     ElseIf IsNull(!dtvcto4) Then
                        BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                 & " set dtvcto4 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                 & "valor4 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                                 & "tipo4 = '" & tbrol!Tipo & "', qtmes = '" & j & "' " _
                                 & "where codsoc = " & tbrol!codsoc & ""
                     ElseIf IsNull(!dtvcto5) Then
                        BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                 & " set dtvcto5 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                 & "valor5 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                                 & "tipo5 = '" & tbrol!Tipo & "', qtmes = '" & j & "' " _
                                 & "where codsoc = " & tbrol!codsoc & ""
                     ElseIf IsNull(!dtvcto6) Then
                        BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                 & " set dtvcto6 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                 & "valor6 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                                 & "tipo6 = '" & tbrol!Tipo & "', qtmes = '" & j & "' " _
                                 & "where codsoc = " & tbrol!codsoc & ""
                     End If
                  Else
                     tbrolsoc.MoveNext
                     If tbrolsoc.EOF Then
                        BancoSQL.Execute "insert into rolsoc" + Trim(wnome) _
                                       & "(codsoc, dtvcto1, valor1, tipo1, qtmes) values ('" & tbrol!codsoc & "', " _
                                       & "'" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', '" & Replace(tbrol!Valor, ",", ".") & "', '" & tbrol!Tipo & "', '" & j & "')"
                     Else
                        With tbrolsoc
                           If IsNull(!dtvcto6) Then
                              If IsNull(!dtvcto2) Then
                                 BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                          & " set dtvcto2 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                          & "valor2 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                                          & "tipo2 = '" & tbrol!Tipo & "', qtmes = '" & j & "' " _
                                          & "where codsoc = " & tbrol!codsoc & ""
                              ElseIf IsNull(!dtvcto3) Then
                                 BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                          & " set dtvcto3 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                          & "valor3 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                                          & "tipo3 = '" & tbrol!Tipo & "', qtmes = '" & j & "' " _
                                          & "where codsoc = " & tbrol!codsoc & ""
                              ElseIf IsNull(!dtvcto4) Then
                                 BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                          & " set dtvcto4 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                          & "valor4 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                                          & "tipo4 = '" & tbrol!Tipo & "', qtmes = '" & j & "' " _
                                          & "where codsoc = " & tbrol!codsoc & ""
                              ElseIf IsNull(!dtvcto5) Then
                                 BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                          & " set dtvcto5 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                          & "valor5 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                                          & "tipo5 = '" & tbrol!Tipo & "', qtmes = '" & j & "' " _
                                          & "where codsoc = " & tbrol!codsoc & ""
                              ElseIf IsNull(!dtvcto6) Then
                                 BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                          & " set dtvcto6 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                          & "valor6 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                                          & "tipo6 = '" & tbrol!Tipo & "', qtmes = '" & j & "' " _
                                          & "where codsoc = " & tbrol!codsoc & ""
                              End If
                           End If
                        End With
                     End If
                  End If
               End With
            End If
            tbrol.MoveNext
         Loop Until tbrol.EOF
      End If
      fecharolsoc
      tbrolsoc.Open "select * " _
                  & "from rolsoc" + Trim(wnome) + " order by qtmes desc", BancoSQL
      If Not tbrolsoc.EOF Then
         Set rptrespend.Recordset = tbrolsoc
         lbldata = "Data: " + Format(Now, "dd/mm/yyyy")
         lblhora = "Hora: " + Format(Time, "hh:mm:ss")
         Label2 = Label2 + Format(mskdtref, "mm/yyyy")
         wcodsoc = 0
         wtotsoc = 0
         wtotal = 0
         wtotger = 0
         rptrespend.Ativar
      End If
      fecharolsoc
      fecharolsoc1
      fecharol
      BancoSQL.Execute "drop table rolsoc" + Trim(wnome)
      BancoSQL.Execute "drop table rol" + Trim(wnome)
   ElseIf KeyCode = vbKeyF2 Then
      On Error GoTo errorolsoc
      BancoSQL.Execute "drop table rolsoc" + Trim(wnome)
errorolsoc:
   ElseIf KeyCode = vbKeyF3 Then
      On Error GoTo errorol
      BancoSQL.Execute "drop table rol" + Trim(wnome)
errorol:
   End If
End Sub

Private Sub rptrespend_FormulaCampo(ByVal Campo As String, Valor As Variant)
   Select Case Campo
      Case "codsoc1"
         If wcodsoc <> tbrolsoc!codsoc Then
            fecharolsoc1
            tbrolsoc1.Open "select * from rolsoc" + Trim(wnome) _
                         & " where codsoc = " & tbrolsoc!codsoc & "", BancoSQL
            If Not tbrolsoc1.EOF Then
               tbrolsoc1.MoveLast
               wqtcod = tbrolsoc1.RecordCount
            End If
            wtotsoc = wtotsoc + 1
            wtotal = 0
            wcodsoc = tbrolsoc!codsoc
            fechasocio
            tbsocio.Open "select * from pesqsoccod ('" & wcodsoc & "')", BancoSQL
            If Not tbsocio.EOF Then
               wnome1 = "V"
               wqt = 0
               Valor = wcodsoc
            End If
         Else
            wnome1 = "F"
            wqtcod = 0
         End If
      Case "nomesoc1"
         If wnome1 = "V" Then
            Valor = tbsocio!nome
         End If
      Case "mes1"
         If Not IsNull(tbrolsoc!dtvcto1) Then
            If tbrolsoc!tipo1 = "C" Then
               wmes = 1
               calculaC
               Valor = Format(tbrolsoc!dtvcto1, "mm/yyyy")
               wqt = wqt + 1
            ElseIf tbrolsoc!tipo1 = "T" Then
               wmes = 1
               calculaT
               Valor = Format(tbrolsoc!dtvcto1, "mm/yyyy")
               wqt = wqt + 1
            ElseIf tbrolsoc!tipo1 = "D" Then
               wmes = 1
               calculaD
               Valor = Format(tbrolsoc!dtvcto1, "mm/yyyy")
               wqt = wqt + 1
            End If
         End If
      Case "mes2"
         If Not IsNull(tbrolsoc!dtvcto2) Then
            If tbrolsoc!tipo2 = "C" Then
               wmes = 2
               calculaC
               Valor = Format(tbrolsoc!dtvcto2, "mm/yyyy")
               wqt = wqt + 1
            ElseIf tbrolsoc!tipo2 = "T" Then
               wmes = 2
               calculaT
               Valor = Format(tbrolsoc!dtvcto2, "mm/yyyy")
               wqt = wqt + 1
            ElseIf tbrolsoc!tipo2 = "D" Then
               wmes = 2
               calculaD
               Valor = Format(tbrolsoc!dtvcto2, "mm/yyyy")
               wqt = wqt + 1
            End If
         End If
      Case "mes3"
         If Not IsNull(tbrolsoc!dtvcto3) Then
            If tbrolsoc!tipo3 = "C" Then
               wmes = 3
               calculaC
               Valor = Format(tbrolsoc!dtvcto3, "mm/yyyy")
               wqt = wqt + 1
            ElseIf tbrolsoc!tipo3 = "T" Then
               wmes = 3
               calculaT
               Valor = Format(tbrolsoc!dtvcto3, "mm/yyyy")
               wqt = wqt + 1
            ElseIf tbrolsoc!tipo3 = "D" Then
               wmes = 3
               calculaD
               Valor = Format(tbrolsoc!dtvcto3, "mm/yyyy")
               wqt = wqt + 1
            End If
         End If
      Case "mes4"
         If Not IsNull(tbrolsoc!dtvcto4) Then
            If tbrolsoc!tipo4 = "C" Then
               wmes = 4
               calculaC
               Valor = Format(tbrolsoc!dtvcto4, "mm/yyyy")
               wqt = wqt + 1
            ElseIf tbrolsoc!tipo4 = "T" Then
               wmes = 4
               calculaT
               Valor = Format(tbrolsoc!dtvcto4, "mm/yyyy")
               wqt = wqt + 1
            ElseIf tbrolsoc!tipo4 = "D" Then
               wmes = 4
               calculaD
               Valor = Format(tbrolsoc!dtvcto4, "mm/yyyy")
               wqt = wqt + 1
            End If
         End If
      Case "mes5"
         If Not IsNull(tbrolsoc!dtvcto5) Then
            If tbrolsoc!tipo5 = "C" Then
               wmes = 5
               calculaC
               Valor = Format(tbrolsoc!dtvcto5, "mm/yyyy")
               wqt = wqt + 1
            ElseIf tbrolsoc!tipo5 = "T" Then
               wmes = 5
               calculaT
               Valor = Format(tbrolsoc!dtvcto5, "mm/yyyy")
               wqt = wqt + 1
            ElseIf tbrolsoc!tipo5 = "D" Then
               wmes = 5
               calculaD
               Valor = Format(tbrolsoc!dtvcto5, "mm/yyyy")
               wqt = wqt + 1
            End If
         End If
      Case "mes6"
         If Not IsNull(tbrolsoc!dtvcto6) Then
            If tbrolsoc!tipo6 = "C" Then
               wmes = 6
               calculaC
               Valor = Format(tbrolsoc!dtvcto6, "mm/yyyy")
               wqt = wqt + 1
            ElseIf tbrolsoc!tipo6 = "T" Then
               wmes = 6
               calculaT
               Valor = Format(tbrolsoc!dtvcto6, "mm/yyyy")
               wqt = wqt + 1
            ElseIf tbrolsoc!tipo6 = "D" Then
               wmes = 6
               calculaD
               Valor = Format(tbrolsoc!dtvcto6, "mm/yyyy")
               wqt = wqt + 1
            End If
         End If
      Case "qtde1"
         If wqtcod < 2 Then Valor = wqt
      Case "total1"
         If wqtcod < 2 Then Valor = wtotal
         wtotger = wtotger + wtotal
      Case "wtotsoc"
         Valor = wtotsoc
      Case "total"
         Valor = wtotger
   End Select
End Sub

Private Sub calculaC()
   If wmes = 1 Then
      If Not IsNull(tbrolsoc!dtvcto1) Then
         fechamensal
         tbmensal.Open "select * from pesqmenscodamdtr ('" & Mid(tbsocio!codsoc, 1, 1) & "', '" & Format(tbrolsoc!dtvcto1, "yyyymm") & "')", BancoSQL
         If Not tbmensal.EOF Then
            If CDate(Date) - tbmensal!dtref > 0 Then
               wtotal = wtotal + Format(tbrolsoc!valor1 + (tbrolsoc!valor1 * (((CDate(Date) - tbmensal!dtref) * tbmensal!pct_mult)) / 100), "##0.00")
            ElseIf CDate(Date) <= tbmensal!dtdesc Then
               wtotal = wtotal + Format(tbmensal!vlr_desc, "##0.00")
            Else
               wtotal = wtotal + Format(tbrolsoc!valor1, "##0.00")
            End If
         End If
      End If
   ElseIf wmes = 2 Then
      If Not IsNull(tbrolsoc!dtvcto2) Then
         fechamensal
         tbmensal.Open "select * from pesqmenscodamdtr ('" & Mid(tbsocio!codsoc, 1, 1) & "', '" & Format(tbrolsoc!dtvcto2, "yyyymm") & "')", BancoSQL
         If Not tbmensal.EOF Then
            If CDate(Date) - tbmensal!dtref > 0 Then
               wtotal = wtotal + Format(tbrolsoc!valor2 + (tbrolsoc!valor2 * (((CDate(Date) - tbmensal!dtref) * tbmensal!pct_mult)) / 100), "##0.00")
            ElseIf CDate(Date) <= tbmensal!dtdesc Then
               wtotal = wtotal + Format(tbmensal!vlr_desc, "##0.00")
            Else
               wtotal = wtotal + Format(tbrolsoc!valor2, "##0.00")
            End If
         End If
      End If
   ElseIf wmes = 3 Then
      If Not IsNull(tbrolsoc!dtvcto3) Then
         fechamensal
         tbmensal.Open "select * from pesqmenscodamdtr ('" & Mid(tbsocio!codsoc, 1, 1) & "', '" & Format(tbrolsoc!dtvcto3, "yyyymm") & "')", BancoSQL
         If Not tbmensal.EOF Then
            If CDate(Date) - tbmensal!dtref > 0 Then
               wtotal = wtotal + Format(tbrolsoc!valor3 + (tbrolsoc!valor3 * (((CDate(Date) - tbmensal!dtref) * tbmensal!pct_mult)) / 100), "##0.00")
            ElseIf CDate(Date) <= tbmensal!dtdesc Then
               wtotal = wtotal + Format(tbmensal!vlr_desc, "##0.00")
            Else
               wtotal = wtotal + Format(tbrolsoc!valor3, "##0.00")
            End If
         End If
      End If
   ElseIf wmes = 4 Then
      If Not IsNull(tbrolsoc!dtvcto4) Then
         fechamensal
         tbmensal.Open "select * from pesqmenscodamdtr ('" & Mid(tbsocio!codsoc, 1, 1) & "', '" & Format(tbrolsoc!dtvcto4, "yyyymm") & "')", BancoSQL
         If Not tbmensal.EOF Then
            If CDate(Date) - tbmensal!dtref > 0 Then
               wtotal = wtotal + Format(tbrolsoc!valor4 + (tbrolsoc!valor4 * (((CDate(Date) - tbmensal!dtref) * tbmensal!pct_mult)) / 100), "##0.00")
            ElseIf CDate(Date) <= tbmensal!dtdesc Then
               wtotal = wtotal + Format(tbmensal!vlr_desc, "##0.00")
            Else
               wtotal = wtotal + Format(tbrolsoc!valor4, "##0.00")
            End If
         End If
      End If
   ElseIf wmes = 5 Then
      If Not IsNull(tbrolsoc!dtvcto5) Then
         fechamensal
         tbmensal.Open "select * from pesqmenscodamdtr ('" & Mid(tbsocio!codsoc, 1, 1) & "', '" & Format(tbrolsoc!dtvcto5, "yyyymm") & "')", BancoSQL
         If Not tbmensal.EOF Then
            If CDate(Date) - tbmensal!dtref > 0 Then
               wtotal = wtotal + Format(tbrolsoc!valor5 + (tbrolsoc!valor5 * (((CDate(Date) - tbmensal!dtref) * tbmensal!pct_mult)) / 100), "##0.00")
            ElseIf CDate(Date) <= tbmensal!dtdesc Then
               wtotal = wtotal + Format(tbmensal!vlr_desc, "##0.00")
            Else
               wtotal = wtotal + Format(tbrolsoc!valor5, "##0.00")
            End If
         End If
      End If
   ElseIf wmes = 6 Then
      If Not IsNull(tbrolsoc!dtvcto6) Then
         fechamensal
         tbmensal.Open "select * from pesqmenscodamdtr ('" & Mid(tbsocio!codsoc, 1, 1) & "', '" & Format(tbrolsoc!dtvcto6, "yyyymm") & "')", BancoSQL
         If Not tbmensal.EOF Then
            If CDate(Date) - tbmensal!dtref > 0 Then
               wtotal = wtotal + Format(tbrolsoc!valor6 + (tbrolsoc!valor6 * (((CDate(Date) - tbmensal!dtref) * tbmensal!pct_mult)) / 100), "##0.00")
            ElseIf CDate(Date) <= tbmensal!dtdesc Then
               wtotal = wtotal + Format(tbmensal!vlr_desc, "##0.00")
            Else
               wtotal = wtotal + Format(tbrolsoc!valor6, "##0.00")
            End If
         End If
      End If
   End If
End Sub

Private Sub calculaT()
   If wmes = 1 Then
      If Not IsNull(tbrolsoc!dtvcto1) Then
         fechamenstit
         tbmenstit.Open "select * from pesqmenstitamdtv ('" & tbsocio!codsoc & "', '" & Format(tbrolsoc!dtvcto1, "yyyymm") & "')", BancoSQL
         If Not tbmenstit.EOF Then
            If CDate(Date) - tbrolsoc!dtvcto1 > 0 Then
               wtotal = wtotal + Format(tbrolsoc!valor1 + (tbrolsoc!valor1 * (((CDate(Date) - tbmenstit!dtvenc) * tbmenstit!pctmult)) / 100), "##0.00")
            Else
               wtotal = wtotal + Format(tbrolsoc!valor1, "##0.00")
            End If
         End If
      End If
   ElseIf wmes = 2 Then
      If Not IsNull(tbrolsoc!dtvcto2) Then
         fechamenstit
         tbmenstit.Open "select * from pesqmenstitamdtv ('" & tbsocio!codsoc & "', '" & Format(tbrolsoc!dtvcto2, "yyyymm") & "')", BancoSQL
         If Not tbmenstit.EOF Then
            If CDate(Date) - tbrolsoc!dtvcto2 > 0 Then
               wtotal = wtotal + Format(tbrolsoc!valor2 + (tbrolsoc!valor2 * (((CDate(Date) - tbmenstit!dtvenc) * tbmenstit!pctmult)) / 100), "##0.00")
            Else
               wtotal = wtotal + Format(tbrolsoc!valor2, "##0.00")
            End If
         End If
      End If
   ElseIf wmes = 3 Then
      If Not IsNull(tbrolsoc!dtvcto3) Then
         fechamenstit
         tbmenstit.Open "select * from pesqmenstitamdtv ('" & tbsocio!codsoc & "', '" & Format(tbrolsoc!dtvcto3, "yyyymm") & "')", BancoSQL
         If Not tbmenstit.EOF Then
            If CDate(Date) - tbrolsoc!dtvcto3 > 0 Then
               wtotal = wtotal + Format(tbrolsoc!valor3 + (tbrolsoc!valor3 * (((CDate(Date) - tbmenstit!dtvenc) * tbmenstit!pctmult)) / 100), "##0.00")
            Else
               wtotal = wtotal + Format(tbrolsoc!valor3, "##0.00")
            End If
         End If
      End If
   ElseIf wmes = 4 Then
      If Not IsNull(tbrolsoc!dtvcto4) Then
         fechamenstit
         tbmenstit.Open "select * from pesqmenstitamdtv ('" & tbsocio!codsoc & "', '" & Format(tbrolsoc!dtvcto4, "yyyymm") & "')", BancoSQL
         If Not tbmenstit.EOF Then
            If CDate(Date) - tbrolsoc!dtvcto4 > 0 Then
               wtotal = wtotal + Format(tbrolsoc!valor4 + (tbrolsoc!valor4 * (((CDate(Date) - tbmenstit!dtvenc) * tbmenstit!pctmult)) / 100), "##0.00")
            Else
               wtotal = wtotal + Format(tbrolsoc!valor4, "##0.00")
            End If
         End If
      End If
   ElseIf wmes = 5 Then
      If Not IsNull(tbrolsoc!dtvcto5) Then
         fechamenstit
         tbmenstit.Open "select * from pesqmenstitamdtv ('" & tbsocio!codsoc & "', '" & Format(tbrolsoc!dtvcto5, "yyyymm") & "')", BancoSQL
         If Not tbmenstit.EOF Then
            If CDate(Date) - tbrolsoc!dtvcto5 > 0 Then
               wtotal = wtotal + Format(tbrolsoc!valor5 + (tbrolsoc!valor5 * (((CDate(Date) - tbmenstit!dtvenc) * tbmenstit!pctmult)) / 100), "##0.00")
            Else
               wtotal = wtotal + Format(tbrolsoc!valor5, "##0.00")
            End If
         End If
      End If
   ElseIf wmes = 6 Then
      If Not IsNull(tbrolsoc!dtvcto6) Then
         fechamenstit
         tbmenstit.Open "select * from pesqmenstitamdtv ('" & tbsocio!codsoc & "', '" & Format(tbrolsoc!dtvcto6, "yyyymm") & "')", BancoSQL
         If Not tbmenstit.EOF Then
            If CDate(Date) - tbrolsoc!dtvcto6 > 0 Then
               wtotal = wtotal + Format(tbrolsoc!valor6 + (tbrolsoc!valor6 * (((CDate(Date) - tbmenstit!dtvenc) * tbmenstit!pctmult)) / 100), "##0.00")
            Else
               wtotal = wtotal + Format(tbrolsoc!valor6, "##0.00")
            End If
         End If
      End If
   End If
End Sub

Private Sub calculaD()
   If wmes = 1 Then
      If Not IsNull(tbrolsoc!dtvcto1) Then
         fechadivida
         tbdivida.Open "select * from pesqdivamdtv ('" & tbsocio!codsoc & "', '" & Format(tbrolsoc!dtvcto1, "yyyymm") & "')", BancoSQL
         If Not tbdivida.EOF Then
            If CDate(Date) - tbdivida!dtvcto > 0 Then
               wtotal = wtotal + Format(tbrolsoc!valor1 + (tbrolsoc!valor1 * (((CDate(Date) - tbdivida!dtvcto) * tbdivida!multa)) / 100), "##0.00")
            Else
               wtotal = wtotal + Format(tbrolsoc!valor1, "##0.00")
            End If
         End If
      End If
   ElseIf wmes = 2 Then
      If Not IsNull(tbrolsoc!dtvcto2) Then
         fechadivida
         tbdivida.Open "select * from pesqdivamdtv ('" & tbsocio!codsoc & "', '" & Format(tbrolsoc!dtvcto2, "yyyymm") & "')", BancoSQL
         If Not tbdivida.EOF Then
            If CDate(Date) - tbdivida!dtvcto > 0 Then
               wtotal = wtotal + Format(tbrolsoc!valor2 + (tbrolsoc!valor2 * (((CDate(Date) - tbdivida!dtvcto) * tbdivida!multa)) / 100), "##0.00")
            Else
               wtotal = wtotal + Format(tbrolsoc!valor2, "##0.00")
            End If
         End If
      End If
   ElseIf wmes = 3 Then
      If Not IsNull(tbrolsoc!dtvcto3) Then
         fechadivida
         tbdivida.Open "select * from pesqdivamdtv ('" & tbsocio!codsoc & "', '" & Format(tbrolsoc!dtvcto3, "yyyymm") & "')", BancoSQL
         If Not tbdivida.EOF Then
            If CDate(Date) - tbdivida!dtvcto > 0 Then
               wtotal = wtotal + Format(tbrolsoc!valor3 + (tbrolsoc!valor3 * (((CDate(Date) - tbdivida!dtvcto) * tbdivida!multa)) / 100), "##0.00")
            Else
               wtotal = wtotal + Format(tbrolsoc!valor3, "##0.00")
            End If
         End If
      End If
   ElseIf wmes = 4 Then
      If Not IsNull(tbrolsoc!dtvcto4) Then
         fechadivida
         tbdivida.Open "select * from pesqdivamdtv ('" & tbsocio!codsoc & "', '" & Format(tbrolsoc!dtvcto4, "yyyymm") & "')", BancoSQL
         If Not tbdivida.EOF Then
            If CDate(Date) - tbdivida!dtvcto > 0 Then
               wtotal = wtotal + Format(tbrolsoc!valor4 + (tbrolsoc!valor4 * (((CDate(Date) - tbdivida!dtvcto) * tbdivida!multa)) / 100), "##0.00")
            Else
               wtotal = wtotal + Format(tbrolsoc!valor4, "##0.00")
            End If
         End If
      End If
   ElseIf wmes = 5 Then
      If Not IsNull(tbrolsoc!dtvcto5) Then
         fechadivida
         tbdivida.Open "select * from pesqdivamdtv ('" & tbsocio!codsoc & "', '" & Format(tbrolsoc!dtvcto5, "yyyymm") & "')", BancoSQL
         If Not tbdivida.EOF Then
            If CDate(Date) - tbdivida!dtvcto > 0 Then
               wtotal = wtotal + Format(tbrolsoc!valor5 + (tbrolsoc!valor5 * (((CDate(Date) - tbdivida!dtvcto) * tbdivida!multa)) / 100), "##0.00")
            Else
               wtotal = wtotal + Format(tbrolsoc!valor5, "##0.00")
            End If
         End If
      End If
   ElseIf wmes = 6 Then
      If Not IsNull(tbrolsoc!dtvcto6) Then
         fechadivida
         tbdivida.Open "select * from pesqdivamdtv ('" & tbsocio!codsoc & "', '" & Format(tbrolsoc!dtvcto6, "yyyymm") & "')", BancoSQL
         If Not tbdivida.EOF Then
            If CDate(Date) - tbdivida!dtvcto > 0 Then
               wtotal = wtotal + Format(tbrolsoc!valor6 + (tbrolsoc!valor6 * (((CDate(Date) - tbdivida!dtvcto) * tbdivida!multa)) / 100), "##0.00")
            Else
               wtotal = wtotal + Format(tbrolsoc!valor6, "##0.00")
            End If
         End If
      End If
   End If
End Sub
Private Sub cabecalho()
             '123456789012345678901234567890123456789012345678901234567890123456789012345678"
'   Print #1, "------------------------------------------------------------------------------"
   Printer.FontSize = 12
   Printer.Print "------------------------------------------------------------------------------"
   j = j + 1
   'Print #1, "|                                                                            |"
   Printer.Print "|                                                                            |"
   j = j + 1
   'Print #1, "|                * * *  L I N S  C O U N T R Y  C L U B  * * *               |"
   Printer.Print "|                * * *  L I N S  C O U N T R Y  C L U B  * * *               |"
   j = j + 1
   'Print #1, "|                                                                            |"
   Printer.Print "|                                                                            |"
   j = j + 1
   'Print #1, "------------------------------------------------------------------------------"
   Printer.Print "------------------------------------------------------------------------------"
   j = j + 1
   'Print #1, "|                                                                            |"
   Printer.Print "|                                                                            |"
   j = j + 1
   'Print #1, "|               Relatorio de socios pendentes - Data ref: " + Format(mskdtref, "dd/mm/yyyy"); Tab(78); "|"
   Printer.Print "|               Relatorio de socios pendentes - Data ref: " + Format(mskdtref, "dd/mm/yyyy"); Tab(78); "|"
   j = j + 1
   'Print #1, "|"; Tab(78); "|"
   Printer.Print "|"; Tab(78); "|"
   j = j + 1
   'Print #1, "| " + "Data: " + Format(Now, "dd/mm/yyyy"); Tab(60); "Hora: " + Format(Time, "hh:mm:ss"); Tab(78); "|"
   Printer.Print "| " + "Data: " + Format(Now, "dd/mm/yyyy"); Tab(60); "Hora: " + Format(Time, "hh:mm:ss"); Tab(78); "|"
   j = j + 1
   'Print #1, "|"; Tab(78); "|"
   Printer.Print "|"; Tab(78); "|"
   j = j + 1
             '123456789012345678901234567890123456789012345678901234567890123456789012345678"
   'Print #1, "|Codigo Nome                                                      Qtde Total |"
   Printer.Print "|Codigo Nome                                                      Qtde Total |"
   j = j + 1
   'Print #1, "------------------------------------------------------------------------------"
   Printer.Print "------------------------------------------------------------------------------"
   Printer.FontSize = 7
   j = j + 1
End Sub

Private Sub imprap()
   If Not IsNull(tbrolsoc!dtvcto1) Then
      If tbrolsoc!tipo1 = "C" Then
         wmes = 1
         calculaC
         wval1 = Format(tbrolsoc!dtvcto1, "mm/yyyy")
         wqt = wqt + 1
      ElseIf tbrolsoc!tipo1 = "T" Then
         wmes = 1
         calculaT
         wval1 = Format(tbrolsoc!dtvcto1, "mm/yyyy")
         wqt = wqt + 1
      ElseIf tbrolsoc!tipo1 = "D" Then
         wmes = 1
         calculaD
         wval1 = Format(tbrolsoc!dtvcto1, "mm/yyyy")
         wqt = wqt + 1
      End If
   End If
   If Not IsNull(tbrolsoc!dtvcto2) Then
      If tbrolsoc!tipo2 = "C" Then
         wmes = 2
         calculaC
         wval2 = Format(tbrolsoc!dtvcto2, "mm/yyyy")
         wqt = wqt + 1
      ElseIf tbrolsoc!tipo2 = "T" Then
         wmes = 2
         calculaT
         wval2 = Format(tbrolsoc!dtvcto2, "mm/yyyy")
         wqt = wqt + 1
      ElseIf tbrolsoc!tipo2 = "D" Then
         wmes = 2
         calculaD
         wval2 = Format(tbrolsoc!dtvcto2, "mm/yyyy")
         wqt = wqt + 1
      End If
   End If
   If Not IsNull(tbrolsoc!dtvcto3) Then
      If tbrolsoc!tipo3 = "C" Then
         wmes = 3
         calculaC
         wval3 = Format(tbrolsoc!dtvcto3, "mm/yyyy")
         wqt = wqt + 1
      ElseIf tbrolsoc!tipo3 = "T" Then
         wmes = 3
         calculaT
         wval3 = Format(tbrolsoc!dtvcto3, "mm/yyyy")
         wqt = wqt + 1
      ElseIf tbrolsoc!tipo3 = "D" Then
         wmes = 3
         calculaD
         wval3 = Format(tbrolsoc!dtvcto3, "mm/yyyy")
         wqt = wqt + 1
      End If
   End If
   If Not IsNull(tbrolsoc!dtvcto4) Then
      If tbrolsoc!tipo4 = "C" Then
         wmes = 4
         calculaC
         wval4 = Format(tbrolsoc!dtvcto4, "mm/yyyy")
         wqt = wqt + 1
      ElseIf tbrolsoc!tipo4 = "T" Then
         wmes = 4
         calculaT
         wval4 = Format(tbrolsoc!dtvcto4, "mm/yyyy")
         wqt = wqt + 1
      ElseIf tbrolsoc!tipo4 = "D" Then
         wmes = 4
         calculaD
         wval4 = Format(tbrolsoc!dtvcto4, "mm/yyyy")
         wqt = wqt + 1
      End If
   End If
   If Not IsNull(tbrolsoc!dtvcto5) Then
      If tbrolsoc!tipo5 = "C" Then
         wmes = 5
         calculaC
         wval5 = Format(tbrolsoc!dtvcto5, "mm/yyyy")
         wqt = wqt + 1
      ElseIf tbrolsoc!tipo5 = "T" Then
         wmes = 5
         calculaT
         wval5 = Format(tbrolsoc!dtvcto5, "mm/yyyy")
         wqt = wqt + 1
      ElseIf tbrolsoc!tipo5 = "D" Then
         wmes = 5
         calculaD
         wval5 = Format(tbrolsoc!dtvcto5, "mm/yyyy")
         wqt = wqt + 1
      End If
   End If
   If Not IsNull(tbrolsoc!dtvcto6) Then
      If tbrolsoc!tipo6 = "C" Then
         wmes = 6
         calculaC
         wval6 = Format(tbrolsoc!dtvcto6, "mm/yyyy")
         wqt = wqt + 1
      ElseIf tbrolsoc!tipo6 = "T" Then
         wmes = 6
         calculaT
         wval6 = Format(tbrolsoc!dtvcto6, "mm/yyyy")
         wqt = wqt + 1
      ElseIf tbrolsoc!tipo6 = "D" Then
         wmes = 6
         calculaD
         wval6 = Format(tbrolsoc!dtvcto6, "mm/yyyy")
         wqt = wqt + 1
      End If
   End If
End Sub

Private Sub imprap1()
   If Not IsNull(tbrolsoc!dtvcto1) Then
      If tbrolsoc!tipo1 = "C" Then
         wmes = 1
         calculaC
         wval7 = Format(tbrolsoc!dtvcto1, "mm/yyyy")
         wqt = wqt + 1
      ElseIf tbrolsoc!tipo1 = "T" Then
         wmes = 1
         calculaT
         wval7 = Format(tbrolsoc!dtvcto1, "mm/yyyy")
         wqt = wqt + 1
      ElseIf tbrolsoc!tipo1 = "D" Then
         wmes = 1
         calculaD
         wval7 = Format(tbrolsoc!dtvcto1, "mm/yyyy")
         wqt = wqt + 1
      End If
   End If
   If Not IsNull(tbrolsoc!dtvcto2) Then
      If tbrolsoc!tipo2 = "C" Then
         wmes = 2
         calculaC
         wval8 = Format(tbrolsoc!dtvcto2, "mm/yyyy")
         wqt = wqt + 1
      ElseIf tbrolsoc!tipo2 = "T" Then
         wmes = 2
         calculaT
         wval8 = Format(tbrolsoc!dtvcto2, "mm/yyyy")
         wqt = wqt + 1
      ElseIf tbrolsoc!tipo2 = "D" Then
         wmes = 2
         calculaD
         wval8 = Format(tbrolsoc!dtvcto2, "mm/yyyy")
         wqt = wqt + 1
      End If
   End If
   If Not IsNull(tbrolsoc!dtvcto3) Then
      If tbrolsoc!tipo3 = "C" Then
         wmes = 3
         calculaC
         wval9 = Format(tbrolsoc!dtvcto3, "mm/yyyy")
         wqt = wqt + 1
      ElseIf tbrolsoc!tipo3 = "T" Then
         wmes = 3
         calculaT
         wval9 = Format(tbrolsoc!dtvcto3, "mm/yyyy")
         wqt = wqt + 1
      ElseIf tbrolsoc!tipo3 = "D" Then
         wmes = 3
         calculaD
         wval9 = Format(tbrolsoc!dtvcto3, "mm/yyyy")
         wqt = wqt + 1
      End If
   End If
   If Not IsNull(tbrolsoc!dtvcto4) Then
      If tbrolsoc!tipo4 = "C" Then
         wmes = 4
         calculaC
         wval10 = Format(tbrolsoc!dtvcto4, "mm/yyyy")
         wqt = wqt + 1
      ElseIf tbrolsoc!tipo4 = "T" Then
         wmes = 4
         calculaT
         wval10 = Format(tbrolsoc!dtvcto4, "mm/yyyy")
         wqt = wqt + 1
      ElseIf tbrolsoc!tipo4 = "D" Then
         wmes = 4
         calculaD
         wval10 = Format(tbrolsoc!dtvcto4, "mm/yyyy")
         wqt = wqt + 1
      End If
   End If
   If Not IsNull(tbrolsoc!dtvcto5) Then
      If tbrolsoc!tipo5 = "C" Then
         wmes = 5
         calculaC
         wval11 = Format(tbrolsoc!dtvcto5, "mm/yyyy")
         wqt = wqt + 1
      ElseIf tbrolsoc!tipo5 = "T" Then
         wmes = 5
         calculaT
         wval11 = Format(tbrolsoc!dtvcto5, "mm/yyyy")
         wqt = wqt + 1
      ElseIf tbrolsoc!tipo5 = "D" Then
         wmes = 5
         calculaD
         wval11 = Format(tbrolsoc!dtvcto5, "mm/yyyy")
         wqt = wqt + 1
      End If
   End If
   If Not IsNull(tbrolsoc!dtvcto6) Then
      If tbrolsoc!tipo6 = "C" Then
         wmes = 6
         calculaC
         wval12 = Format(tbrolsoc!dtvcto6, "mm/yyyy")
         wqt = wqt + 1
      ElseIf tbrolsoc!tipo6 = "T" Then
         wmes = 6
         calculaT
         wval12 = Format(tbrolsoc!dtvcto6, "mm/yyyy")
         wqt = wqt + 1
      ElseIf tbrolsoc!tipo6 = "D" Then
         wmes = 6
         calculaD
         wval12 = Format(tbrolsoc!dtvcto6, "mm/yyyy")
         wqt = wqt + 1
      End If
   End If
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

Private Sub fecharolsoc1()
   On Error GoTo sai
   tbrolsoc1.Close
sai:
End Sub

Private Sub fechasocio()
   On Error GoTo sai
   tbsocio.Close
sai:
End Sub

Private Sub fechamensal()
   On Error GoTo sai
   tbmensal.Close
sai:
End Sub

