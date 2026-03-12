VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmresumpend 
   ClientHeight    =   10380
   ClientLeft      =   150
   ClientTop       =   765
   ClientWidth     =   15315
   LinkTopic       =   "Form1"
   ScaleHeight     =   10380
   ScaleWidth      =   15315
   Begin MSDataGridLib.DataGrid griddepend 
      Height          =   3765
      Left            =   8775
      TabIndex        =   14
      Top             =   1485
      Width           =   4320
      _ExtentX        =   7620
      _ExtentY        =   6641
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      Appearance      =   0
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   2
      WrapCellPointer =   -1  'True
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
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
      Caption         =   "DEPENDENTES"
      ColumnCount     =   1
      BeginProperty Column00 
         DataField       =   "nome"
         Caption         =   "NOME"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   2
         AllowFocus      =   0   'False
         AllowRowSizing  =   0   'False
         AllowSizing     =   0   'False
         BeginProperty Column00 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   3855,118
         EndProperty
      EndProperty
   End
   Begin MSDataGridLib.DataGrid dbgridsocio 
      Height          =   3420
      Left            =   2670
      TabIndex        =   13
      Top             =   1830
      Visible         =   0   'False
      Width           =   5880
      _ExtentX        =   10372
      _ExtentY        =   6033
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      Appearance      =   0
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   2
      WrapCellPointer =   -1  'True
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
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
      Caption         =   "TABELA DE SÓCIOS"
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   "codsoc"
         Caption         =   "Nº SÓCIO"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   "nome"
         Caption         =   "NOME"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   2
         AllowFocus      =   0   'False
         AllowRowSizing  =   0   'False
         AllowSizing     =   0   'False
         BeginProperty Column00 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   1395,213
         EndProperty
         BeginProperty Column01 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   5295,118
         EndProperty
      EndProperty
   End
   Begin MSHierarchicalFlexGridLib.MSHFlexGrid flexbxbalc 
      Height          =   2880
      Left            =   3525
      TabIndex        =   12
      Top             =   2055
      Visible         =   0   'False
      Width           =   4605
      _ExtentX        =   8123
      _ExtentY        =   5080
      _Version        =   393216
      FixedCols       =   0
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSDataGridLib.DataGrid griddatas 
      Height          =   1950
      Left            =   6975
      TabIndex        =   11
      Top             =   6270
      Visible         =   0   'False
      Width           =   2220
      _ExtentX        =   3916
      _ExtentY        =   3440
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      Appearance      =   0
      HeadLines       =   1
      RowHeight       =   15
      TabAction       =   2
      WrapCellPointer =   -1  'True
      FormatLocked    =   -1  'True
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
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
      Caption         =   "DATAS"
      ColumnCount     =   1
      BeginProperty Column00 
         DataField       =   "data"
         Caption         =   "DATA"
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1046
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         MarqueeStyle    =   2
         AllowFocus      =   0   'False
         AllowRowSizing  =   0   'False
         AllowSizing     =   0   'False
         BeginProperty Column00 
            ColumnAllowSizing=   0   'False
            Locked          =   -1  'True
            WrapText        =   -1  'True
            ColumnWidth     =   1604,976
         EndProperty
      EndProperty
   End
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
      Height          =   300
      Left            =   3075
      Locked          =   -1  'True
      MaxLength       =   40
      TabIndex        =   1
      Top             =   1500
      Width           =   5490
   End
   Begin VB.Frame Frame4 
      Caption         =   "Entrada sem carteirinha"
      Height          =   750
      Left            =   6135
      TabIndex        =   2
      Top             =   5445
      Width           =   3750
      Begin MSMask.MaskEdBox mskdata 
         Height          =   375
         Left            =   105
         TabIndex        =   3
         Top             =   240
         Width           =   1590
         _ExtentX        =   2805
         _ExtentY        =   661
         _Version        =   393216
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
      Begin MSMask.MaskEdBox mskhoras 
         Height          =   375
         Left            =   1905
         TabIndex        =   4
         Top             =   225
         Width           =   1590
         _ExtentX        =   2805
         _ExtentY        =   661
         _Version        =   393216
         MaxLength       =   8
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "hh:mm:ss"
         Mask            =   "##:##:##"
         PromptChar      =   " "
      End
   End
   Begin MSMask.MaskEdBox mskcodsocio 
      Height          =   300
      Left            =   1875
      TabIndex        =   0
      Top             =   1500
      Width           =   1050
      _ExtentX        =   1852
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
   Begin MSMask.MaskEdBox mskvalor 
      Height          =   570
      Left            =   1860
      TabIndex        =   7
      Top             =   5580
      Width           =   2820
      _ExtentX        =   4974
      _ExtentY        =   1005
      _Version        =   393216
      Appearance      =   0
      BackColor       =   16382457
      ForeColor       =   10509827
      MaxLength       =   12
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   "$#,##0.00;($#,##0.00)"
      PromptChar      =   " "
   End
   Begin MSMask.MaskEdBox mskdep 
      Height          =   285
      Left            =   4905
      TabIndex        =   9
      Top             =   5715
      Width           =   1050
      _ExtentX        =   1852
      _ExtentY        =   503
      _Version        =   393216
      Appearance      =   0
      BackColor       =   16382457
      ForeColor       =   10509827
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      PromptChar      =   " "
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Seq. dep."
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
      Left            =   4905
      TabIndex        =   10
      Top             =   5505
      Width           =   840
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "TOTAL"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   300
      Left            =   1875
      TabIndex        =   8
      Top             =   5295
      Width           =   840
   End
   Begin VB.Label Label11 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Código"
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
      TabIndex        =   6
      Top             =   1290
      Width           =   600
   End
   Begin VB.Label Label12 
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
      Left            =   3075
      TabIndex        =   5
      Top             =   1290
      Width           =   495
   End
   Begin VB.Image Image1 
      Height          =   10350
      Left            =   0
      Picture         =   "frmresumpend.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   15285
   End
End
Attribute VB_Name = "frmresumpend"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim tbsocios As New ADODB.Recordset
Dim tbmenscarn As New ADODB.Recordset
Dim tbdivida As New ADODB.Recordset
Dim tbmenstit As New ADODB.Recordset
Dim tbmensal As New ADODB.Recordset
Dim tbrolsoc As New ADODB.Recordset
Dim tbdepend As New ADODB.Recordset
Dim tbsemcart As New ADODB.Recordset
Dim i As Integer

Private Sub dbgridsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskcodsocio.PromptInclude = False
      mskcodsocio = tbsocios!codsoc
      mskcodsocio.PromptInclude = True
      txtnome = ""
      txtnome.Locked = True
      mskcodsocio.SetFocus
      dbgridsocio.Visible = False
   End If
End Sub

Private Sub flexbxbalc_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If flexbxbalc.CellBackColor = &HC0C000 Then
         flexbxbalc.Col = 0
         flexbxbalc.CellBackColor = &HFFFFFF
         flexbxbalc.Col = 1
         flexbxbalc.CellBackColor = &HFFFFFF
         flexbxbalc.Col = 2
         flexbxbalc.CellBackColor = &HFFFFFF
         flexbxbalc.Col = 3
         flexbxbalc.CellBackColor = &HFFFFFF
         flexbxbalc.Col = 2
         mskvalor = Format(mskvalor - flexbxbalc, "##0.00")
         flexbxbalc.Col = 0
      Else
         flexbxbalc.Col = 0
         flexbxbalc.CellBackColor = &HC0C000
         flexbxbalc.Col = 1
         flexbxbalc.CellBackColor = &HC0C000
         flexbxbalc.Col = 2
         flexbxbalc.CellBackColor = &HC0C000
         flexbxbalc.Col = 3
         flexbxbalc.CellBackColor = &HC0C000
         flexbxbalc.Col = 2
         If mskvalor = "" Then mskvalor = 0
         mskvalor = Format(CDbl(mskvalor) + CDbl(flexbxbalc), "##0.00")
         flexbxbalc.Col = 0
      End If
   ElseIf KeyCode = vbKeyEscape Then
      If flexbxbalc.Rows > 2 Then
         flexbxbalc.Rows = flexbxbalc.Rows - (i - 2)
         flexbxbalc.Clear
      Else
         flexbxbalc.Clear
      End If
      flexbxbalc.Visible = False
      mskcodsocio.Mask = " -    "
      mskcodsocio.Mask = "#-####"
      txtnome = ""
      mskvalor = "            "
      mskvalor = ""
      mskdata.Mask = "  /  /    "
      mskdata.Mask = "##/##/####"
      fechadepend
      tbdepend.Open "select * from pesqdepcodsoc (0)", BancoSQL
      Set griddepend.DataSource = tbdepend
      griddepend.Refresh
      fechasemcart
      tbsemcart.Open "select * from pesqsemcartcod (0)", BancoSQL
      Set griddatas.DataSource = tbsemcart
      griddatas.Refresh
      griddatas.Visible = False
      mskcodsocio.SetFocus
      fecharolsoc
      BancoSQL.Execute "drop table rolsocio" + Trim(wnome)
   ElseIf KeyCode = vbKeyF1 Then
      mskdata.SetFocus
   End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
   fecharolsoc
   On Error GoTo sai
   BancoSQL.Execute "drop table rolsocio" + Trim(wnome)
sai:
End Sub

Private Sub griddepend_Click()
   fechasemcart
   tbsemcart.Open "select * from pesqsemcartcod (0)", BancoSQL
   Set griddatas.DataSource = tbsemcart
   griddatas.Refresh
   griddatas.Visible = False
   mskdata = Format(Now, "dd/mm/yyyy")
End Sub

Private Sub griddepend_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskdep = ""
      mskdep = tbdepend!seqdep
      mskdata.PromptInclude = True
      mskcodsocio.PromptInclude = False
      fechasemcart
      tbsemcart.Open "select * from pesqsemcartcoddep ('" & mskcodsocio & "', '" & mskdep & "')", BancoSQL
      If Not tbsemcart.EOF Then
         Set griddatas.DataSource = tbsemcart
         griddatas.Visible = True
         griddatas.Refresh
      End If
      mskdata.SetFocus
   End If
End Sub

Private Sub mskcodsocio_GotFocus()
   mskdep = ""
   griddatas.Visible = False
End Sub

Private Sub mskcodsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   Dim wvalor, wdias
   If KeyCode = vbKeyReturn And mskcodsocio <> " -    " Then
      If txtnome = "" Then
         mskcodsocio.PromptInclude = False
         fechasocios
         tbsocios.Open "select * from pesqsoccod ('" & mskcodsocio & "')", BancoSQL
         If Not tbsocios.EOF Then If Not IsNull(tbsocios!nome) Then txtnome = Trim(tbsocios!nome)
         verificatabela
         fechamenscarn
         tbmenscarn.Open "select * from pesqmenscarncddtvvaz ('" & mskcodsocio & "')", BancoSQL
         fechadivida
         tbdivida.Open "select * from pesqdivcddtvvaz ('" & mskcodsocio & "')", BancoSQL
         fechamenstit
         tbmenstit.Open "select * from pesqmenstitcoddtvvaz ('" & mskcodsocio & "')", BancoSQL
         If Not tbmenscarn.EOF Or Not tbdivida.EOF Or Not tbmenstit.EOF Then
            If Not tbmenscarn.EOF Then
               Do
                  fechamensal
                  tbmensal.Open "select * from pesqmenscoddtr ('" & Mid(tbsocios!codsoc, 1, 1) & "', '" & Format(tbmenscarn!dtvcto, "yyyy/mm/dd") & "')", BancoSQL
                  If Not tbmensal.EOF Then
                     If CDate(Date) >= tbmensal!dtmult Then
                        wvalor = Format(tbmenscarn!Vlmensal + (tbmenscarn!Vlmensal * (((CDate(Date + 1) - tbmensal!dtmult) * tbmensal!pct_mult)) / 100), "##0.00")
                        wdias = CDate(Date) - tbmensal!dtref
                     ElseIf CDate(Date) <= tbmensal!dtdesc Then
                        If tbsocios!categoria = "01" Then
                           wvalor = Format(tbmensal!vlr_desc, "##0.00")
                        ElseIf tbsocios!categoria = "15" Then
                           wvalor = Format(tbmensal!vlr_desc * 0.5, "##0.00")
                        End If
                        wdias = CDate(Date) - tbmenscarn!dtvcto
                     Else
                        wvalor = Format(tbmenscarn!Vlmensal, "##0.00")
                        wdias = CDate(Date) - tbmenscarn!dtvcto
                     End If
                  End If
                  BancoSQL.Execute "insert into rolsocio" + Trim(wnome) _
                              & " (carntit, dtvcto, valor, dias) values ('C', '" & Format(tbmenscarn!dtvcto, "yyyy/mm/dd") & "', " _
                              & "'" & Replace(wvalor, ",", ".") & "', '" & wdias & "')"
                  tbmenscarn.MoveNext
               Loop Until tbmenscarn.EOF
            End If
            If Not tbdivida.EOF Then
               Do
                  If CDate(Date) - tbdivida!dtvcto > 0 Then
                     wvalor = Format(tbdivida!Valor + (tbdivida!Valor * (((CDate(Date) - tbdivida!dtvcto) * tbdivida!multa)) / 100), "##0.00")
                     wdias = CDate(Date) - tbdivida!dtvcto
                  Else
                     wvalor = Format(tbdivida!Valor, "##0.00")
                     wdias = CDate(Date) - tbdivida!dtvcto
                  End If
                  BancoSQL.Execute "insert into rolsocio" + Trim(wnome) _
                              & " (carntit, dtvcto, valor, dias) values ('D', '" & Format(tbdivida!dtvcto, "yyyy/mm/dd") & "', " _
                              & "'" & Replace(wvalor, ",", ".") & "', '" & wdias & "')"
                  tbdivida.MoveNext
               Loop Until tbdivida.EOF
            End If
            If Not tbmenstit.EOF Then
               Do
                  If CDate(Date) - tbmenstit!dtvenc > 0 Then
                     wvalor = Format(tbmenstit!vlparc + (tbmenstit!vlparc * (((CDate(Date) - tbmenstit!dtvenc) * tbmenstit!pctmult)) / 100), "##0.00")
                     wdias = CDate(Date) - tbmenstit!dtvenc
                  Else
                     wvalor = Format(tbmenstit!vlparc, "##0.00")
                     wdias = CDate(Date) - tbmenstit!dtvenc
                  End If
                  BancoSQL.Execute "insert into rolsocio" + Trim(wnome) _
                              & " (carntit, dtvcto, valor, dias) values ('T', '" & Format(tbmenstit!dtvenc, "yyyy/mm/dd") & "', " _
                              & "'" & Replace(wvalor, ",", ".") & "', '" & wdias & "')"
                  tbmenstit.MoveNext
               Loop Until tbmenstit.EOF
            End If
            flexbxbalc.Visible = True
            flexbxbalc.Cols = 4
            flexbxbalc.ColWidth(0) = 1000
            flexbxbalc.ColWidth(1) = 1000
            flexbxbalc.ColWidth(2) = 1000
            flexbxbalc.ColWidth(3) = 1000
            flexbxbalc.Row = 0
            flexbxbalc.Col = 0
            flexbxbalc = "Carnê/Título"
            flexbxbalc.Col = 1
            flexbxbalc = "Mês/Ano"
            flexbxbalc.Col = 2
            flexbxbalc = "Valor"
            flexbxbalc.Col = 3
            flexbxbalc = "Dias de atraso"
            i = 1
            fecharolsoc
            tbrolsoc.Open "select * from rolsocio" + Trim(wnome) _
                        & " order by dtvcto", BancoSQL
            If Not tbrolsoc.EOF Then
               Do
                  If i <> 1 Then flexbxbalc.Rows = flexbxbalc.Rows + 1
                  flexbxbalc.Row = i
                  flexbxbalc.Col = 0
                  If flexbxbalc = "" Then
                     flexbxbalc = tbrolsoc!carntit
                     flexbxbalc.Col = 1
                     flexbxbalc = Format(tbrolsoc!dtvcto, "mm/yyyy")
                     flexbxbalc.Col = 2
                     flexbxbalc = Format(tbrolsoc!Valor, "##0.00")
                     flexbxbalc.Col = 3
                     flexbxbalc = tbrolsoc!dias
                  End If
                  i = i + 1
                  tbrolsoc.MoveNext
               Loop Until tbrolsoc.EOF
               flexbxbalc.Col = 0
               flexbxbalc.Row = 1
               flexbxbalc.SetFocus
            End If
         End If
         mskcodsocio.PromptInclude = False
         fechadepend
         tbdepend.Open "select * from pesqdepcodsoc ('" & mskcodsocio & "')", BancoSQL
         mskcodsocio.PromptInclude = True
         If Not tbdepend.EOF Then
            Set griddepend.DataSource = tbdepend
            griddepend.Refresh
         End If
         mskdata = Format(Now, "dd/mm/yyyy")
         mskdep = ""
         mskdata.PromptInclude = True
         mskcodsocio.PromptInclude = False
         fechasemcart
         tbsemcart.Open "select * from pesqsemcartcoddep ('" & mskcodsocio & "', 0)", BancoSQL
         mskcodsocio.PromptInclude = True
         If Not tbsemcart.EOF Then
            Set griddatas.DataSource = tbsemcart
            griddatas.Visible = True
            griddatas.Refresh
         End If
      End If
   ElseIf KeyCode = vbKeyF1 Then
      If flexbxbalc.Visible = False Then
         mskcodsocio.Mask = "      "
         mskcodsocio.Mask = "#-####"
         txtnome = ""
         txtnome.Locked = False
         txtnome.SetFocus
      End If
   ElseIf KeyCode = vbKeyEscape Then
      Unload Me
      fecharolsoc
      On Error GoTo erro
      BancoSQL.Execute "drop table rolsocio" + Trim(wnome)
   End If
erro:
End Sub

Private Sub mskdata_GotFocus()
   mskdata.PromptInclude = False
   If mskdata = "" Then
      fechasemcart
      tbsemcart.Open "select * from pesqsemcartcod (0)", BancoSQL
      Set griddatas.DataSource = tbsemcart
      griddatas.Refresh
      griddatas.Visible = False
   End If
   mskdata.PromptInclude = True
End Sub

Private Sub mskdata_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskdata.PromptInclude = False
      If mskdata = "" Then
         mskdata.PromptInclude = True
         mskcodsocio.PromptInclude = False
         If mskdep = "" Then
            fechasemcart
            tbsemcart.Open "select * from pesqsemcartcoddep ('" & mskcodsocio & "', 0)", BancoSQL
         Else
            fechasemcart
            tbsemcart.Open "select * from pesqsemcartcoddep ('" & mskcodsocio & "', '" & mskdep & "')", BancoSQL
         End If
         If Not tbsemcart.EOF Then
            Set griddatas.DataSource = tbsemcart
            griddatas.Refresh
            griddatas.Visible = True
         End If
      Else
         mskcodsocio.PromptInclude = False
         mskdata.PromptInclude = True
         If mskdep = "" Then
            fechasemcart
            tbsemcart.Open "select * from pesqsemcartcoddata ('" & mskcodsocio & "', '" & Format(mskdata, "yyyy/mm/dd") & "')", BancoSQL
         Else
            fechasemcart
            tbsemcart.Open "select * from pesqsemcartcoddepdata ('" & mskcodsocio & "', '" & mskdep & "', '" & Format(mskdata, "yyyy/mm/dd") & "')", BancoSQL
         End If
         mskhoras.SetFocus
      End If
   ElseIf KeyCode = vbKeyEscape Then
      If flexbxbalc.Rows > 2 Then
         flexbxbalc.Rows = flexbxbalc.Rows - (i - 2)
         flexbxbalc.Clear
      Else
         flexbxbalc.Clear
      End If
      flexbxbalc.Visible = False
      mskcodsocio.Mask = " -    "
      mskcodsocio.Mask = "#-####"
      txtnome = ""
      mskvalor = "            "
      mskvalor = ""
      mskdata.Mask = "  /  /    "
      mskdata.Mask = "##/##/####"
      mskhoras.Mask = "  :  :  "
      mskhoras.Mask = "##:##:##"
      fechadepend
      tbdepend.Open "select * from pesqdepcodsoc (0)", BancoSQL
      Set griddepend.DataSource = tbdepend
      griddepend.Refresh
      fechasemcart
      tbsemcart.Open "select * from pesqsemcartcod (0)", BancoSQL
      Set griddatas.DataSource = tbsemcart
      griddatas.Refresh
      griddatas.Visible = False
      mskcodsocio.SetFocus
   ElseIf KeyCode = vbKeyF1 Then
      flexbxbalc.SetFocus
   End If
End Sub

Private Sub mskhoras_KeyDown(KeyCode As Integer, Shift As Integer)
   Dim wdep
   If KeyCode = vbKeyReturn Then
      If mskhoras <> "  :  :  " Then
         If MsgBox("Confirma esta data e hora", vbQuestion + vbYesNo, "Atenção") = vbYes Then
            If mskdep <> "" Then
               wdep = mskdep
            Else
               wdep = 0
            End If
            BancoSQL.Execute "insert into semcart (coddep, codsoc, data, horas) values ('" & wdep & "', '" & mskcodsocio & "', '" & Format(mskdata, "yyyy/mm/dd") & "', '" & Format(mskhoras, "hh:mm:ss") & "')"
            If mskdep = "" Then
               fechasemcart
               tbsemcart.Open "select * from pesqsemcartcoddep ('" & mskcodsocio & "', 0)", BancoSQL
            Else
               fechasemcart
               tbsemcart.Open "select * from pesqsemcartcoddep ('" & mskcodsocio & "', '" & mskdep & "')", BancoSQL
            End If
            If Not tbsemcart.EOF Then
               Set griddatas.DataSource = tbsemcart
               griddatas.Refresh
               griddatas.Visible = True
            End If
            mskcodsocio.PromptInclude = True
         End If
      End If
   End If
End Sub

Private Sub mskvalor_GotFocus()
   If flexbxbalc.Visible Then
      flexbxbalc.Col = 0
      flexbxbalc.SetFocus
   Else
      mskcodsocio.SetFocus
   End If
End Sub

Private Sub txtnome_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      If mskcodsocio = " -    " Then
         fechasocios
         tbsocios.Open "select * from pesqsocnome ('" & txtnome & "')", BancoSQL
         If Not tbsocios.EOF Then
            Set dbgridsocio.DataSource = tbsocios
            dbgridsocio.Visible = True
            dbgridsocio.SetFocus
         End If
      End If
   End If
End Sub

Private Sub verificatabela()
   On Error GoTo erro
   BancoSQL.Execute "create table rolsocio" + Trim(wnome) _
               & " (carntit character(1), dtvcto date, valor numeric, dias numeric)"
   GoTo continua
erro:
   BancoSQL.Execute "drop table rolsocio" + Trim(wnome)
   BancoSQL.Execute "create table rolsocio" + Trim(wnome) _
               & " (carntit character(1), dtvcto date, valor numeric, dias numeric)"
continua:
End Sub

Private Sub fechamenscarn()
   On Error GoTo sai
   tbmenscarn.Close
sai:
End Sub

Private Sub fechamensal()
   On Error GoTo sai
   tbmensal.Close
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

Private Sub fecharolsoc()
   On Error GoTo sai
   tbrolsoc.Close
sai:
End Sub

Private Sub fechadepend()
   On Error GoTo sai
   tbdepend.Close
sai:
End Sub

Private Sub fechasemcart()
   On Error GoTo sai
   tbsemcart.Close
sai:
End Sub

Private Sub fechasocios()
   On Error GoTo sai
   tbsocios.Close
sai:
End Sub

