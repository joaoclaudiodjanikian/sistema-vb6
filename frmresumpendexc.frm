VERSION 5.00
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form frmresumpendexc 
   ClientHeight    =   10590
   ClientLeft      =   390
   ClientTop       =   600
   ClientWidth     =   13545
   LinkTopic       =   "Form1"
   ScaleHeight     =   10590
   ScaleWidth      =   13545
   WindowState     =   2  'Maximized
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
      Left            =   4050
      Locked          =   -1  'True
      MaxLength       =   40
      TabIndex        =   1
      Top             =   1740
      Width           =   5490
   End
   Begin MSDataGridLib.DataGrid dbgridsocio 
      Height          =   3420
      Left            =   3645
      TabIndex        =   2
      Top             =   2070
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
      Left            =   2850
      TabIndex        =   3
      Top             =   6465
      Visible         =   0   'False
      Width           =   6645
      _ExtentX        =   11721
      _ExtentY        =   5080
      _Version        =   393216
      FixedCols       =   0
      Appearance      =   0
      _NumberOfBands  =   1
      _Band(0).Cols   =   2
   End
   Begin MSMask.MaskEdBox mskcodsocio 
      Height          =   300
      Left            =   2850
      TabIndex        =   0
      Top             =   1740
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
      Left            =   2835
      TabIndex        =   4
      Top             =   5820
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
      Left            =   4050
      TabIndex        =   7
      Top             =   1530
      Width           =   495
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
      Left            =   2850
      TabIndex        =   6
      Top             =   1530
      Width           =   600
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
      Left            =   2850
      TabIndex        =   5
      Top             =   5535
      Width           =   840
   End
   Begin VB.Image Image1 
      Height          =   10575
      Left            =   0
      Picture         =   "frmresumpendexc.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   13530
   End
End
Attribute VB_Name = "frmresumpendexc"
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
Dim i As Integer

Private Sub dbgridsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyReturn Then
      mskcodsocio.PromptInclude = False
      mskcodsocio = tbsocios!codsoc
      mskcodsocio.PromptInclude = True
      If Not IsNull(tbsocios!nome) Then txtnome = Trim(tbsocios!nome)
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
      End If
      flexbxbalc.Visible = False
      mskcodsocio.Mask = " -    "
      mskcodsocio.Mask = "#-####"
      txtnome = ""
      mskvalor = "            "
      mskvalor = ""
      mskcodsocio.SetFocus
      fecharolsoc
      BancoSQL.Execute "drop table rolsocio" + Trim(wnome)
   End If
End Sub

Private Sub mskcodsocio_KeyDown(KeyCode As Integer, Shift As Integer)
   Dim wvalor, wdias
   If KeyCode = vbKeyReturn And mskcodsocio <> " -    " Then
      mskcodsocio.PromptInclude = False
      fechasocios
      tbsocios.Open "select * from pesqdelsoccod ('" & mskcodsocio & "')", BancoSQL
      If Not tbsocios.EOF Then If Not IsNull(tbsocios!nome) Then txtnome = Trim(tbsocios!nome)
      On Error GoTo erro
      BancoSQL.Execute "create table rolsocio" + Trim(wnome) _
                  & " (carntit character(1), dtvcto date, valor numeric, dias numeric)"
      GoTo continua
erro:
      BancoSQL.Execute "drop table rolsocio" + Trim(wnome)
      BancoSQL.Execute "create table rolsocio" + Trim(wnome) _
                  & " (carntit character(1), dtvcto date, valor numeric, dias numeric)"
continua:
      fechamenscarn
      tbmenscarn.Open "select * from pesqdelmenscarncddtvvaz ('" & mskcodsocio & "')", BancoSQL
      fechadivida
      tbdivida.Open "select * from pesqdeldivcddtvvaz ('" & mskcodsocio & "')", BancoSQL
      fechamenstit
      tbmenstit.Open "select * from pesqdelmenstitcoddtvvaz ('" & mskcodsocio & "')", BancoSQL
      If Not tbmenscarn.EOF Or Not tbdivida.EOF Or Not tbmenstit.EOF Then
         fecharolsoc
         tbrolsoc.Open "select * from rolsocio" + Trim(wnome), BancoSQL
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
                  wvalor = Format(tbmenstit!Vlparc + (tbmenstit!Vlparc * (((CDate(Date) - tbmenstit!dtvenc) * tbmenstit!pctmult)) / 100), "##0.00")
                  wdias = CDate(Date) - tbmenstit!dtvenc
               Else
                  wvalor = Format(tbmenstit!Vlparc, "##0.00")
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
         flexbxbalc.ColWidth(0) = 1800
         flexbxbalc.ColWidth(1) = 1800
         flexbxbalc.ColWidth(2) = 1800
         flexbxbalc.ColWidth(3) = 1800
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
         End If
         flexbxbalc.Col = 0
         flexbxbalc.Row = 1
         flexbxbalc.SetFocus
      End If
   ElseIf KeyCode = vbKeyF1 Then
      mskcodsocio.Mask = "      "
      mskcodsocio.Mask = "#-####"
      txtnome = ""
      txtnome.Locked = False
      txtnome.SetFocus
   ElseIf KeyCode = vbKeyEscape Then
      Unload Me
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
         tbsocios.Open "select * from pesqdelsocnome ('" & txtnome & "')", BancoSQL
         If Not tbsocios.EOF Then
            Set dbgridsocio.DataSource = tbsocios
            dbgridsocio.Visible = True
            dbgridsocio.SetFocus
         End If
      End If
   End If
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

Private Sub fechasocios()
   On Error GoTo sai
   tbsocios.Close
sai:
End Sub


