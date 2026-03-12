VERSION 5.00
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmpendcob 
   ClientHeight    =   3915
   ClientLeft      =   3090
   ClientTop       =   2835
   ClientWidth     =   6585
   LinkTopic       =   "Form1"
   ScaleHeight     =   3915
   ScaleWidth      =   6585
   Begin MSComDlg.CommonDialog comdial 
      Left            =   825
      Top             =   3960
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin MSMask.MaskEdBox mskdtref 
      Height          =   300
      Left            =   2490
      TabIndex        =   0
      Top             =   1740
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
   Begin VB.Label Label1 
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
      Left            =   2490
      TabIndex        =   1
      Top             =   1530
      Width           =   1335
   End
   Begin VB.Image Image1 
      Height          =   3915
      Left            =   0
      Picture         =   "frmpendcob.frx":0000
      Stretch         =   -1  'True
      Top             =   0
      Width           =   6585
   End
End
Attribute VB_Name = "frmpendcob"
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
Dim tbrol As New ADODB.Recordset
Dim wcodsoc, wtotal, wqt, wtotsoc, wtotger, wqtger As Double
Dim wqtcod, wmes As Integer
Dim mudou As String * 1
Dim j

Private Sub Form_Activate()
   frmmenu.statusmenu.Panels(3) = "RELATÓRIO DE SÓCIOS PENDENTES"
End Sub

Private Sub mskdtref_KeyDown(KeyCode As Integer, Shift As Integer)
   Dim pgi, pgf, nrocp, i
   If KeyCode = vbKeyReturn And IsDate(mskdtref) Then
      BancoSQL.Execute "create table rolsoc" + Trim(wnome) _
                  & " (codsoc numeric, dtvcto1 date, valor1 numeric, dtvcto2 date, valor2 numeric, dtvcto3 date, valor3 numeric, dtvcto4 date, valor4 numeric, dtvcto5 date, valor5 numeric, dtvcto6 date, valor6 numeric, dtvcto7 date, valor7 numeric, dtvcto8 date, valor8 numeric, dtvcto9 date, valor9 numeric, dtvcto10 date, valor10 numeric, dtvcto11 date, valor11 numeric, dtvcto12 date, valor12 numeric, tipo1 character (1), tipo2 character (1), tipo3 character (1), tipo4 character (1), tipo5 character (1), tipo6 character (1), tipo7 character (1), tipo8 character (1), tipo9 character (1), tipo10 character (1), tipo11 character (1), tipo12 character (1))"
      BancoSQL.Execute "create table rol" + Trim(wnome) _
                  & " (codsoc numeric, dtvcto date, valor numeric, tipo character (1))"
      fechamenscarn
      tbmenscarn.Open "select * from pesqmenscarndtv ('" & Format(CDate(mskdtref), "yyyy/mm/dd") & "')", BancoSQL
      fechadivida
      tbdivida.Open "select * from pesqdivdtv ('" & Format(CDate(mskdtref), "yyyy/mm/dd") & "')", BancoSQL
      fechamenstit
      tbmenstit.Open "select * from pesqmenstitdtv ('" & Format(CDate(mskdtref), "yyyy/mm/dd") & "')", BancoSQL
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
            & "'" & Format(tbmenstit!dtvenc, "yyyy/mm/dd") & "', '" & Replace(CDbl(tbmenstit!vlparc), ",", ".") & "', 'T')"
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
               BancoSQL.Execute "insert into rolsoc" + Trim(wnome) _
                              & "(codsoc, dtvcto1, valor1, tipo1) values ('" & tbrol!codsoc & "', " _
                              & "'" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', '" & Replace(tbrol!Valor, ",", ".") & "', '" & tbrol!Tipo & "')"
            Else
               With tbrolsoc
                  If IsNull(!dtvcto2) Then
                     BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                              & " set dtvcto2 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "valor2 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                              & "tipo2 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto3) Then
                     BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                              & " set dtvcto3 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "valor3 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                              & "tipo3 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto4) Then
                     BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                              & " set dtvcto4 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "valor4 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                              & "tipo4 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto5) Then
                     BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                              & " set dtvcto5 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "valor5 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                              & "tipo5 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto6) Then
                     BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                              & " set dtvcto6 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "valor6 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                              & "tipo6 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto7) Then
                     BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                              & " set dtvcto7 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "valor7 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                              & "tipo7 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto8) Then
                     BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                              & " set dtvcto8 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "valor8 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                              & "tipo8 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto9) Then
                     BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                              & " set dtvcto9 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "valor9 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                              & "tipo9 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto10) Then
                     BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                              & " set dtvcto10 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "valor10 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                              & "tipo10 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto11) Then
                     BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                              & " set dtvcto11 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "valor11 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                              & "tipo11 = '" & tbrol!Tipo & "' " _
                              & "where codsoc = " & tbrol!codsoc & ""
                  ElseIf IsNull(!dtvcto12) Then
                     BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                              & " set dtvcto12 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                              & "valor12 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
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
                  & "from rolsoc" + Trim(wnome), BancoSQL
      If Not tbrolsoc.EOF Then
         j = 0
         For i = 1 To 1
            tbrolsoc.MoveFirst
            'Open "lpt1:" For Output As #1
            'Open "pendcob.txt" For Output As #1
            'Print #1, Chr(27) + "C" + Chr(66)
            'Print #1, Chr(18)
            Printer.FontName = "Courier New"
            Printer.FontSize = 12
            Do
               If j = 0 Or j = 3 Then
                  If j = 3 Then Printer.NewPage: j = 0
                  cabecalho
               End If
               fechasocio
               tbsocio.Open "select * from pesqsoccod ('" & tbrolsoc!codsoc & "')", BancoSQL
               vtexconv = ""
               If Not IsNull(tbsocio!nome) Then removeacentos (Trim(tbsocio!nome))
               Printer.Print "SOCIO: " + Format(tbrolsoc!codsoc, "#-####") + " " + vtexconv
               vtexconv = ""
               vtexconv1 = ""
               If Not IsNull(tbsocio!cidade) Then removeacentos (Trim(tbsocio!cidade))
               If Not IsNull(tbsocio!bairro) Then removeacentos1 (Trim(tbsocio!bairro))
               Printer.Print "CIDADE: " + vtexconv; Tab(45); "BAIRRO: " + vtexconv1
               vtexconv = ""
               vtexconv1 = ""
               If Not IsNull(tbsocio!endereco) Then removeacentos (tbsocio!endereco)
               Printer.Print "ENDERECO: " + vtexconv
               Printer.Print
               Printer.Print "Mes(es) em atraso: " + IIf(Not IsNull(tbrolsoc!dtvcto1), Format(tbrolsoc!dtvcto1, "mm/yyyy") + " ", "") _
                         + IIf(Not IsNull(tbrolsoc!dtvcto2), Format(tbrolsoc!dtvcto2, "mm/yyyy") + " ", "") _
                         + IIf(Not IsNull(tbrolsoc!dtvcto3), Format(tbrolsoc!dtvcto3, "mm/yyyy") + " ", "") _
                         + IIf(Not IsNull(tbrolsoc!dtvcto4), Format(tbrolsoc!dtvcto4, "mm/yyyy") + " ", "") _
                         + IIf(Not IsNull(tbrolsoc!dtvcto5), Format(tbrolsoc!dtvcto5, "mm/yyyy") + " ", "") _
                         + IIf(Not IsNull(tbrolsoc!dtvcto6), Format(tbrolsoc!dtvcto6, "mm/yyyy"), "")
               wtotal = 0
               calculames
               Printer.Print
               Printer.Print "Valor a pagar: " + Format(wtotal, "#,##0.00")
               Printer.Print
               Printer.Print "Observacao: _______________________________________________________________"
               Printer.Print
               Printer.Print "            _______________________________________________________________"
               Printer.Print
               Printer.Print
               Printer.Print "Data visita: ___/___/_____          Assinatura: ___________________________"
               Printer.Print
               Printer.Print "------------------------------------------------------------------------------"
               j = j + 1
               tbrolsoc.MoveNext
            Loop Until tbrolsoc.EOF
            Printer.EndDoc
         Next
      End If
trataerro:
      fecharolsoc
      fecharol
      BancoSQL.Execute "drop table rolsoc" + Trim(wnome)
      BancoSQL.Execute "drop table rol" + Trim(wnome)
   ElseIf KeyCode = vbKeyF1 Then
      mskdtref = Format(mskdtref, "dd/mm/yyyy")
      BancoSQL.Execute "create table rolsoc" + Trim(wnome) _
                  & " (codsoc numeric, dtvcto1 date, valor1 numeric, dtvcto2 date, valor2 numeric, dtvcto3 date, valor3 numeric, dtvcto4 date, valor4 numeric, dtvcto5 date, valor5 numeric, dtvcto6 date, valor6 numeric, tipo1 text(1), tipo2 text(1), tipo3 text(1), tipo4 text(1), tipo5 text(1), tipo6 text(1))"
      BancoSQL.Execute "create table rol" + Trim(wnome) _
                  & " (codsoc numeric, dtvcto date, valor numeric, tipo text(1))"
      fechamenscarn
      tbmenscarn.Open "select * from pesqmenscarndtvigual ('" & Format(CDate(mskdtref), "yyyymm") & "')", BancoSQL
      fechadivida
      tbdivida.Open "select * from pesqdivdtvctoigual ('" & Format(CDate(mskdtref), "yyyymm") & "')", BancoSQL
      fechamenstit
      tbmenstit.Open "select * from pesqmenstitdtvigual ('" & Format(CDate(mskdtref), "yyyymm") & "')", BancoSQL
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
            & "'" & Format(tbmenstit!dtvenc, "yyyy/mm/dd") & "', '" & Replace(CDbl(tbmenstit!vlparc), ",", ".") & "', 'T')"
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
               BancoSQL.Execute "insert into rolsoc" + Trim(wnome) _
                              & "(codsoc, dtvcto1, valor1, tipo1) values ('" & tbrol!codsoc & "', " _
                              & "'" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', '" & Replace(tbrol!Valor, ",", ".") & "', '" & tbrol!Tipo & "')"
            Else
               With tbrolsoc
                  If IsNull(!dtvcto6) Then
                     If IsNull(!dtvcto2) Then
                        BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                 & " set dtvcto2 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                 & "valor2 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                                 & "tipo2 = '" & tbrol!Tipo & "' " _
                                 & "where codsoc = " & tbrol!codsoc & ""
                     ElseIf IsNull(!dtvcto3) Then
                        BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                 & " set dtvcto3 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                 & "valor3 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                                 & "tipo3 = '" & tbrol!Tipo & "' " _
                                 & "where codsoc = " & tbrol!codsoc & ""
                     ElseIf IsNull(!dtvcto4) Then
                        BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                 & " set dtvcto4 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                 & "valor4 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                                 & "tipo4 = '" & tbrol!Tipo & "' " _
                                 & "where codsoc = " & tbrol!codsoc & ""
                     ElseIf IsNull(!dtvcto5) Then
                        BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                 & " set dtvcto5 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                 & "valor5 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                                 & "tipo5 = '" & tbrol!Tipo & "' " _
                                 & "where codsoc = " & tbrol!codsoc & ""
                     ElseIf IsNull(!dtvcto6) Then
                        BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                 & " set dtvcto6 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                 & "valor6 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                                 & "tipo6 = '" & tbrol!Tipo & "' " _
                                 & "where codsoc = " & tbrol!codsoc & ""
                     End If
                  Else
                     tbrolsoc.MoveNext
                     If tbrolsoc.EOF Then
                        BancoSQL.Execute "insert into rolsoc" + Trim(wnome) _
                                       & "(codsoc, dtvcto1, valor1, tipo1) values ('" & tbrol!codsoc & "', " _
                                       & "'" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', '" & Replace(tbrol!Valor, ",", ".") & "', '" & tbrol!Tipo & "')"
                     Else
                        With tbrolsoc
                           If IsNull(!dtvcto6) Then
                              If IsNull(!dtvcto2) Then
                                 BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                          & " set dtvcto2 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                          & "valor2 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                                          & "tipo2 = '" & tbrol!Tipo & "' " _
                                          & "where codsoc = " & tbrol!codsoc & ""
                              ElseIf IsNull(!dtvcto3) Then
                                 BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                          & " set dtvcto3 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                          & "valor3 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                                          & "tipo3 = '" & tbrol!Tipo & "' " _
                                          & "where codsoc = " & tbrol!codsoc & ""
                              ElseIf IsNull(!dtvcto4) Then
                                 BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                          & " set dtvcto4 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                          & "valor4 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                                          & "tipo4 = '" & tbrol!Tipo & "' " _
                                          & "where codsoc = " & tbrol!codsoc & ""
                              ElseIf IsNull(!dtvcto5) Then
                                 BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                          & " set dtvcto5 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                          & "valor5 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                                          & "tipo5 = '" & tbrol!Tipo & "' " _
                                          & "where codsoc = " & tbrol!codsoc & ""
                              ElseIf IsNull(!dtvcto6) Then
                                 BancoSQL.Execute "update rolsoc" + Trim(wnome) _
                                          & " set dtvcto6 = '" & Format(tbrol!dtvcto, "yyyy/mm/dd") & "', " _
                                          & "valor6 = '" & Replace(tbrol!Valor, ",", ".") & "', " _
                                          & "tipo6 = '" & tbrol!Tipo & "' " _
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
                  & "from rolsoc" + Trim(wnome), BancoSQL
      If Not tbrolsoc.EOF Then
         'comdial.CancelError = True
         'On Error GoTo trataerro1
         'comdial.ShowPrinter
         'pgi = comdial.FromPage
         'pgf = comdial.ToPage
         'nrocp = comdial.Copies
         j = 3
         For i = 1 To 1
            tbrolsoc.MoveFirst
            Printer.FontName = "Courier New"
            Printer.FontSize = 12
            Do
               If j = 3 Then
                  Printer.Print Chr(12)
                  j = 0
                  cabecalho
               End If
               fechasocio
               tbsocio.Open "select * from pesqsoccod ('" & tbrolsoc!codsoc & "')", BancoSQL
               vtexconv = ""
               If Not IsNull(tbsocio!nome) Then removeacentos (tbsocio!nome)
               Printer.Print "SOCIO: " + Format(tbrolsoc!codsoc, "#-####") + " " + Trim(vtexconv)
               vtexconv = ""
               vtexconv1 = ""
               If Not IsNull(tbsocio!cidade) Then removeacentos (tbsocio!cidade)
               If Not IsNull(tbsocio!bairro) Then removeacentos1 (tbsocio!bairro)
               Printer.Print "CIDADE: " + Trim(vtexconv); Tab(45); "BAIRRO: " + Trim(vtexconv1)
               vtexconv = ""
               vtexconv1 = ""
               If Not IsNull(tbsocio!endereco) Then removeacentos (tbsocio!endereco)
               Printer.Print "ENDERECO: " + Trim(vtexconv)
               Printer.Print
               Printer.Print "Mes(es) em atraso: " + IIf(Not IsNull(tbrolsoc!dtvcto1), Format(tbrolsoc!dtvcto1, "mm/yyyy") + " ", "") _
                         + IIf(Not IsNull(tbrolsoc!dtvcto2), Format(tbrolsoc!dtvcto2, "mm/yyyy") + " ", "") _
                         + IIf(Not IsNull(tbrolsoc!dtvcto3), Format(tbrolsoc!dtvcto3, "mm/yyyy") + " ", "") _
                         + IIf(Not IsNull(tbrolsoc!dtvcto4), Format(tbrolsoc!dtvcto4, "mm/yyyy") + " ", "") _
                         + IIf(Not IsNull(tbrolsoc!dtvcto5), Format(tbrolsoc!dtvcto5, "mm/yyyy") + " ", "") _
                         + IIf(Not IsNull(tbrolsoc!dtvcto6), Format(tbrolsoc!dtvcto6, "mm/yyyy"), "")
               wtotal = 0
               calculames
               Printer.Print
               Printer.Print "Valor a pagar: " + Format(wtotal, "#,##0.00")
               Printer.Print
               Printer.Print "Observacao: _______________________________________________________________"
               Printer.Print
               Printer.Print "            _______________________________________________________________"
               Printer.Print
               Printer.Print
               Printer.Print "Data visita: ___/___/_____          Assinatura: ___________________________"
               Printer.Print
               Printer.Print "------------------------------------------------------------------------------"
               j = j + 1
               tbrolsoc.MoveNext
            Loop Until tbrolsoc.EOF
            Printer.EndDoc
         Next
      End If
trataerro1:
      fecharolsoc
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

Private Sub calculaC()
   If wmes = 1 Then
      If Not IsNull(tbrolsoc!dtvcto1) Then
         fechamensal
         tbmensal.Open "select * from pesqmenscodamdtr ('" & Mid(tbsocio!codsoc, 1, 1) & "', " _
                     & "'" & Format(tbrolsoc!dtvcto1, "yyyymm") & "')", BancoSQL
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
         tbmensal.Open "select * from pesqmenscodamdtr ('" & Mid(tbsocio!codsoc, 1, 1) & "', " _
                     & "'" & Format(tbrolsoc!dtvcto2, "yyyymm") & "')", BancoSQL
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
         tbmensal.Open "select * from pesqmenscodamdtr ('" & Mid(tbsocio!codsoc, 1, 1) & "', " _
                     & "'" & Format(tbrolsoc!dtvcto3, "yyyymm") & "')", BancoSQL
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
         tbmensal.Open "select * from pesqmenscodamdtr ('" & Mid(tbsocio!codsoc, 1, 1) & "', " _
                     & "'" & Format(tbrolsoc!dtvcto4, "yyyymm") & "')", BancoSQL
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
         tbmensal.Open "select * from pesqmenscodamdtr ('" & Mid(tbsocio!codsoc, 1, 1) & "', " _
                     & "'" & Format(tbrolsoc!dtvcto5, "yyyymm") & "')", BancoSQL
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
         tbmensal.Open "select * from pesqmenscodamdtr ('" & Mid(tbsocio!codsoc, 1, 1) & "', " _
                     & "'" & Format(tbrolsoc!dtvcto6, "yyyymm") & "')", BancoSQL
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
         tbmenstit.Open "select * from pesqmenstitamdtv ('" & tbsocio!codsoc & "', " _
                              & "'" & Format(tbrolsoc!dtvcto1, "yyyymm") & "')", BancoSQL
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
         tbmenstit.Open "select * from pesqmenstitamdtv ('" & tbsocio!codsoc & "', " _
                              & "'" & Format(tbrolsoc!dtvcto2, "yyyymm") & "')", BancoSQL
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
         tbmenstit.Open "select * from pesqmenstitamdtv ('" & tbsocio!codsoc & "', " _
                              & "'" & Format(tbrolsoc!dtvcto3, "yyyymm") & "')", BancoSQL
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
         tbmenstit.Open "select * from pesqmenstitamdtv ('" & tbsocio!codsoc & "', " _
                              & "'" & Format(tbrolsoc!dtvcto4, "yyyymm") & "')", BancoSQL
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
         tbmenstit.Open "select * from pesqmenstitamdtv ('" & tbsocio!codsoc & "', " _
                              & "'" & Format(tbrolsoc!dtvcto5, "yyyymm") & "')", BancoSQL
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
         tbmenstit.Open "select * from pesqmenstitamdtv ('" & tbsocio!codsoc & "', " _
                              & "'" & Format(tbrolsoc!dtvcto6, "yyyymm") & "')", BancoSQL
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
         tbdivida.Open "select * from pesqdivamdtv ('" & tbsocio!codsoc & "', " _
                     & "'" & Format(tbrolsoc!dtvcto1, "yyyymm") & "')", BancoSQL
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
         tbdivida.Open "select * from pesqdivamdtv ('" & tbsocio!codsoc & "', " _
                     & "'" & Format(tbrolsoc!dtvcto2, "yyyymm") & "')", BancoSQL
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
         tbdivida.Open "select * from pesqdivamdtv ('" & tbsocio!codsoc & "', " _
                     & "'" & Format(tbrolsoc!dtvcto3, "yyyymm") & "')", BancoSQL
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
         tbdivida.Open "select * from pesqdivamdtv ('" & tbsocio!codsoc & "', " _
                     & "'" & Format(tbrolsoc!dtvcto4, "yyyymm") & "')", BancoSQL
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
         tbdivida.Open "select * from pesqdivamdtv ('" & tbsocio!codsoc & "', " _
                     & "'" & Format(tbrolsoc!dtvcto5, "yyyymm") & "')", BancoSQL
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
         tbdivida.Open "select * from pesqdivamdtv ('" & tbsocio!codsoc & "', " _
                     & "'" & Format(tbrolsoc!dtvcto6, "yyyymm") & "')", BancoSQL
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
   Printer.Print "------------------------------------------------------------------------------"
   Printer.Print "|                                                                            |"
   Printer.Print "|                * * *  L I N S  C O U N T R Y  C L U B  * * *               |"
   Printer.Print "|                                                                            |"
   Printer.Print "------------------------------------------------------------------------------"
   Printer.Print "|                                                                            |"
   Printer.Print "|               Relatorio de socios pendentes - Data ref: " + Format(mskdtref, "dd/mm/yyyy"); Tab(78); "|"
   Printer.Print "|"; Tab(78); "|"
   Printer.Print "| " + "Data: " + Format(Now, "dd/mm/yyyy"); Tab(60); "Hora: " + Format(Time, "hh:mm:ss"); Tab(78); "|"
   Printer.Print "|"; Tab(78); "|"
   Printer.Print "|                                                                            |"
   Printer.Print "------------------------------------------------------------------------------"
End Sub

Private Sub calculames()
   If Not IsNull(tbrolsoc!dtvcto1) Then
      If tbrolsoc!tipo1 = "C" Then
         wmes = 1
         calculaC
      ElseIf tbrolsoc!tipo1 = "T" Then
         wmes = 1
         calculaT
      ElseIf tbrolsoc!tipo1 = "D" Then
         wmes = 1
         calculaD
      End If
   End If
   If Not IsNull(tbrolsoc!dtvcto2) Then
      If tbrolsoc!tipo2 = "C" Then
         wmes = 2
         calculaC
      ElseIf tbrolsoc!tipo2 = "T" Then
         wmes = 2
         calculaT
      ElseIf tbrolsoc!tipo2 = "D" Then
         wmes = 2
         calculaD
      End If
   End If
   If Not IsNull(tbrolsoc!dtvcto3) Then
      If tbrolsoc!tipo3 = "C" Then
         wmes = 3
         calculaC
      ElseIf tbrolsoc!tipo3 = "T" Then
         wmes = 3
         calculaT
      ElseIf tbrolsoc!tipo3 = "D" Then
         wmes = 3
         calculaD
      End If
   End If
   If Not IsNull(tbrolsoc!dtvcto4) Then
      If tbrolsoc!tipo4 = "C" Then
         wmes = 4
         calculaC
      ElseIf tbrolsoc!tipo4 = "T" Then
         wmes = 4
         calculaT
      ElseIf tbrolsoc!tipo4 = "D" Then
         wmes = 4
         calculaD
      End If
   End If
   If Not IsNull(tbrolsoc!dtvcto5) Then
      If tbrolsoc!tipo5 = "C" Then
         wmes = 5
         calculaC
      ElseIf tbrolsoc!tipo5 = "T" Then
         wmes = 5
         calculaT
      ElseIf tbrolsoc!tipo5 = "D" Then
         wmes = 5
         calculaD
      End If
   End If
   If Not IsNull(tbrolsoc!dtvcto6) Then
      If tbrolsoc!tipo6 = "C" Then
         wmes = 6
         calculaC
      ElseIf tbrolsoc!tipo6 = "T" Then
         wmes = 6
         calculaT
      ElseIf tbrolsoc!tipo6 = "D" Then
         wmes = 6
         calculaD
      End If
   End If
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
