Attribute VB_Name = "Module1"
Option Explicit

Public Declare Function GetProfileString Lib "kernel32.dll" Alias "GetProfileStringA" (ByVal lpAppName As String, ByVal lpKeyName As String, ByVal lpDefault As String, ByVal lpReturnedString As String, ByVal nSize As Long) As Long

Public Declare Function IniciaPorta Lib "MP2032.DLL" (ByVal Porta As String) As Integer

Public Declare Function BematechTX Lib "MP2032.DLL" (ByVal comando As String) As Integer

Public Declare Function ComandoTX Lib "MP2032.DLL" (ByVal BufTrans As String, ByVal Flag As Integer) As Integer

Public Declare Function CaracterGrafico Lib "MP2032.DLL" (ByVal BufTrans As String, ByVal TamBufTrans As Integer) As Integer

Public Declare Function Le_Status Lib "MP2032.DLL" () As Integer

Public Declare Function AutenticaDoc Lib "MP2032.DLL" (ByVal texto As String, ByVal tempo As Integer) As Integer

Public Declare Function DocumentInserted Lib "MP2032.DLL" () As Integer

Public Declare Function FechaPorta Lib "MP2032.DLL" () As Integer

Public Declare Function Le_Status_Gaveta Lib "MP2032.DLL" () As Integer

Public Declare Function ConfiguraTamanhoExtrato Lib "MP2032.DLL" (ByVal NumeroLinhas As Integer) As Integer

Public Declare Function HabilitaExtratoLongo Lib "MP2032.DLL" (ByVal Flag As Integer) As Integer

Public Declare Function HabilitaEsperaImpressao Lib "MP2032.DLL" (ByVal Flag As Integer) As Integer

Public Declare Function EsperaImpressao Lib "MP2032.DLL" () As Integer

Public Declare Function ConfiguraModeloImpressora Lib "MP2032.DLL" (ByVal ModeloImpressora As Integer) As Integer

Public Declare Function AcionaGuilhotina Lib "MP2032.DLL" (ByVal Modo As Integer) As Integer

Public Declare Function FormataTX Lib "MP2032.DLL" (ByVal BufTrans As String, ByVal TpoLtra As Integer, ByVal Italic As Integer, ByVal Sublin As Integer, ByVal Expand As Integer, ByVal Enfat As Integer) As Integer

Public Declare Function HabilitaPresenterRetratil Lib "MP2032.DLL" (ByVal iFlag As Integer) As Integer

Public Declare Function ProgramaPresenterRetratil Lib "MP2032.DLL" (ByVal iTempo As Integer) As Integer

Public Declare Function VerificaPapelPresenter Lib "MP2032.DLL" () As Integer


' FunÁ„o para ConfiguraÁ„o dos CÛdigos de Barras

Public Declare Function ConfiguraCodigoBarras Lib "MP2032.DLL" (ByVal Altura As Integer, ByVal Largura As Integer, ByVal PosicaoCaracteres As Integer, ByVal Fonte As Integer, ByVal Margem As Integer) As Integer

 

' FunÁıes para impress„o dos cÛdigos de barras

Public Declare Function ImprimeCodigoBarrasUPCA Lib "MP2032.DLL" (ByVal Codigo As String) As Integer

Public Declare Function ImprimeCodigoBarrasUPCE Lib "MP2032.DLL" (ByVal Codigo As String) As Integer

Public Declare Function ImprimeCodigoBarrasEAN13 Lib "MP2032.DLL" (ByVal Codigo As String) As Integer

Public Declare Function ImprimeCodigoBarrasEAN8 Lib "MP2032.DLL" (ByVal Codigo As String) As Integer

Public Declare Function ImprimeCodigoBarrasCODE39 Lib "MP2032.DLL" (ByVal Codigo As String) As Integer

Public Declare Function ImprimeCodigoBarrasCODE93 Lib "MP2032.DLL" (ByVal Codigo As String) As Integer

Public Declare Function ImprimeCodigoBarrasCODE128 Lib "MP2032.DLL" (ByVal Codigo As String) As Integer

Public Declare Function ImprimeCodigoBarrasITF Lib "MP2032.DLL" (ByVal Codigo As String) As Integer

Public Declare Function ImprimeCodigoBarrasCODABAR Lib "MP2032.DLL" (ByVal Codigo As String) As Integer

Public Declare Function ImprimeCodigoBarrasISBN Lib "MP2032.DLL" (ByVal Codigo As String) As Integer

Public Declare Function ImprimeCodigoBarrasMSI Lib "MP2032.DLL" (ByVal Codigo As String) As Integer

Public Declare Function ImprimeCodigoBarrasPLESSEY Lib "MP2032.DLL" (ByVal Codigo As String) As Integer

Public Declare Function ImprimeCodigoBarrasPDF417 Lib "MP2032.DLL" (ByVal NivelCorrecaoErros As Integer, ByVal Altura As Integer, ByVal Largura As Integer, ByVal Colunas As Integer, ByVal Codigo As String) As Integer

Public retorno As Integer
Global conexao As String
Global conexao1 As String
Global bdcountry As Database
Global BancoSQL As New ADODB.Connection
Global BancoSQL1 As New ADODB.Connection
Global texto As String * 12
Global texto1 As String * 2
Global wcpf As Boolean
Global vtexconv As Variant, vtexconv1 As Variant, vtexconv2 As Variant, vtexconv3 As Variant
Global wdata As Date
Global wcodtit, wcodsoc As Double
Global pendente As Boolean, erro As Boolean, wsemcart As Boolean
Global wtres As Boolean, entrei As Boolean
Global wsenha As String * 12, wnome As String * 40
Dim tbmensal As New ADODB.Recordset
Dim tbmenstitu As New ADODB.Recordset
Dim i As Integer
Public Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Public Function abrearq()
   conexao = "PROVIDER=MSDASQL.1; DRIVER={PostgreSQL UNICODE}; DATABASE=clube; SERVER=192.168.0.114;PORT=5432; UID=postgres; ByteaAsLongVarBinary=1"
   'conexao = "PROVIDER=MSDASQL.1; DRIVER={PostgreSQL UNICODE}; DATABASE=clube; SERVER=localhost;PORT=5432; UID=postgres; ByteaAsLongVarBinary=1"
   'conexao = "PROVIDER=MSDASQL.1; DRIVER={PostgreSQL UNICODE}; DATABASE=clube; SERVER=26.195.224.235;PORT=5432; UID=postgres; ByteaAsLongVarBinary=1"
   BancoSQL.ConnectionTimeout = 30
   BancoSQL.CursorLocation = adUseClient
   BancoSQL.Open conexao
End Function

Public Function extenso(val)
   i = Len(val)
   If val = 1 Then
      texto = "um"
   ElseIf val = 2 Then
      texto = "dois"
   ElseIf val = 3 Then
      texto = "trÍs"
   ElseIf val = 4 Then
      texto = "quatro"
   ElseIf val = 5 Then
      texto = "cinco"
   ElseIf val = 6 Then
      texto = "seis"
   ElseIf val = 7 Then
      texto = "sete"
   ElseIf val = 8 Then
      texto = "oito"
   ElseIf val = 9 Then
      texto = "nove"
   ElseIf val = 10 Then
      texto = "dez"
   ElseIf val = 11 Then
      texto = "onze"
   ElseIf val = 12 Then
      texto = "doze"
   ElseIf val = 13 Then
      texto = "treze"
   ElseIf val = 14 Then
      texto = "quatorze"
   ElseIf val = 15 Then
      texto = "quinze"
   ElseIf val = 16 Then
      texto = "dezesseis"
   ElseIf val = 17 Then
      texto = "dezessete"
   ElseIf val = 18 Then
      texto = "dezoito"
   ElseIf val = 19 Then
      texto = "dezenove"
   ElseIf val = 20 Then
      texto = "vinte"
   ElseIf val = 21 Then
      texto = "vinte e um"
   ElseIf val = 22 Then
      texto = "vinte e dois"
   ElseIf val = 23 Then
      texto = "vinte e trÍs"
   ElseIf val = 24 Then
      texto = "vinte e quatro"
   ElseIf val = 25 Then
      texto = "vinte e cinco"
   ElseIf val = 26 Then
      texto = "vinte e seis"
   ElseIf val = 27 Then
      texto = "vinte e sete"
   ElseIf val = 28 Then
      texto = "vinte e oito"
   ElseIf val = 29 Then
      texto = "vinte e nove"
   ElseIf val = 30 Then
      texto = "trinta"
   ElseIf val = 31 Then
      texto = "trinta e um"
   End If
End Function
Public Function mes(mes1)
   If mes1 = 1 Then
      texto = "janeiro"
   ElseIf mes1 = 2 Then
      texto = "fevereiro"
   ElseIf mes1 = 3 Then
      texto = "marÁo"
   ElseIf mes1 = 4 Then
      texto = "abril"
   ElseIf mes1 = 5 Then
      texto = "maio"
   ElseIf mes1 = 6 Then
      texto = "junho"
   ElseIf mes1 = 7 Then
      texto = "julho"
   ElseIf mes1 = 8 Then
      texto = "agosto"
   ElseIf mes1 = 9 Then
      texto = "setembro"
   ElseIf mes1 = 10 Then
      texto = "outubro"
   ElseIf mes1 = 11 Then
      texto = "novembro"
   ElseIf mes1 = 12 Then
      texto = "dezembro"
   End If
End Function

Function removeacentos(texto As String)
   Dim variavel, varpar, vcod, vpos, c
   variavel = texto
   
   varpar = "¡¬√«… ÕŒ”‘’⁄‹€·‚„ÁÈÍÌÓÛÙı˙¸˚"
   vcod = "AAACEEIIOOOUUUaaaceeiiooouuu"
   
   For c = 1 To Len(variavel)
      vpos = InStr(1, varpar, Mid(variavel, c, 1))
      If vpos <> 0 Then
         vtexconv = vtexconv + Mid(vcod, val(vpos), 1)
      Else
         vtexconv = vtexconv + Mid(variavel, c, 1)
      End If
   Next
End Function

Function arrumatexto(texto As String)
   Dim variavel, varpar, vpos, c
   variavel = texto
   varpar = "#<%&"
   For c = 1 To Len(variavel)
      vpos = InStr(1, varpar, Mid(variavel, c, 1))
      If vpos <> 0 Then
         fechamensal
         tbmensal.Open "select * from pesqmenscoddtr ('" & wcodtit & "', '" & Format(wdata, "yyyy/mm/dd") & "')", BancoSQL
         If Not tbmensal.EOF Then
            If texto1 = "15" Then
               If vpos = 1 Then
                  vtexconv1 = vtexconv1 + Format(tbmensal!vlr_desc * 0.5, "##0.00")
               ElseIf vpos = 2 Then
                  vtexconv1 = vtexconv1 + Format((tbmensal!vlr_desc * 0.5), "##0.00")
               ElseIf vpos = 3 Then
                  vtexconv1 = vtexconv1 + Format(tbmensal!vlr_norm * 0.5, "##0.00")
               ElseIf vpos = 4 Then
                  vtexconv1 = vtexconv1 + Format((tbmensal!vlr_norm * 0.5), "##0.00")
               End If
            Else
               If vpos = 1 Then
                  vtexconv1 = vtexconv1 + Format(tbmensal!vlr_desc, "##0.00")
               ElseIf vpos = 2 Then
                  vtexconv1 = vtexconv1 + Format(tbmensal!vlr_desc, "##0.00")
               ElseIf vpos = 3 Then
                  vtexconv1 = vtexconv1 + Format(tbmensal!vlr_norm, "##0.00")
               ElseIf vpos = 4 Then
                  vtexconv1 = vtexconv1 + Format(tbmensal!vlr_norm, "##0.00")
               End If
            End If
         End If
      Else
         vtexconv1 = vtexconv1 + Mid(variavel, c, 1)
      End If
   Next
End Function

Function removeacentos1(texto As String)
   Dim variavel, varpar, vcod, vpos, c
   variavel = texto
   
   varpar = "¡¬√«… ÕŒ”‘’⁄‹€·‚„ÁÈÍÌÓÛÙı˙¸˚"
   vcod = "AAACEEIIOOOUUUaaaceeiiooouuu"
   
   For c = 1 To Len(variavel)
      vpos = InStr(1, varpar, Mid(variavel, c, 1))
      If vpos <> 0 Then
         vtexconv1 = vtexconv1 + Mid(vcod, val(vpos), 1)
      Else
         vtexconv1 = vtexconv1 + Mid(variavel, c, 1)
      End If
   Next
End Function

Function removeacentos2(texto As String)
   Dim variavel, varpar, vcod, vpos, c
   variavel = texto
   
   varpar = "¡¬√«… ÕŒ”‘’⁄‹€·‚„ÁÈÍÌÓÛÙı˙¸˚"
   vcod = "AAACEEIIOOOUUUaaaceeiiooouuu"
   
   For c = 1 To Len(variavel)
      vpos = InStr(1, varpar, Mid(variavel, c, 1))
      If vpos <> 0 Then
         vtexconv2 = vtexconv2 + Mid(vcod, val(vpos), 1)
      Else
         vtexconv2 = vtexconv2 + Mid(variavel, c, 1)
      End If
   Next
End Function
Function removeacentos3(texto As String)
   Dim variavel, varpar, vcod, vpos, c
   variavel = texto
   
   varpar = "¡¬√«… ÕŒ”‘’⁄‹€·‚„ÁÈÍÌÓÛÙı˙¸˚"
   vcod = "AAACEEIIOOOUUUaaaceeiiooouuu"
   
   For c = 1 To Len(variavel)
      vpos = InStr(1, varpar, Mid(variavel, c, 1))
      If vpos <> 0 Then
         vtexconv3 = vtexconv3 + Mid(vcod, val(vpos), 1)
      Else
         vtexconv3 = vtexconv3 + Mid(variavel, c, 1)
      End If
   Next
End Function

Function arrumatexto1(texto As String)
   Dim variavel, varpar, vpos, c
   variavel = texto
   varpar = "#<%&"
   For c = 1 To Len(variavel)
      vpos = InStr(1, varpar, Mid(variavel, c, 1))
      If vpos <> 0 Then
         fechamenstitu
         tbmenstitu.Open "select * from pesqmenstitcodsocdtv ('" & wcodtit & "', '" & Format(wdata, "yyyy/mm/dd") & "')", BancoSQL
         If Not tbmenstitu.EOF Then
            If vpos = 1 Then
               vtexconv1 = vtexconv1 + Format(tbmenstitu!vlparc, "##0.00")
            ElseIf vpos = 2 Then
               vtexconv1 = vtexconv1 + Format(tbmenstitu!vlparc, "##0.00")
            ElseIf vpos = 3 Then
               vtexconv1 = vtexconv1 + Format(tbmenstitu!vlparc, "##0.00")
            ElseIf vpos = 4 Then
               vtexconv1 = vtexconv1 + Format(tbmenstitu!vlparc, "##0.00")
            End If
         End If
      Else
         vtexconv1 = vtexconv1 + Mid(variavel, c, 1)
      End If
   Next
End Function
Function arrumatexto2(texto As String)
   Dim variavel, varpar, vpos, c
   variavel = texto
   varpar = "#<%&"
   For c = 1 To Len(variavel)
      vpos = InStr(1, varpar, Mid(variavel, c, 1))
      If vpos <> 0 Then
         fechamenstitu
         tbmenstitu.Open "select * from pesqdivcodsocdtv ('" & wcodtit & "', '" & Format(wdata, "yyyy/mm/dd") & "')", BancoSQL
         If Not tbmenstitu.EOF Then
            If vpos = 1 Then
               vtexconv1 = vtexconv1 + Format(tbmenstitu!Valor, "##0.00")
            ElseIf vpos = 2 Then
               vtexconv1 = vtexconv1 + Format(tbmenstitu!Valor, "##0.00")
            ElseIf vpos = 3 Then
               vtexconv1 = vtexconv1 + Format(tbmenstitu!Valor, "##0.00")
            ElseIf vpos = 4 Then
               vtexconv1 = vtexconv1 + Format(tbmenstitu!Valor, "##0.00")
            End If
         End If
      Else
         vtexconv1 = vtexconv1 + Mid(variavel, c, 1)
      End If
   Next
End Function

Function verificaerro()
   Select Case Err.Number
       Case 0: 'exclusao ou alteraÁ„o foi um sucesso
           erro = False
       Case Else
           erro = True
   End Select
End Function


Public Function EncryptINI$(Strg$, Password$)
   Dim b$, S$, i As Integer, j As Integer
   Dim A1 As Integer, A2 As Integer, A3 As Integer, P$
   j = 1
   For i = 1 To Len(Password$)
     P$ = P$ & Asc(Mid$(Password$, i, 1))
   Next
    
   For i = 1 To Len(Strg$)
     A1 = Asc(Mid$(P$, j, 1))
     j = j + 1: If j > Len(P$) Then j = 1
     A2 = Asc(Mid$(Strg$, i, 1))
     A3 = A1 Xor A2
     b$ = Hex$(A3)
     If Len(b$) < 2 Then b$ = "0" + b$
     S$ = S$ + b$
   Next
   EncryptINI$ = S$
End Function

Public Function Crypt(texti, salasana) As String
  Dim T, x1, sana, TT, G, crypted
  On Error Resume Next
  For T = 1 To Len(salasana)
      sana = Asc(Mid(salasana, T, 1))
      x1 = x1 + sana
  Next
  x1 = Int((x1 * 0.1) / 6)
  salasana = x1
  G = 0
  For TT = 1 To Len(texti)
      sana = Asc(Mid(texti, TT, 1))
      G = G + 1
      If G = 6 Then G = 0
      x1 = 0
      If G = 0 Then x1 = sana - (salasana - 2)
      If G = 1 Then x1 = sana + (salasana - 5)
      If G = 2 Then x1 = sana - (salasana - 4)
      If G = 3 Then x1 = sana + (salasana - 2)
      If G = 4 Then x1 = sana - (salasana - 3)
      If G = 5 Then x1 = sana + (salasana - 5)
      x1 = x1 + G
      crypted = crypted & Chr(x1)
  Next
  Crypt = crypted
End Function

Public Function GetDefaultPrinter() As Printer
    Dim strBuffer As String * 254
    Dim iRetValue As Long
    Dim strDefaultPrinterInfo As String
    Dim tblDefaultPrinterInfo() As String
    Dim objPrinter As Printer
    ' Retreive current default printer information
    iRetValue = GetProfileString("windows", "device", ",,,", strBuffer, 254)
    strDefaultPrinterInfo = Left(strBuffer, InStr(strBuffer, Chr(0)) - 1)
    tblDefaultPrinterInfo = Split(strDefaultPrinterInfo, ",")
    For Each objPrinter In Printers
        If objPrinter.DeviceName = tblDefaultPrinterInfo(0) Then
            ' Default printer found !
            Exit For
        End If
    Next
    ' If not found, return nothing
    If objPrinter.DeviceName <> tblDefaultPrinterInfo(0) Then
        Set objPrinter = Nothing
    End If
    Set GetDefaultPrinter = objPrinter
End Function

Function validarcpf(cpf As String)
   Dim i, a, n1, n2 As Integer
   For a = 0 To 1
      n1 = 0
      For i = 1 To 9 + a
          n1 = n1 + val(Mid(cpf, i, 1)) * (11 + a - i)
      Next
      n2 = 11 - (n1 - (Int(n1 / 11) * 11))
      If n2 = 10 Or n2 = 11 Then n2 = 0
      If n2 = val(Mid(cpf, 10 + a, 1)) Then
         wcpf = True
      Else
         wcpf = False
      End If
   Next
End Function

Function validarcnpj(CNPJ As String)
    Dim RecebeCNPJ, Numero(14), soma, resultado1, resultado2
    Numero(1) = CInt(Mid(CNPJ, 1, 1))
    Numero(2) = CInt(Mid(CNPJ, 2, 1))
    Numero(3) = CInt(Mid(CNPJ, 3, 1))
    Numero(4) = CInt(Mid(CNPJ, 4, 1))
    Numero(5) = CInt(Mid(CNPJ, 5, 1))
    Numero(6) = CInt(Mid(CNPJ, 6, 1))
    Numero(7) = CInt(Mid(CNPJ, 7, 1))
    Numero(8) = CInt(Mid(CNPJ, 8, 1))
    Numero(9) = CInt(Mid(CNPJ, 9, 1))
    Numero(10) = CInt(Mid(CNPJ, 10, 1))
    Numero(11) = CInt(Mid(CNPJ, 11, 1))
    Numero(12) = CInt(Mid(CNPJ, 12, 1))
    Numero(13) = CInt(Mid(CNPJ, 13, 1))
    Numero(14) = CInt(Mid(CNPJ, 14, 1))
    soma = Numero(1) * 5 + Numero(2) * 4 + Numero(3) * 3 + Numero(4) * 2 + Numero(5) * 9 + Numero(6) * 8 + Numero(7) * 7 + Numero(8) * 6 + Numero(9) * 5 + Numero(10) * 4 + Numero(11) * 3 + Numero(12) * 2
    soma = soma - (11 * (Int(soma / 11)))
    If soma = 0 Or soma = 1 Then
        resultado1 = 0
    Else
        resultado1 = 11 - soma
    End If
    If resultado1 = Numero(13) Then
        soma = Numero(1) * 6 + Numero(2) * 5 + Numero(3) * 4 + Numero(4) * 3 + Numero(5) * 2 + Numero(6) * 9 + Numero(7) * 8 + Numero(8) * 7 + Numero(9) * 6 + Numero(10) * 5 + Numero(11) * 4 + Numero(12) * 3 + Numero(13) * 2
        soma = soma - (11 * (Int(soma / 11)))
        If soma = 0 Or soma = 1 Then
            resultado2 = 0
        Else
            resultado2 = 11 - soma
        End If
        If resultado2 = Numero(14) Then
            wcpf = True
        Else
            wcpf = False
        End If
    Else
        wcpf = False
    End If
End Function

Private Sub fechamensal()
   On Error GoTo sai
   tbmensal.Close
sai:
End Sub

Private Sub fechamenstitu()
   On Error GoTo sai
   tbmenstitu.Close
sai:
End Sub
