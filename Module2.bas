Attribute VB_Name = "Module2"
Option Explicit

' ---- Referências necessárias ----
' Vá em: Project > References e marque:
'  - Microsoft XML, v6.0
'  - Microsoft Scripting Runtime
'  - Microsoft WinHTTP Services, version 5.1

Private Const CLIENT_ID As String = "SEU_CLIENT_ID_AQUI"
Private Const CLIENT_SECRET As String = "SEU_CLIENT_SECRET_AQUI"
Private Const BASE_URL As String = "https://trust.santander.com.br"
Private Const API_PIX_URL As String = "https://api.santander.com.br/pix/cobv/v2/"

' Caminho da imagem a ser salva
Private Const CAMINHO_QRCODE As String = "C:\temp\qrcode_pix.png"

' ===============================================================
' ========== FUNÇÃO PRINCIPAL PARA GERAR QR CODE PIX ============
' ===============================================================
Public Sub GerarQrCodeSantander(ByVal txid As String)

    Dim token As String
    Dim payloadPix As String
    Dim sucesso As Boolean

    ' 1?? Obter token OAuth2
    token = ObterAccessToken()
    If Len(token) = 0 Then
        MsgBox "Erro ao obter token de autenticação!", vbCritical
        Exit Sub
    End If

    ' 2?? Consultar cobrança PIX pelo TXID
    payloadPix = ConsultarPixPorTxid(token, txid)
    If Len(payloadPix) = 0 Then
        MsgBox "Não foi possível obter o payload PIX para o TXID: " & txid, vbCritical
        Exit Sub
    End If

    ' 3?? Gerar imagem do QR Code localmente
    sucesso = GerarImagemQRCode(payloadPix, CAMINHO_QRCODE)
    If sucesso Then
        MsgBox "QR Code gerado com sucesso em:" & vbCrLf & CAMINHO_QRCODE, vbInformation
    Else
        MsgBox "Erro ao gerar imagem do QR Code!", vbCritical
    End If

End Sub

' ===============================================================
' ========== 1?? AUTENTICAÇÃO - OBTÉM ACCESS TOKEN ===============
' ===============================================================
Private Function ObterAccessToken() As String
    On Error GoTo falha

    Dim http As Object
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    Dim body As String
    body = "grant_type=client_credentials&scope=pix.read"

    http.Open "POST", BASE_URL & "/as/token.oauth2", False
    http.SetRequestHeader "Content-Type", "application/x-www-form-urlencoded"
    http.SetCredentials CLIENT_ID, CLIENT_SECRET, 0
    http.Send body

    If http.Status = 200 Then
        Dim json As String
        json = http.ResponseText
        ObterAccessToken = ExtrairJsonValor(json, "access_token")
    Else
        Debug.Print "Erro token HTTP: " & http.Status & " - " & http.ResponseText
    End If

    Exit Function

falha:
    Debug.Print "Falha ao autenticar: " & Err.Description
End Function

' ===============================================================
' ========== 2?? CONSULTA COBRANÇA PIX PELO TXID =================
' ===============================================================
Private Function ConsultarPixPorTxid(ByVal token As String, ByVal txid As String) As String
    On Error GoTo falha

    Dim http As Object
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")

    Dim url As String
    url = API_PIX_URL & txid

    http.Open "GET", url, False
    http.SetRequestHeader "Authorization", "Bearer " & token
    http.SetRequestHeader "Accept", "application/json"
    http.Send

    If http.Status = 200 Then
        Dim json As String
        json = http.ResponseText
        ConsultarPixPorTxid = ExtrairJsonValor(json, "pixCopiaECola")
    Else
        Debug.Print "Erro consulta PIX HTTP: " & http.Status & " - " & http.ResponseText
    End If

    Exit Function

falha:
    Debug.Print "Falha ao consultar PIX: " & Err.Description
End Function

' ===============================================================
' ========== 3?? GERAÇÃO DA IMAGEM DO QR CODE ====================
' ===============================================================
Private Function GerarImagemQRCode(ByVal conteudo As String, ByVal caminhoArquivo As String) As Boolean
    On Error GoTo falha

    Dim http As Object
    Set http = CreateObject("MSXML2.XMLHTTP")

    Dim url As String
    url = "https://api.qrserver.com/v1/create-qr-code/?size=300x300&data=" & URLEncode(conteudo)

    http.Open "GET", url, False
    http.Send

    If http.Status = 200 Then
        Dim stream As Object
        Set stream = CreateObject("ADODB.Stream")
        stream.Type = 1
        stream.Open
        stream.Write http.responseBody
        stream.SaveToFile caminhoArquivo, 2
        stream.Close
        GerarImagemQRCode = True
    End If

    Exit Function

falha:
    Debug.Print "Erro ao gerar QRCode: " & Err.Description
    GerarImagemQRCode = False
End Function

' ===============================================================
' ========== FUNÇÕES AUXILIARES =================================
' ===============================================================
Private Function ExtrairJsonValor(ByVal json As String, ByVal chave As String) As String
    Dim posIni As Long, posFim As Long
    posIni = InStr(json, """" & chave & """:")
    If posIni = 0 Then Exit Function
    posIni = InStr(posIni, json, """") + 1
    posFim = InStr(posIni, json, """")
    ExtrairJsonValor = Mid$(json, posIni, posFim - posIni)
End Function

Private Function URLEncode(ByVal sText As String) As String
    Dim i As Long, sOut As String, sChar As String
    For i = 1 To Len(sText)
        sChar = Mid$(sText, i, 1)
        Select Case Asc(sChar)
            Case 48 To 57, 65 To 90, 97 To 122
                sOut = sOut & sChar
            Case Else
                sOut = sOut & "%" & Hex(Asc(sChar))
        End Select
    Next
    URLEncode = sOut
End Function

