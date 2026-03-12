VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Object = "{248DD890-BB45-11CF-9ABC-0080C7E7B78D}#1.0#0"; "MSWINSCK.OCX"
Begin VB.Form frmliberacatraca 
   Caption         =   "LIBERAÇÃO DA CATRACA"
   ClientHeight    =   7020
   ClientLeft      =   5445
   ClientTop       =   2145
   ClientWidth     =   9570
   LinkTopic       =   "Form1"
   ScaleHeight     =   7020
   ScaleWidth      =   9570
   WindowState     =   1  'Minimized
   Begin VB.CommandButton cmdfechar 
      Caption         =   "&Fechar"
      Height          =   570
      Left            =   870
      TabIndex        =   6
      Top             =   5625
      Width           =   1215
   End
   Begin VB.CommandButton cmdlibcat1 
      Caption         =   "LIBERAR CATRACA 1  ENTRADA"
      Height          =   615
      Left            =   3060
      TabIndex        =   5
      Top             =   4230
      Width           =   1740
   End
   Begin VB.CommandButton cmdlibcat1sai 
      Caption         =   "LIBERAR CATRACA 1 SAÍDA"
      Height          =   615
      Left            =   4890
      TabIndex        =   4
      Top             =   4230
      Width           =   1740
   End
   Begin VB.CommandButton cmdlibcatent2 
      Caption         =   "LIBERAR CATRACA 2  ENTRADA"
      Height          =   615
      Left            =   3060
      TabIndex        =   3
      Top             =   5010
      Width           =   1740
   End
   Begin VB.CommandButton cmdlibcatsai2 
      Caption         =   "LIBERAR CATRACA 2 SAÍDA"
      Height          =   615
      Left            =   4890
      TabIndex        =   2
      Top             =   5010
      Width           =   1740
   End
   Begin VB.Frame Frame2 
      Caption         =   "Log"
      Height          =   3810
      Left            =   960
      TabIndex        =   1
      Top             =   225
      Width           =   8055
      Begin RichTextLib.RichTextBox rchLog 
         Height          =   3435
         Left            =   120
         TabIndex        =   0
         Top             =   240
         Width           =   7815
         _ExtentX        =   13785
         _ExtentY        =   6059
         _Version        =   393217
         BackColor       =   15780518
         BorderStyle     =   0
         Enabled         =   -1  'True
         ScrollBars      =   2
         TextRTF         =   $"frmliberacatraca.frx":0000
      End
   End
   Begin MSWinsockLib.Winsock cliente 
      Index           =   0
      Left            =   840
      Top             =   7725
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
      RemoteHost      =   "0"
   End
   Begin MSWinsockLib.Winsock sskServer 
      Left            =   360
      Top             =   7725
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   393216
      LocalPort       =   4556
   End
End
Attribute VB_Name = "frmliberacatraca"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim reg As SRegistro
Dim sucesso As Boolean

Dim numrel As Byte
Dim funcao As Byte
Dim matricula As String
Dim datahora As Date
Dim Flag As SFlagRegistro
Dim saida As Boolean
Dim masterlib As Boolean
Dim funcaolib As Boolean
Dim acessoneg As Boolean
Dim fentrada As SFonteEntrada
Dim tnegado As STipoNegado
Dim tbsocios As New ADODB.Recordset
Dim tbmenscarn As New ADODB.Recordset
Dim tbdivida As New ADODB.Recordset
Dim tbmenstit As New ADODB.Recordset
Dim WithEvents mykernel As Kernel7x.Alternativo
Attribute mykernel.VB_VarHelpID = -1
Dim newindex As Long
Dim Mensagem As String
Dim tempo As Byte
Dim Acesso As SAcessoOnline
Dim registro As SRegistro

Private Sub Form_Load()
  Set mykernel = New Kernel7x.Alternativo
  newindex = mykernel.AdicionaCardTcpIp("192.168.0.122", "", 3000, False, cmcOnOff)
  abrearq
End Sub

Private Sub fechasocios()
   On Error GoTo sai
   tbsocios.Close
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

Private Function GetRegistro(ByVal index As Long, ByVal online As Boolean) As SRegistro
 
   Call mykernel.RegistroOn(index, numrel, funcao, matricula, datahora, Flag, _
     saida, masterlib, funcaolib, acessoneg, fentrada, tnegado)
       
   reg.datahora = datahora
   reg.Flag = Flag
   reg.funcao = funcao
   reg.matricula = matricula
   reg.NumeroRelogio = numrel
   reg.Tipo.AcessoNegado = acessoneg
   reg.Tipo.FonteEntrada = fentrada
   reg.Tipo.FuncaoLiberou = funcaolib
   reg.Tipo.MasterLiberou = masterlib
   reg.Tipo.saida = saida
   reg.Tipo.TipoNegado = tnegado
   GetRegistro = reg
   rchLog.Text = datahora + " " + Flag + " " + funcao + " " + matricula

End Function

Private Sub mykernel_OnRegistro(ByVal pThreadIndex As Long)
   rchLog.Text = rchLog.Text + "Passou o cartão"
   registro = GetRegistro(pThreadIndex, True)
   If saida = True Then
      Acesso = canLibSaida
      Mensagem = "LIB SAIDA"
      tempo = 2
      Call mykernel.RespostaOn(pThreadIndex, Acesso, Mensagem, tempo)
   Else
      rchLog.Text = rchLog.Text + registro.matricula
      fechasocios
      tbsocios.Open "select * from pesqsoccod ('" & Mid(registro.matricula, 16, 5) & "')", BancoSQL
      If Not tbsocios.EOF Then
         fechamenscarn
         tbmenscarn.Open "select * from pesqmenscarncddtvdt ('" & Mid(registro.matricula, 16, 5) & "', '" & Format(Date, "yyyymm") & "')", BancoSQL
         fechadivida
         tbdivida.Open "select * from pesqdivcddtvdt ('" & Mid(registro.matricula, 16, 5) & "', '" & Format(Date, "yyyymm") & "')", BancoSQL
         fechamenstit
         tbmenstit.Open "select * from pesqmenstitcoddtvmdt ('" & Mid(registro.matricula, 16, 5) & "', '" & Format(Date, "yyyymm") & "')", BancoSQL
         If Not tbmenscarn.EOF Or Not tbdivida.EOF Or Not tbmenstit.EOF Then
            Acesso = canNegado
            Mensagem = "SECRETARIA"
            tempo = 2
            Call mykernel.RespostaOn(pThreadIndex, Acesso, Mensagem, tempo)
         Else
            Acesso = canLibEntrada
            Mensagem = "LIB ENTRADA"
            tempo = 2
            Call mykernel.RespostaOn(pThreadIndex, Acesso, Mensagem, tempo)
         End If
      Else
         fechasocios
         tbsocios.Open "select * from pesqsoccod ('" & Mid(registro.matricula, 15, 5) & "')", BancoSQL
         If Not tbsocios.EOF Then
            fechamenscarn
            tbmenscarn.Open "select * from pesqmenscarncddtvdt ('" & Mid(registro.matricula, 15, 5) & "', '" & Format(Date, "yyyymm") & "')", BancoSQL
            fechadivida
            tbdivida.Open "select * from pesqdivcddtvdt ('" & Mid(registro.matricula, 15, 5) & "', '" & Format(Date, "yyyymm") & "')", BancoSQL
            fechamenstit
            tbmenstit.Open "select * from pesqmenstitcoddtvmdt ('" & Mid(registro.matricula, 15, 5) & "', '" & Format(Date, "yyyymm") & "')", BancoSQL
            If Not tbmenscarn.EOF Or Not tbdivida.EOF Or Not tbmenstit.EOF Then
               Acesso = canNegado
               Mensagem = "SECRETARIA"
               tempo = 2
               Call mykernel.RespostaOn(pThreadIndex, Acesso, Mensagem, tempo)
            Else
               Acesso = canLibEntrada
               Mensagem = "LIB ENTRADA"
               tempo = 2
               Call mykernel.RespostaOn(pThreadIndex, Acesso, Mensagem, tempo)
            End If
         Else
            MsgBox "Este cartão está inválido, não cadastrado como sócio", , "Atenção"
            Acesso = canNegado
            Mensagem = "SECRETARIA"
            tempo = 2
            Call mykernel.RespostaOn(pThreadIndex, Acesso, Mensagem, tempo)
         End If
      End If
   End If
End Sub

