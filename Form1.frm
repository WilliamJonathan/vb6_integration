VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   10470
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   17340
   LinkTopic       =   "Form1"
   ScaleHeight     =   10470
   ScaleWidth      =   17340
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox picFlutterContainer 
      BackColor       =   &H00E0E0E0&
      Height          =   10515
      Left            =   0
      ScaleHeight     =   10455
      ScaleWidth      =   17385
      TabIndex        =   0
      Top             =   0
      Width           =   17445
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Option Explicit
Private Const FLUTTER_EXE_PATH As String = "C:\teste\app_flutter.exe"
Private Sub Form_Load()
Me.Move (Screen.Width - Me.Width) \ 2, (Screen.Height - Me.Height) \ 2

'picFlutterContainer.Width = Me.ScaleWidth
'picFlutterContainer.Height = Me.ScaleHeight

On Error GoTo ErrorHandler

    Dim sucesso As Boolean

'    lblStatus.Caption = "Status: Inicializando Flutter..."
'    lblStatus.Refresh

    ' Iniciar Flutter com parâmetros do ERP
    sucesso = IniciarFlutterApp( _
        picFlutterContainer.hWnd, _
        FLUTTER_EXE_PATH, _
        "", _
        "", _
        "expedicao" _
    )

    If sucesso Then
'        lblStatus.Caption = "Status: " & ObterStatusFlutter()

        ' Habilitar controles
'        btnIniciar.Enabled = False
'        btnEnviarMensagem.Enabled = True
'        btnEnviarComando.Enabled = True
'        btnEncerrar.Enabled = True
'        txtUsuario.Enabled = False
'        txtEmpresa.Enabled = False

        ' Ativar watchdog
'        tmrWatchdog.Enabled = True

        ' Enviar mensagem inicial
        Sleep 200  ' Aguardar Flutter inicializar completamente
        EnviarComandoFlutter "init", "Conexão estabelecida com VB6"
    Else
'        lblStatus.Caption = "Status: Falha ao iniciar"
'        MsgBox "Não foi possível iniciar o Flutter." & vbCrLf & vbCrLf & _
'               "Verifique se o arquivo existe:" & vbCrLf & FLUTTER_EXE_PATH, _
'               vbExclamation, "App Flutter"
    End If

    Exit Sub

ErrorHandler:
'    lblStatus.Caption = "Status: Erro"
    MsgBox "Erro: " & Err.Description, vbCritical, "App Flutter"
End Sub

Private Sub Form_Resize()
    On Error Resume Next

    ' Redimensionar container Flutter
    If Me.WindowState <> vbMinimized Then
           picFlutterContainer.Left = 0
           picFlutterContainer.Top = 0
           picFlutterContainer.Width = Me.Width
           picFlutterContainer.Height = Me.Height
       
'           picFlutterContainer.Move 0, 0, Me.ScaleWidth, Me.ScaleHeight
      
'                                  Me.ScaleWidth -240, Me.ScaleHeight - (fraControles.Top + fraControles.Height + 240)

        ' Redimensionar Flutter se estiver ativo
        If FlutterEstaAtivo() Then
'            RedimensionarFlutter picFlutterContainer.ScaleWidth, picFlutterContainer.ScaleHeight
'            RedimensionarFlutter Me.Width, Me.Height
        End If
    End If
End Sub
