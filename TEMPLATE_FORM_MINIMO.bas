' ============================================================================
' TEMPLATE: Form VB6 Mínimo para Integração Flutter
' COPIE E COLE NO SEU FORM EXISTENTE
' ============================================================================

' ========================================
' DECLARAÇÕES (NO TOPO DO FORM)
' ========================================

Option Explicit

Private Const FLUTTER_EXE_PATH As String = "c:\projetos\flutetr\app_flutter.exe"

' ========================================
' CONTROLES NECESSÁRIOS
' ========================================

' No form designer, adicione:
' 1. PictureBox: Name = picFlutterContainer
'    - BorderStyle = 0 - None
'    - BackColor = &H00E0E0E0

' ========================================
' EVENTO: LOAD
' ========================================

Private Sub Form_Load()
    ' Iniciar Flutter automaticamente
    Call InicializarFlutter
End Sub

Private Sub InicializarFlutter()
    Dim sucesso As Boolean

    ' IMPORTANTE: Ajuste estas variáveis conforme seu ERP
    Dim usuarioAtual As String
    Dim empresaAtual As String

    usuarioAtual = "ADMIN"  ' TODO: Pegar do seu sistema
    empresaAtual = "01"     ' TODO: Pegar do seu sistema

    ' Iniciar Flutter
    sucesso = IniciarFlutterApp( _
        picFlutterContainer.hWnd, _
        FLUTTER_EXE_PATH, _
        usuarioAtual, _
        empresaAtual, _
        "expedicao" _
    )

    If Not sucesso Then
        MsgBox "Erro ao iniciar módulo Flutter", vbCritical, "App Flutter"
        Unload Me
    End If
End Sub

' ========================================
' EVENTO: RESIZE
' ========================================

Private Sub Form_Resize()
    On Error Resume Next

    If Me.WindowState <> vbMinimized Then
        ' Ajustar container (AJUSTE AS COORDENADAS CONFORME SEU LAYOUT)
        picFlutterContainer.Move 100, 500, Me.ScaleWidth - 200, Me.ScaleHeight - 600

        ' Redimensionar Flutter
        If FlutterEstaAtivo() Then
            RedimensionarFlutter picFlutterContainer.ScaleWidth, picFlutterContainer.ScaleHeight
        End If
    End If
End Sub

' ========================================
' EVENTO: UNLOAD
' ========================================

Private Sub Form_Unload(Cancel As Integer)
    ' SEMPRE encerrar Flutter ao fechar o form
    If FlutterEstaAtivo() Then
        EncerrarFlutter
    End If
End Sub

' ========================================
' EXEMPLO: ENVIAR DADOS PARA FLUTTER
' ========================================

Private Sub btnCarregarPedido_Click()
    ' Exemplo: Enviar número do pedido selecionado na grid

    If Not FlutterEstaAtivo() Then
        MsgBox "Flutter não está ativo", vbExclamation
        Exit Sub
    End If

    Dim pedNumero As String
    pedNumero = "12345"  ' TODO: Pegar da sua grid ou textbox

    ' Montar JSON
    Dim json As String
    json = "{""pedEmpresa"":""01"",""pedNumero"":""" & pedNumero & """}"

    ' Enviar comando
    EnviarComandoFlutter "carregarPedido", json
End Sub

' ========================================
' EXEMPLO: BOTÃO DE ATUALIZAÇÃO MANUAL
' ========================================

Private Sub btnAtualizarFlutter_Click()
    If FlutterEstaAtivo() Then
        EnviarMensagemFlutter "Atualização manual disparada"
    Else
        MsgBox "Flutter não está ativo", vbExclamation
    End If
End Sub

' ========================================
' FIM DO TEMPLATE
' ========================================
