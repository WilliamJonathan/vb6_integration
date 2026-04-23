' ============================================================================
' ARQUIVO: SNIPPETS_UTEIS.bas
' DESCRIÇÃO: Snippets de código para casos de uso comuns
' ============================================================================

' ============================================================================
' SNIPPET 1: INTEGRAÇÃO BÁSICA EM UM FORM EXISTENTE
' ============================================================================

' Cole este código em qualquer form do seu ERP VB6:

Option Explicit

Private Sub Form_Load()
    ' Configurar container para Flutter
    picFlutterContainer.BorderStyle = 0
    picFlutterContainer.BackColor = &H00E0E0E0

    ' Iniciar Flutter automaticamente
    Dim exePath As String
    exePath = App.Path & "\modules\app_flutter.exe"

    If IniciarFlutterApp(picFlutterContainer.hWnd, exePath, "ADMIN", "01", "expedicao") Then
        ' Sucesso
    Else
        MsgBox "Erro ao iniciar Flutter", vbCritical
        Unload Me
    End If
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    If Me.WindowState <> vbMinimized And FlutterEstaAtivo() Then
        picFlutterContainer.Move 100, 500, Me.ScaleWidth - 200, Me.ScaleHeight - 600
        RedimensionarFlutter picFlutterContainer.ScaleWidth, picFlutterContainer.ScaleHeight
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If FlutterEstaAtivo() Then EncerrarFlutter
End Sub

' ============================================================================
' SNIPPET 2: ENVIAR DADOS DE PEDIDO PARA FLUTTER
' ============================================================================

Private Sub btnCarregarPedido_Click()
    Dim json As String

    ' Montar JSON manualmente
    json = "{" & _
           """pedEmpresa"":""" & txtEmpresa.Text & """," & _
           """pedNumero"":""" & txtPedido.Text & """," & _
           """pedCliente"":""" & Replace(txtCliente.Text, """", "\""") & """," & _
           """pedData"":""" & Format(dtpData.Value, "yyyy-mm-dd") & """," & _
           """pedTotal"":" & Replace(txtTotal.Text, ",", ".") & _
           "}"

    EnviarComandoFlutter "carregarPedido", json
End Sub

' ============================================================================
' SNIPPET 3: FUNÇÃO AUXILIAR PARA CONSTRUIR JSON (SIMPLES)
' ============================================================================

Public Function ConstruirJSON(ParamArray pares() As Variant) As String
    ' Uso: ConstruirJSON("chave1", "valor1", "chave2", 123, "chave3", "valor3")

    Dim i As Long
    Dim resultado As String
    Dim valor As String

    resultado = "{"

    For i = LBound(pares) To UBound(pares) Step 2
        If i > LBound(pares) Then resultado = resultado & ","

        ' Chave
        resultado = resultado & """" & CStr(pares(i)) & """:"

        ' Valor (detectar tipo)
        If IsNumeric(pares(i + 1)) Then
            resultado = resultado & CStr(pares(i + 1))
        Else
            valor = Replace(CStr(pares(i + 1)), """", "\""")
            resultado = resultado & """" & valor & """"
        End If
    Next i

    resultado = resultado & "}"
    ConstruirJSON = resultado
End Function

' Exemplo de uso:
Private Sub btnExemplo_Click()
    Dim json As String
    json = ConstruirJSON("pedEmpresa", "01", "pedNumero", "12345", "pedTotal", 1500.5)
    ' Resultado: {"pedEmpresa":"01","pedNumero":"12345","pedTotal":1500.5}

    EnviarComandoFlutter "carregarPedido", json
End Sub

' ============================================================================
' SNIPPET 4: WATCHDOG PARA MONITORAR FLUTTER (TIMER)
' ============================================================================

' Adicione um Timer (tmrFlutterWatchdog) com Interval=2000 (2 segundos)

Private Sub tmrFlutterWatchdog_Timer()
    Static ultimoStatus As Boolean
    Dim statusAtual As Boolean

    statusAtual = FlutterEstaAtivo()

    ' Detectar mudança de estado
    If statusAtual <> ultimoStatus Then
        If Not statusAtual Then
            ' Flutter morreu
            tmrFlutterWatchdog.Enabled = False
            MsgBox "Módulo Flutter encerrou inesperadamente!", vbCritical
            ' Opcional: Tentar reiniciar
            ' Call IniciarFlutterApp(...)
        End If
        ultimoStatus = statusAtual
    End If
End Sub

' ============================================================================
' SNIPPET 5: CARREGAR FLUTTER APENAS QUANDO NECESSÁRIO (LAZY LOADING)
' ============================================================================

Private m_FlutterCarregado As Boolean

Private Sub IniciarFlutterSeNecessario()
    If m_FlutterCarregado Then Exit Sub

    Dim exePath As String
    exePath = App.Path & "\modules\app_flutter.exe"

    If IniciarFlutterApp(picFlutterContainer.hWnd, exePath, "ADMIN", "01", "expedicao") Then
        m_FlutterCarregado = True
    Else
        MsgBox "Erro ao iniciar Flutter", vbCritical
    End If
End Sub

Private Sub TabStrip1_Click()
    ' Carregar Flutter apenas quando usuário clicar na aba "Expedição"
    If TabStrip1.SelectedItem.Index = 3 Then  ' Aba "Expedição"
        IniciarFlutterSeNecessario
    End If
End Sub

' ============================================================================
' SNIPPET 6: PASSAR MÚLTIPLOS PARÂMETROS DO ERP PARA FLUTTER
' ============================================================================

Private Sub InicializarFlutterComContextoCompleto()
    Dim exePath As String
    Dim argumentos As String

    exePath = App.Path & "\modules\app_flutter.exe"

    ' Construir argumentos adicionais
    argumentos = "--apiUrl ""http://meu-host:8000/api/v1/"" "
    argumentos = argumentos & " --token """ & gTokenAuth & """"
    argumentos = argumentos & " --idioma ""pt-BR"""
    argumentos = argumentos & " --tema ""dark"""

    ' Usar parâmetro opcional 'argumentos' da função
    Dim sucesso As Boolean
    sucesso = IniciarFlutterApp( _
        picFlutterContainer.hWnd, _
        exePath, _
        gUsuarioLogado, _
        gEmpresaSelecionada, _
        "expedicao" _
    )

    ' Nota: Para usar 'argumentos', modifique a assinatura de IniciarFlutterApp em modFlutterHost.bas
    ' Adicionando: Optional ByVal argumentosExtras As String = ""
End Sub

' ============================================================================
' SNIPPET 7: DEBOUNCE PARA FORM_RESIZE (EVITAR LAG)
' ============================================================================

Private m_UltimoResize As Long

Private Sub Form_Resize()
    On Error Resume Next

    ' Salvar timestamp
    m_UltimoResize = GetTickCount()

    ' Aguardar 200ms antes de redimensionar (usar Timer)
    tmrResizeDebounce.Enabled = False
    tmrResizeDebounce.Interval = 200
    tmrResizeDebounce.Enabled = True
End Sub

Private Sub tmrResizeDebounce_Timer()
    tmrResizeDebounce.Enabled = False

    ' Verificar se não houve novo resize nos últimos 200ms
    If GetTickCount() - m_UltimoResize < 200 Then Exit Sub

    ' Redimensionar Flutter
    If Me.WindowState <> vbMinimized And FlutterEstaAtivo() Then
        picFlutterContainer.Move 100, 500, Me.ScaleWidth - 200, Me.ScaleHeight - 600
        RedimensionarFlutter picFlutterContainer.ScaleWidth, picFlutterContainer.ScaleHeight
    End If
End Sub

' Adicione esta declaração no topo do módulo:
Private Declare Function GetTickCount Lib "kernel32" () As Long

' ============================================================================
' SNIPPET 8: ENVIAR NOTIFICAÇÃO PARA FLUTTER
' ============================================================================

Public Sub NotificarFlutter(ByVal tipo As String, ByVal mensagem As String)
    ' tipo: "sucesso", "erro", "aviso", "info"

    Dim json As String
    json = "{""tipo"":""" & tipo & """,""mensagem"":""" & Replace(mensagem, """", "\""") & """}"

    EnviarComandoFlutter "notificacao", json
End Sub

' Exemplo de uso:
Private Sub btnSalvar_Click()
    ' ... código de salvamento ...

    If salvouComSucesso Then
        NotificarFlutter "sucesso", "Pedido salvo com sucesso!"
    Else
        NotificarFlutter "erro", "Erro ao salvar pedido: " & Err.Description
    End If
End Sub

' ============================================================================
' SNIPPET 9: CLASSE WRAPPER PARA FLUTTER (OPCIONAL - ORIENTAÇÃO A OBJETOS)
' ============================================================================

' Crie uma nova classe: clsFlutterHost.cls

Option Explicit

Private m_Hwnd As Long
Private m_Carregado As Boolean

Public Property Get Carregado() As Boolean
    Carregado = m_Carregado
End Property

Public Function Iniciar(ByVal parentHwnd As Long, ByVal exePath As String, _
                        ByVal usuario As String, ByVal empresa As String) As Boolean

    If m_Carregado Then
        Iniciar = True
        Exit Function
    End If

    m_Hwnd = parentHwnd

    If IniciarFlutterApp(m_Hwnd, exePath, usuario, empresa, "expedicao") Then
        m_Carregado = True
        Iniciar = True
    Else
        Iniciar = False
    End If
End Function

Public Sub EnviarComando(ByVal acao As String, ByVal dados As String)
    If Not m_Carregado Then Exit Sub
    EnviarComandoFlutter acao, dados
End Sub

Public Sub Redimensionar(ByVal largura As Long, ByVal altura As Long)
    If Not m_Carregado Then Exit Sub
    RedimensionarFlutter largura, altura
End Sub

Public Sub Encerrar()
    If m_Carregado Then
        EncerrarFlutter
        m_Carregado = False
    End If
End Sub

Private Sub Class_Terminate()
    Call Encerrar
End Sub

' Uso no form:
Private m_Flutter As clsFlutterHost

Private Sub Form_Load()
    Set m_Flutter = New clsFlutterHost
    m_Flutter.Iniciar picFlutterContainer.hWnd, App.Path & "\modules\app_flutter.exe", "ADMIN", "01"
End Sub

Private Sub btnCarregarPedido_Click()
    m_Flutter.EnviarComando "carregarPedido", "{""pedNumero"":""12345""}"
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set m_Flutter = Nothing  ' Chama Class_Terminate automaticamente
End Sub

' ============================================================================
' SNIPPET 10: TRATAMENTO DE ERRO ROBUSTO
' ============================================================================

Public Function IniciarFlutterComRetry(ByVal parentHwnd As Long, ByVal exePath As String, _
                                        ByVal usuario As String, ByVal empresa As String, _
                                        Optional ByVal maxTentativas As Integer = 3) As Boolean

    Dim tentativa As Integer
    Dim sucesso As Boolean

    For tentativa = 1 To maxTentativas
        sucesso = IniciarFlutterApp(parentHwnd, exePath, usuario, empresa, "expedicao")

        If sucesso Then
            IniciarFlutterComRetry = True
            Exit Function
        End If

        If tentativa < maxTentativas Then
            ' Aguardar antes de tentar novamente
            Dim resposta As VbMsgBoxResult
            resposta = MsgBox("Falha ao iniciar Flutter. Tentativa " & tentativa & " de " & maxTentativas & vbCrLf & vbCrLf & _
                              "Tentar novamente?", vbRetryCancel + vbExclamation, "App Flutter")

            If resposta = vbCancel Then
                IniciarFlutterComRetry = False
                Exit Function
            End If

            Sleep 1000  ' Aguardar 1 segundo
        End If
    Next tentativa

    MsgBox "Não foi possível iniciar o Flutter após " & maxTentativas & " tentativas.", vbCritical, "App Flutter"
    IniciarFlutterComRetry = False
End Function

' ============================================================================
' SNIPPET 11: LOG DE MENSAGENS (DEBUG)
' ============================================================================

Public Sub LogMensagemFlutter(ByVal mensagem As String)
    ' Útil para depuração - registra todas as mensagens enviadas

    Dim arquivo As Integer
    Dim caminhoLog As String

    caminhoLog = App.Path & "\logs\flutter_ipc.log"

    On Error Resume Next

    arquivo = FreeFile
    Open caminhoLog For Append As #arquivo
    Print #arquivo, Format(Now, "yyyy-mm-dd hh:nn:ss") & " | " & mensagem
    Close #arquivo

    ' Enviar mensagem
    EnviarMensagemFlutter mensagem
End Sub

' ============================================================================
' SNIPPET 12: VERIFICAR SE EXECUTÁVEL FLUTTER EXISTE
' ============================================================================

Public Function ValidarInstalacaoFlutter(ByVal exePath As String) As Boolean
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")

    ' Verificar executável
    If Not fso.FileExists(exePath) Then
        MsgBox "Executável não encontrado:" & vbCrLf & exePath, vbCritical, "App Flutter"
        ValidarInstalacaoFlutter = False
        Exit Function
    End If

    ' Verificar DLL principal
    Dim pastaFlutter As String
    pastaFlutter = fso.GetParentFolderName(exePath)

    If Not fso.FileExists(pastaFlutter & "\flutter_windows.dll") Then
        MsgBox "Arquivo flutter_windows.dll não encontrado!" & vbCrLf & _
               "Reinstale o módulo Flutter.", vbCritical, "App Flutter"
        ValidarInstalacaoFlutter = False
        Exit Function
    End If

    ' Verificar pasta data
    If Not fso.FolderExists(pastaFlutter & "\data") Then
        MsgBox "Pasta 'data' não encontrada!" & vbCrLf & _
               "Reinstale o módulo Flutter.", vbCritical, "App Flutter"
        ValidarInstalacaoFlutter = False
        Exit Function
    End If

    ValidarInstalacaoFlutter = True
    Set fso = Nothing
End Function

' Uso:
Private Sub Form_Load()
    Dim exePath As String
    exePath = App.Path & "\modules\app_flutter.exe"

    If ValidarInstalacaoFlutter(exePath) Then
        IniciarFlutterApp picFlutterContainer.hWnd, exePath, "ADMIN", "01", "expedicao"
    End If
End Sub
