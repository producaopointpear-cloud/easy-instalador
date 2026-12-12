Attribute VB_Name = "SangriaMiras"
'==========================================================================
' MUTOH Plugin - CorelDRAW (X5 ou superior)
'
' Macros disponíveis:
'   MUTOH / SangriaMirasEPlanificar -> faz tudo: sangria + miras + planificação nos rolos
'   SangriaEMiras              -> estica o grupo 3 mm a toda a volta + miras
'   SangriaEMirasProporcional  -> aumenta sem deformar + miras
'   SoMiras                    -> só desenha as miras, sem mexer no grupo
'   Planificar                 -> só planifica (peças que já têm sangria e miras)
'
' Sangria: cresce só a mancha exterior (o maior objeto de fundo); o que está
' por cima não é mexido. Se o objeto for só uma imagem, a imagem cresce.
'
' Janela da sangria: pergunta a sangria de CADA objeto (imagem do objeto ao lado):
' Normal (3 mm), Dobrar para dentro (25 mm) ou Personalizada. Cada objeto pode ter a sua.
'
' Lados com mais de 0,5 m levam miras intermédias a cada 0,5 m (medido a partir
' do canto superior esquerdo da medida real).
'
' Se houver objetos selecionados, trata só esses.
' Se não houver nada selecionado, trata todos os grupos da página ativa.
' Cada peça fica agrupada com as suas miras (grupo "Peca").
' Tudo pode ser desfeito com um único Ctrl+Z.
'
' Planificação: usa UM só rolo para o trabalho todo, o mais estreito onde
' cabe a maior peça (1000 mm, senão 1370 mm, senão 1580 mm). Roda 90 graus
' se for preciso ou se assim gastar menos comprimento. Cria uma página nova
' com a largura do rolo e o comprimento necessário.
'==========================================================================
Option Explicit

' ---- Compatibilidade CorelDRAW X5 ... atual (VBA6 / VBA7 32-bit / VBA7 64-bit) ----
#If VBA7 Then
#Else
' CorelDRAW X6 e anteriores (VBA6): LongPtr nao existe, usa-se Long
Private Enum LongPtr
    LongPtr_Dummy = 0
End Enum
#End If
Private Type RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type
Private Type MONITORINFOEX_MR
    cbSize As Long
    rcMonitor As RECT
    rcWork As RECT
    dwFlags As Long
    szDevice As String * 32
End Type
Private Type PT_BP
    X As Long
    Y As Long
End Type
Private Type MARGENS_BP
    cxLeftWidth As Long
    cxRightWidth As Long
    cyTopHeight As Long
    cyBottomHeight As Long
End Type
#If VBA7 Then
Private Declare PtrSafe Function DwmSetWindowAttribute Lib "dwmapi" (ByVal hwnd As LongPtr, ByVal dwAttribute As Long, ByRef pvAttribute As Long, ByVal cbAttribute As Long) As Long
Private Declare PtrSafe Function FindWindowA Lib "user32" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hwnd As LongPtr, lpRect As RECT) As Long
Private Declare PtrSafe Function SetWindowPos Lib "user32" (ByVal hwnd As LongPtr, ByVal hWndInsertAfter As LongPtr, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Private Declare PtrSafe Function MonitorFromWindow Lib "user32" (ByVal hwnd As LongPtr, ByVal dwFlags As Long) As LongPtr
Private Declare PtrSafe Function IsIconic Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function GetMonitorInfoA Lib "user32" (ByVal hMonitor As LongPtr, ByRef lpmi As MONITORINFOEX_MR) As Long
Private Declare PtrSafe Function CreateDCA Lib "gdi32" (ByVal lpszDriver As String, ByVal lpszDevice As String, ByVal lpszOutput As String, ByVal lpInitData As LongPtr) As LongPtr
Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal hdc As LongPtr, ByVal nIndex As Long) As Long
Private Declare PtrSafe Function DeleteDC Lib "gdi32" (ByVal hdc As LongPtr) As Long
Private Declare PtrSafe Function GetClientRect Lib "user32" (ByVal hwnd As LongPtr, lpRect As RECT) As Long
Private Declare PtrSafe Function ClientToScreen Lib "user32" (ByVal hwnd As LongPtr, lpPoint As PT_BP) As Long
Private Declare PtrSafe Function CreateRoundRectRgn Lib "gdi32" (ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long, ByVal w As Long, ByVal h As Long) As LongPtr
Private Declare PtrSafe Function SetWindowRgn Lib "user32" (ByVal hwnd As LongPtr, ByVal hRgn As LongPtr, ByVal bRedraw As Long) As Long
Private Declare PtrSafe Function PostMessageA Lib "user32" (ByVal hwnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As Long
Private Declare PtrSafe Function SendMessageA Lib "user32" (ByVal hwnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare PtrSafe Function ReleaseCapture Lib "user32" () As Long
Private Declare PtrSafe Function SetForegroundWindowJ Lib "user32" Alias "SetForegroundWindow" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function RedrawWindowJ Lib "user32" Alias "RedrawWindow" (ByVal hwnd As LongPtr, ByVal lprcUpdate As LongPtr, ByVal hrgnUpdate As LongPtr, ByVal fuRedraw As Long) As Long
Private Declare PtrSafe Function DwmMargemBP Lib "dwmapi" Alias "DwmExtendFrameIntoClientArea" (ByVal hwnd As LongPtr, pMarInset As MARGENS_BP) As Long
    #If Win64 Then
    Private Declare PtrSafe Function GetWindowLongPtrA Lib "user32" (ByVal hwnd As LongPtr, ByVal nIndex As Long) As LongPtr
    Private Declare PtrSafe Function SetWindowLongPtrA Lib "user32" (ByVal hwnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
    Private Declare PtrSafe Function GetClassLongBP Lib "user32" Alias "GetClassLongPtrA" (ByVal hwnd As LongPtr, ByVal nIndex As Long) As LongPtr
    Private Declare PtrSafe Function SetClassLongBP Lib "user32" Alias "SetClassLongPtrA" (ByVal hwnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
    #Else
    Private Declare PtrSafe Function GetClassLongBP Lib "user32" Alias "GetClassLongA" (ByVal hwnd As LongPtr, ByVal nIndex As Long) As LongPtr
    Private Declare PtrSafe Function SetClassLongBP Lib "user32" Alias "SetClassLongA" (ByVal hwnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
    Private Declare PtrSafe Function GetWindowLongPtrA Lib "user32" Alias "GetWindowLongA" (ByVal hwnd As LongPtr, ByVal nIndex As Long) As LongPtr
    Private Declare PtrSafe Function SetWindowLongPtrA Lib "user32" Alias "SetWindowLongA" (ByVal hwnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
    #End If
#Else
Private Declare Function DwmSetWindowAttribute Lib "dwmapi" (ByVal hwnd As Long, ByVal dwAttribute As Long, ByRef pvAttribute As Long, ByVal cbAttribute As Long) As Long
Private Declare Function FindWindowA Lib "user32" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
Private Declare Function GetWindowRect Lib "user32" (ByVal hwnd As Long, lpRect As RECT) As Long
Private Declare Function SetWindowPos Lib "user32" (ByVal hwnd As Long, ByVal hWndInsertAfter As Long, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As Long) As Long
Private Declare Function MonitorFromWindow Lib "user32" (ByVal hwnd As Long, ByVal dwFlags As Long) As Long
Private Declare Function IsIconic Lib "user32" (ByVal hwnd As Long) As Long
Private Declare Function GetMonitorInfoA Lib "user32" (ByVal hMonitor As Long, ByRef lpmi As MONITORINFOEX_MR) As Long
Private Declare Function CreateDCA Lib "gdi32" (ByVal lpszDriver As String, ByVal lpszDevice As String, ByVal lpszOutput As String, ByVal lpInitData As Long) As Long
Private Declare Function GetDeviceCaps Lib "gdi32" (ByVal hdc As Long, ByVal nIndex As Long) As Long
Private Declare Function DeleteDC Lib "gdi32" (ByVal hdc As Long) As Long
Private Declare Function GetClientRect Lib "user32" (ByVal hwnd As Long, lpRect As RECT) As Long
Private Declare Function ClientToScreen Lib "user32" (ByVal hwnd As Long, lpPoint As PT_BP) As Long
Private Declare Function CreateRoundRectRgn Lib "gdi32" (ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long, ByVal w As Long, ByVal h As Long) As Long
Private Declare Function GetWindowLongPtrA Lib "user32" Alias "GetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetWindowLongPtrA Lib "user32" Alias "SetWindowLongA" (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function SetWindowRgn Lib "user32" (ByVal hwnd As Long, ByVal hRgn As Long, ByVal bRedraw As Long) As Long
Private Declare Function PostMessageA Lib "user32" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function SendMessageA Lib "user32" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function ReleaseCapture Lib "user32" () As Long
Private Declare Function SetForegroundWindowJ Lib "user32" Alias "SetForegroundWindow" (ByVal hwnd As Long) As Long
Private Declare Function RedrawWindowJ Lib "user32" Alias "RedrawWindow" (ByVal hwnd As Long, ByVal lprcUpdate As Long, ByVal hrgnUpdate As Long, ByVal fuRedraw As Long) As Long
Private Declare Function DwmMargemBP Lib "dwmapi" Alias "DwmExtendFrameIntoClientArea" (ByVal hwnd As Long, pMarInset As MARGENS_BP) As Long
Private Declare Function GetClassLongBP Lib "user32" Alias "GetClassLongA" (ByVal hwnd As Long, ByVal nIndex As Long) As Long
Private Declare Function SetClassLongBP Lib "user32" Alias "SetClassLongA" (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
#End If
' Tamanho de referencia das janelas: o de um portatil de 15" (mm fisicos por "pixel" logico do Windows). Se as janelas
' parecerem grandes/pequenas nos monitores grandes, mude so este valor (menor = janelas mais pequenas).
Private Const MM_POR_PX_REF As Double = 0.23
' Em monitores grandes a janela nao passa desta fracao da altura do ecra (0.45 = menos de metade)
Private Const MAX_ALTURA_ECRA As Double = 0.8

' ---- Definições (em milímetros) -----------------------------------------
Private Const SANGRIA_NORMAL As Double = 3     ' sangria normal (mm)
Private Const SANGRIA_DOBRAR As Double = 25    ' dobrar para dentro (mm)
Private Const MIRA_COMPRIMENTO As Double = 12  ' comprimento de cada traço
Private Const MIRA_AFASTAMENTO As Double = 1   ' espaço entre a sangria e o início do traço
Private Const MIRA_ESPESSURA As Double = 0.25  ' espessura do traço
Private Const MIRA_PASSO As Double = 500       ' lados maiores que isto levam miras intermédias a cada MIRA_PASSO
Private Const MIRA_INTERMEDIA_ESPESSURA As Double = 0.1 ' traço muito fino
Private Const MIRA_INT_AFAST As Double = 1: Private Const MIRA_INT_METADE As Double = 8: Private Const LINHA_ATRAVES As Boolean = False ' True = linha fina a atravessar a peça toda nesse ponto

Private Const ROLO_1 As Double = 1000          ' larguras dos rolos, do mais
Private Const ROLO_2 As Double = 1370          ' estreito para o mais largo
Private Const ROLO_3 As Double = 1580
Private Const MARGEM_ROLO As Double = 10       ' margem em cada lado do rolo e no início/fim
Private Const ESPACO_PECAS As Double = 5       ' espaço entre peças
Private Const PERMITIR_RODAR As Boolean = True ' rodar 90 graus para poupar material
' --------------------------------------------------------------------------

Private Const MODO_ESTICAR As Long = 1
Private Const MODO_PROPORCIONAL As Long = 2
Private Const MODO_SO_MIRAS As Long = 3

Private Const TITULO As String = "Easy Print"
Private Const PDF_LONGO_ESCALA As Boolean = True  ' True = acima de 5 m faz 1 só PDF à escala 1:N; False = parte em vários PDFs a 1:1

Private mSangria As Double      ' sangria do objeto que está a ser tratado
' Posicao horizontal do menu: centro da janela, em % da largura do Corel. 67 = ~150 px antes do painel Objetos (maior = mais a direita)
Private Const POS_MENU_PCT As Long = 67
Private Const LARG_CORTE As Double = 0.01   ' espessura da linha de corte (mm). O corte segue o centro da linha; as contas usam sempre a geometria (sem espessura)
Private mCorteBlPrev As Double, mCorteBlPrevOn As Boolean   ' 06/12 22:55: bleed do preview para o corte (so durante o preview)
Private mPrevCutKey As String, mPrevCutCrv As Curve     ' linha de corte do preview ja calculada (objeto|indice|distancia)
' True: cada objeto tem o seu plano numa pagina propria e o seu PDF (com as suas repeticoes no RIP). False: comportamento antigo (planos empilhados numa so pagina / um so PDF)
Private Const PLANOS_SEPARADOS As Boolean = True
Private mFcThumb() As String, mFcDim() As String, mFcMat As String, mFcN As Long   ' imagens/medidas das pecas da ficha (todas)
Private mPrevFicha As String   ' 06/12: copia da imagem que a janela SERVICOS mostrou PARA ESTA ficha (vai para o EasyPrint)
Private mPrevPag() As String, mPrevPagN As Long      ' preview de CADA plano (a ficha mostra todos)
Private mPcShp As Collection, mHdBar As Shape          ' pecas desenhadas na ficha e barra do cabecalho (a ficha CNC LASER muda-os)
' Resolucao (pixeis do lado maior) das imagens da ficha final: mais baixo = ficha mais rapida (a ficha mostra o rolo a ~180 mm e cada peca a ~60 mm)
Private Const PX_PREV_ROLO As Long = 800
Private Const PX_THUMB_FICHA As Long = 250   ' 03/12: antes 300 (folha de servico mais leve)
Private mJanCentradas As String   ' janelas (hwnd) que ja foram centradas: so se centra a primeira vez, depois o utilizador pode mover
Private mQtd() As Long          ' quantidade de cada objeto
Private mRepetO() As Long   ' repeticoes (planos a imprimir) de CADA objeto: cada objeto tem o seu plano e o seu PDF
Private mQPl() As Long, mRepet As Long   ' copias de cada objeto no plano unico e quantas vezes o RIP repete esse plano
Private mSemM() As Boolean       ' True = esta peca nao leva miras
Private mAfX As Double, mAfY As Double, mAfSet As Boolean   ' afastamento entre pecas na planificacao (mm)
Private mLista() As Double      ' sangria escolhida para cada objeto (mesma ordem de alvos)
Private mCanto() As Boolean     ' bleed so para a esquerda e para baixo (canto de cima a direita fica)
Private mBlAp() As Double       ' bleed JA aplicado de verdade ao desenho (ao editar no Corel)
Private mFsx() As Double, mFsy() As Double   ' fator com que a imagem (so imagem) cresce com o bleed: o contorno tem de crescer igual
Private mOrig As Collection
Private mCortes() As String, mLeads() As Double, mDests() As String, mCores() As String
Private mContPre() As Shape, mContPreOk As Boolean, mLyrPre As Layer, mContPreN As Long   ' 08/12 18:38: contornos calculados ANTES das paginas a escala
Private mEcraParado As Boolean   ' 08/12: janela do Corel congelada (SemPintarTudo)
Private mManterSang As Boolean   ' True = voltou ao menu OBRA: ao regressar mantem o que ja estava escrito
Private mTemCache As Boolean, mcMat As String, mcCli As String, mcDesc As String, mcEnt As String, mcResp As String, mcObs As String   ' painel final: o que estava escrito ao carregar Anterior
Private mSpecPdf As String      ' campos do PDF preenchivel da folha de obra (ver MutohPdfForm.ps1)
Private mAlvosAnt As Collection       ' objetos da 1.a passagem (no Anterior nao se le a selecao do Corel)
Private mNumNovo As Boolean   ' True = numero escolhido no OK mas a ficha ainda NAO existe no servidor: so e criada no fim (janela Concluido)
Private mEditar As Boolean, mEditNum As String, mPinEP As String   ' modo "Editar ficha antiga": ficha em edicao e PIN do servidor (2.a linha de easyprint.txt)
Private mUrlEP As String   ' endereco do servidor EasyPrint ja encontrado
Private mPendD As Object, mPendNum As String, mPendPdf As String, mPendDoc As String   ' editar em 2 passos: ficha trazida para o desenho, a espera das alteracoes
Private mEditOk As Boolean, mPdfAnt As String   ' editar: finalizou com sucesso / caminho do PDF de servico antigo (para limpar os antigos)
Private mMsgImp As String
Private mImprimir As Boolean   ' carregou em Print na folha final: imprimir a folha de obra
Private mVoltarFolha As Boolean, mRetomar As Boolean   ' Anterior na janela SERVICOS: refaz a partir do ultimo objeto
Private mLogoDir As Double      ' fim (mm, a direita) da ultima imagem posta com Colocar
Private mConcluiu As Boolean   ' o servico acabou (janela verde): nunca reabre o menu das areas
Private mUltimoFim As Double   ' hora (Timer) a que o ultimo servico acabou: ignora um segundo arranque logo a seguir (tecla/clique que "vaza" para o botao)
Private mVoltarMenu As Boolean   ' True = o utilizador carregou em Voltar no primeiro objeto: reabre o menu OBRA
Private mPlacas() As String, mDescs() As String, mNumero As String, mPrev As String, mPecasTxt As String: Private mDuplicados As Boolean  ' True = trabalha em cópias e deixa os originais na página
Private mEscala As Long, mInfoImp As String, mApr As Double
Private mResRolo As Double, mResLg As Double, mResTot As Double, mResAreaP As Double
' dados da janela dos materiais (pedidos antes de gravar os PDFs)
Private mFolhaOk As Boolean, mCli As String, mDescT As String, mDFicha As Date, mDEntrega As String
Private Const PASTA_AREA As String = "MUTOH"      ' area desta ficha: PRODUCAO\MUTOH\CLIENTE
Private Const SERVIDOR_EP As String = "http://192.168.1.8:3000"   ' servidor EasyPrint (fichas e contador) no PC PRODUCAO
Private mPastaRede As String, mPastaRedeFalhou As Double   ' pasta partilhada da PRODUCAO na rede da empresa (ver PASTA_REDE)
Private Const SERVIDOR_TS As String = "http://100.69.173.78:3000"   ' o mesmo servidor pelo Tailscale (PCs de casa)
Private Const PASTA_TS As String = "\\100.69.173.78\PRODUCAO"      ' a mesma pasta pelo Tailscale (PCs de casa)
Private mCncLaserCli As String
Private mCorelNovo As String   ' caminho do desenho .cdr guardado em PRODUCAO\CLIENTES\letra (vai na ficha para a edicao o encontrar)
Private mMatSel As String, mObsSel As String, mResp As String
Private mPnl() As String      ' 12/12: painelizacao de cada objeto ("" = inteiro; ver Painelizar)
Private mTraceT() As Double   ' tolerancia do Trace (mm) por objeto; 0 = padrao
Private mManShp() As Shape, mManDx() As Double, mManDy() As Double   ' contorno editado a mao (Trace) por objeto, guardado numa camada escondida
Private mContP() As Boolean, mContD() As Double   ' contorno do PRINT por objeto: ligado e distancia (mm)
Private mPrevObj() As String    ' caminho da miniatura de cada objeto (para a janela verde de rever)
Private mVin() As String, mLam() As String   ' impressao de cada objeto (janela Objeto): vinil e laminacao
' Materiais DIFERENTES do trabalho (vinil + laminacao): cada material tem os seus planos e o seu PDF
Private mMatN As Long, mMatK() As String, mMatNm() As String
Private mMatPl() As Long, mMatComp() As Double, mMatLarg() As Double, mMatPrev() As String
' 06/12 (Pedro, janela CONCLUSAO): um preview por PLANO (pagina de impressao), com material, planos, area e placas
Private mPgN As Long, mPgObj() As Long, mPgRep() As Long, mPgW() As Double, mPgH() As Double, mPgPrev() As String, mPgMat() As String, mPgPl() As String
Private mRots() As Boolean      ' True = objeto de rotulos: folha so dele, plano curto (50 cm, cresce ate 90) e repeticoes
Private mCapO() As Double       ' comprimento maximo do plano de cada objeto (mm); 0 = o normal
Private mSimIW() As Double      ' 08/12 20:40: rotulos - bleed que sai do corte (esq.+dir.) na simulacao das repeticoes
Private mSimIH() As Double      ' (baixo+cima): a simulacao arruma pela medida do CORTE, como a planificacao
Private mBleedSolto As ShapeRange   ' 01/12: fundos de bleed feitos para uma FORMA SOLTA (nao agrupada): tem de ir com ela
Private mPecaObj() As Long, mContAtivo As Boolean   ' objeto de cada peca planificada; True so ao planificar com bleed
' Posicao de cada peca no PRINT (para o ficheiro de corte ficar com a mesma planificacao)
Private mPlOk As Boolean, mPlN As Long, mPlPg() As Long, mPlObj() As Long, mPlCx() As Double, mPlCy() As Double, mPlRot() As Boolean
Private mPlPgW() As Double, mPlPgH() As Double, mPlPagina() As Page, mPlNPag As Long
Private mPlShp() As Shape
Private Const ESCALA_NASCE As Boolean = True    ' 02/12: a pagina do print nasce a escala (False = como antes: tamanho real, escala so no PDF)
Private mPlEsc() As Long, mPlIdx() As Long
Private mLimG(0 To 30000) As Double   ' 08/12: comprimento maximo de plano por grupo (equilibrar: sem plano sozinho no fim)
Private mSepCorte(0 To 999) As Boolean
Private mPorObj(0 To 999) As Boolean   ' 08/12 14:04 (Pedro): material que precisa de mais de 1 plano -> cada objeto junto no seu plano   ' 08/12 (Pedro): material cujo plano passa os 8 m -> pecas com contorno num plano/PDF e as outras noutro
Private Const MAX_NOME_PAG As Long = 30      ' 08/12: nomes de pagina compridos rebentam o Corel (VGCore 0xc0000409)
Private Const ESCALA_NO_NOME As Boolean = False   ' 02/12: NAO por a escala no nome da pagina - com o nome comprido o Corel rebentava (VGCore 0xc0000409) ao abrir a janela SERVICOS          ' 01/12 21:30: escala com que cada pagina do plano NASCEU (1 = tamanho real; 4 = 1:4)
Private mPrevAlvos As Collection, mPrevIdx As Long, mPrevModo As Long, mPrevN As Long
Private Const PX_PREV_JANELA As Long = 420   ' preview da janela do bleed: menos pixeis = clicar nas setas responde mais depressa
Private Const PALETA_CUT As String = "MUTOH CutContour"   ' nome da paleta com a cor direta CutContour
Private Const GUID_CUT As String = "{9d4c2b7e-1a3f-4c6d-8e2b-5f7a9c1d3e5b}"
Private Const MAX_PLANO_GRAPH As Double = 500   ' GraphTech e Roland: plano com no maximo 500 mm de comprimento (Pedro 01/12 13:50)
Private Const MAX_PLANO As Double = 600         ' rotulos: comprimento maximo do plano (mm); vao sempre no rolo de 1,00 m
Private Const MAX_PLANO_LONGO As Double = 8000  ' 08/12 (Pedro): print com no MAXIMO 8 m (antes 100000: o rolo de 19,8 m a 1:4 rebentava o Corel). Tudo o resto (pecas > 50 cm): TODAS as pecas numa so pagina, tao comprida quanto preciso, e o PDF leva fator de escala acima de 5 m (Pedro 01/12 19:13 - NAO partir em planos de 5 m)
Private mBlkTop() As Double, mBlkBot() As Double, mBlkN As Long   ' limites de cada plano na pagina do rolo (mm, a contar do topo da pagina)
Public PrevCanto As Boolean      ' a janela do objeto diz se o bleed escolhido e o "so esquerda e baixo" (para o preview)
Public ConfirmarModo As Boolean   ' True: a janela verde serve para rever no Corel antes de criar os ficheiros
Public ConfirmarTexto As String
Public PedidosModo As Boolean     ' 05/12 03:18: o frmObra mostra a lista dos PEDIDOS (Telegram)
Private mPcPasta As String, mPcTxt As String, mPcT As Double   ' ultimo pedido.txt lido (PedidoCampo)
Private mRaizPed As String     ' 05/12 18:00: pasta PRODUCAO que funcionou para os PEDIDOS (tambem no registo MUTOH\Pedidos\Raiz)
Private mPedPasta As String, mPedT As String   ' pedido escolhido (pasta em PRODUCAO\PEDIDOS e numero T-xxx)
Public ProgressoFC As Boolean     ' 05/12 02:54: a janela "Ficha concluida" abre logo no OK do rever, com a barra a andar
Private mFP As Object             ' essa janela (frmObra aberta sem prender) enquanto se gravam os ficheiros
Public ConcluidoModo As Boolean   ' True: o frmObra mostra a janela verde "Concluido" em vez do menu inicial
Public EditarModo As Boolean      ' True: o frmObra mostra o quadrado pequeno preto/amarelo de editar no Corel (OK / Cancelar)
Public NovaCli As String, NovaDesc As String, NovaEnt As String, NovaResp As String, NovaObs As String, NovaMat As String, NovaHora As String   ' 04/12: o que se escreveu na janela NOVA FICHA (1.o ecra)
Private mPastasF As String     ' 05/12: pastas onde se gravaram PDFs neste servico (janela Ficha concluida)
Public FichasModo As Boolean      ' True: o frmObra mostra a tabela para escolher a ficha a editar (botao EDITAR)
Public FichasTxt As String        ' lista de fichas (texto de /api/fichas.txt) para essa tabela
Private mManterPrev As Boolean, mPrevSr As ShapeRange
Private mArredondar As Boolean   ' True so enquanto se desenha a folha de obra (nunca no PDF da CNC)

'---------------------------------------------------------------- Macros ---
' Instalacoes antigas nao importam sozinhas o editor de janelas (EditorLayout + CEdit): faz-se aqui, uma so vez
Private Sub GarantirLancador()
    Dim proj As Object, p As Object, c As Object, tem As Boolean, u As String, achou As String, cand As Variant
    Dim f As Integer, ln As String, lista As New Collection, cb As Object, ctl As Object
    On Error Resume Next
    For Each p In Application.VBE.VBProjects
        If StrComp(p.Name, "GlobalMacros", vbTextCompare) = 0 Then Set proj = p
    Next
    If proj Is Nothing Then Exit Sub
    For Each c In proj.VBComponents
        If StrComp(c.Name, "Lancador", vbTextCompare) = 0 Then tem = True
    Next
    If tem Then Exit Sub
    u = PB() & "\"
    f = FreeFile
    Open u & "origem.txt" For Input As #f
    Line Input #f, ln
    Close #f
    ln = Trim$(ln)
    If Len(ln) > 0 Then
        If Right$(ln, 1) <> "\" Then ln = ln & "\"
        lista.Add ln
    End If
    lista.Add u & "Instalador Servi" & ChrW(231) & "os\"
    lista.Add u
    For Each cand In lista
        If achou = "" Then
            If Len(Dir(cand & "Lancador.bas")) > 0 And Len(Dir(cand & "InstaladorMUTOH.bas")) > 0 Then achou = CStr(cand)
        End If
    Next
    If achou = "" Then Exit Sub
    ImportarCod proj, achou & "Lancador.bas", "Lancador", 1
    For Each c In proj.VBComponents
        If StrComp(c.Name, "InstaladorMUTOH", vbTextCompare) = 0 Then
            If InStr(1, c.CodeModule.Lines(1, c.CodeModule.CountOfLines), "Lancador", vbTextCompare) = 0 Then
                ImportarCod proj, achou & "InstaladorMUTOH.bas", "InstaladorMUTOH", 1
            End If
        End If
    Next
    Set cb = Application.CommandBars("MUTOH")
    For Each ctl In cb.Controls
        If LCase$(ctl.Caption) = "servi" & ChrW(231) & "o" Or LCase$(ctl.Caption) = "easy" Then ctl.OnAction = "GlobalMacros.Lancador.Abrir"
    Next
End Sub

Private Sub GarantirEditor()
    Dim proj As Object, p As Object, c As Object, tem As Boolean, pasta As String, cand As Variant, f As Integer, ln As String
    Dim u As String, achou As String, lista As New Collection
    On Error Resume Next
    For Each p In Application.VBE.VBProjects
        If StrComp(p.Name, "GlobalMacros", vbTextCompare) = 0 Then Set proj = p
    Next
    If proj Is Nothing Then Exit Sub
    For Each c In proj.VBComponents
        If StrComp(c.Name, "CEdit", vbTextCompare) = 0 Then tem = True
    Next
    If tem Then Exit Sub
    u = PB() & "\"
    f = FreeFile
    Open u & "origem.txt" For Input As #f
    Line Input #f, ln
    Close #f
    ln = Trim$(ln)
    If Len(ln) > 0 Then
        If Right$(ln, 1) <> "\" Then ln = ln & "\"
        lista.Add ln
    End If
    lista.Add u & "Instalador Servi" & ChrW(231) & "os\"
    lista.Add u
    For Each cand In lista
        If achou = "" Then
            If Len(Dir(cand & "CEdit.cls")) > 0 And Len(Dir(cand & "EditorLayout.bas")) > 0 Then achou = CStr(cand)
        End If
    Next
    If achou = "" Then Exit Sub
    ImportarCod proj, achou & "CEdit.cls", "CEdit", 2
    ImportarCod proj, achou & "EditorLayout.bas", "EditorLayout", 1
    ' o instalador antigo tambem e atualizado, para as proximas atualizacoes ja trazerem o editor
    If Len(Dir(achou & "InstaladorMUTOH.bas")) > 0 Then
        For Each c In proj.VBComponents
            If StrComp(c.Name, "InstaladorMUTOH", vbTextCompare) = 0 Then
                If InStr(1, c.CodeModule.Lines(1, c.CodeModule.CountOfLines), "EditorLayout", vbTextCompare) = 0 Then
                    ImportarCod proj, achou & "InstaladorMUTOH.bas", "InstaladorMUTOH", 1
                End If
            End If
        Next
    End If
End Sub

Private Sub ImportarCod(ByVal proj As Object, ByVal ficheiro As String, ByVal nome As String, ByVal tipo As Long)
    Dim comp As Object, f As Integer, ln As String, txt As String, c As Object
    On Error GoTo Fim
    f = FreeFile
    Open ficheiro For Input As #f
    Do While Not EOF(f)
        Line Input #f, ln
        If Left$(ln, 10) <> "Attribute " Then txt = txt & ln & vbCrLf
    Loop
    Close #f
    For Each c In proj.VBComponents
        If StrComp(c.Name, nome, vbTextCompare) = 0 Then Set comp = c
    Next
    If comp Is Nothing Then
        Set comp = proj.VBComponents.Add(tipo)
        comp.Name = nome
    End If
    If comp.CodeModule.CountOfLines > 0 Then comp.CodeModule.DeleteLines 1, comp.CodeModule.CountOfLines
    comp.CodeModule.AddFromString txt
Fim:
End Sub

' O Corel mostra o botao da Roland com o nome da macro ("Miras Roland") ate se forcar o redesenho:
' poe o texto ROLAND e esconde/mostra o botao.
Private Sub NomeBotaoRoland()
    Dim c As Object
    On Error Resume Next
    For Each c In Application.CommandBars("MUTOH").Controls
        If InStr(1, c.Caption, "roland", vbTextCompare) > 0 Then
            c.Caption = "ROLAND": c.ToolTipText = "ROLAND"
            c.Visible = False: c.Visible = True
        End If
    Next c
End Sub

' Botão "MUTOH" na barra do Corel: faz tudo (sangria + miras + planificação)
Public Sub MUTOH()
    Dim f As frmObra, esc As String
    If mUltimoFim > 0 Then
        If Abs(Timer - mUltimoFim) < 4 Then LogServico "menu ignorado (arranque repetido logo apos o fim)": Exit Sub
    End If
    NomeBotaoRoland
    GarantirEditor
    GarantirLancador
    ' 05/12 01:55 (Pedro): ao carregar no EASY aparece primeiro a janela pequenina "FICHA DE SERVICO" com 2 quadrados:
    ' Criar (o de sempre: objetos + Nova ficha) e Editar (editar uma ficha antiga, sem precisar de escolher objetos)
    AguardeLigar                       ' 05/12 03:45 (Pedro): a ampulheta arranca ja (o PowerShell demora 2-3 s a ficar pronto)
    esc = EscolherCriarEditar()
    If Len(esc) = 0 Then LogServico "ficha de servico: fechou": AguardeDesligar: Exit Sub
    mPedPasta = "": mPedT = ""
    ' 05/12 03:18 (Pedro): PEDIDOS = os pedidos do telemovel; o escolhido entra no Corel e a Nova ficha abre preenchida
    If esc = "Pedidos" Then
        LogServico "ficha de servico: Pedidos"
        ' (a ampulheta ja esta ligada desde o inicio do MUTOH: aparece enquanto a lista e lida na rede e os ficheiros entram)
        AguardeForcar True             ' 05/12 18:00 (Pedro): ampulheta LOGO ao carregar, ate a tabela aparecer (o frmObra desliga-a)
        mPedPasta = EscolherPedido()
        AguardeForcar False
        If Len(mPedPasta) = 0 Then LogServico "pedidos: fechou": AguardeDesligar: Exit Sub
        mPedT = PedidoCampo(mPedPasta, "pedido")
        LogServico "pedido escolhido: " & mPedT & " (" & mPedPasta & ")"
        AguardeForcar True             ' tambem enquanto os ficheiros do pedido entram no Corel
        If Not AbrirPedidoNoCorel(mPedPasta) Then LogServico "pedido " & mPedT & ": nenhum ficheiro entrou no Corel"
        AguardeForcar False
    End If
    If esc = "Editar" Then
        LogServico "ficha de servico: Editar"
        AguardeLigar
        If Not AbrirAreaMenu("EDITAR") Then EditarFichaAntiga      ' sem modulo EdtArea: o EDITAR de sempre
        AguardeDesligar
        mUltimoFim = Timer
        GarantirInstalador
        Exit Sub
    End If
    If Not EsperarObjetos() Then AguardeDesligar: Exit Sub      ' 04/12 23:30: sem nada selecionado pede para escolher os objetos
    NovaCli = "": NovaDesc = "": NovaEnt = "": NovaResp = "": NovaObs = "": NovaMat = "": NovaHora = "": mPastasF = ""     ' ficha nova vazia em cada servico
    If Len(mPedPasta) > 0 Then PreencherComPedido mPedPasta    ' (antes de criar a janela: ela le estes valores ao abrir)
    AguardeForcar False
    On Error Resume Next
    Set f = New frmObra
    If Err.Number <> 0 Then Err.Clear: SangriaMirasEPlanificar: Exit Sub
    On Error GoTo 0
    AguardeLigar                       ' janela "Aguarde" (ampulheta) quando o Corel fica ocupado
    mManterSang = False
    Do
        mVoltarMenu = False: mConcluiu = False
        LogServico "menu das areas aberto"
        f.Show
        esc = f.Escolha
        Unload f
        If esc = "EDITAR" Then
            If Not AbrirAreaMenu("EDITAR") Then EditarFichaAntiga      ' sem modulo EdtArea: o EDITAR de sempre
            Exit Do
        End If
        If esc <> "MUTOH" Then mManterSang = False
        If esc <> "MUTOH" And Len(esc) > 0 Then AbrirAreaMenu esc         ' UV, DTF, CNC, LASER, CUT, XEROX
        If esc <> "MUTOH" Then Exit Do
        If Not AbrirAreaMenu("MUTOH") Then SangriaMirasEPlanificar       ' sem modulo BotArea: o MUTOH de sempre
        LogServico "servico terminou: voltarMenu=" & mVoltarMenu & " concluiu=" & mConcluiu
        If mConcluiu And Len(mPedPasta) > 0 Then ArrumarPedido      ' pedido do telemovel feito: ficheiros para a pasta do cliente
        If Not mVoltarMenu Or mConcluiu Then Exit Do
        Set f = New frmObra
    Loop
    AguardeDesligar
    mUltimoFim = Timer
    GarantirInstalador
End Sub

' ============================ PEDIDOS (05/12/2026 03:18, Pedro) ============================
' Os pedidos que vem do telemovel (bot Telegram EASY PRINT) ficam em PRODUCAO\PEDIDOS\T-xxx - CLIENTE\ com os ficheiros
' enviados e um pedido.txt (escrito na PRODUCAO pelo pedidos-info.ps1 a partir do estado do bot): pedido=, cliente=,
' trabalho=, entrega=, hora=, quem=, objeto1=, objeto2=...
' PEDIDOS na janela pequenina -> lista dos pedidos -> escolhido: os ficheiros entram no Corel (PDF importado, fotografia
' importada), ficam escolhidos e a NOVA FICHA abre ja preenchida. No fim (ficha concluida) os ficheiros passam para a
' pasta do cliente (CLIENTES\LETRA\CLIENTE\NNNN - data) e a pasta do pedido sai de PEDIDOS.
' 05/12 18:00 (Pedro: "a tabela dos PEDIDOS demora muito a abrir"): procurar a pasta pelo nome do PC e pelos IPs da rede
' da empresa demora muitos segundos quando nao responde (ex.: PC ligado pelo Tailscale). Agora tenta PRIMEIRO a pasta
' que funcionou da ultima vez (guardada no registo) e so procura as outras se essa falhar.
' 05/12 18:10 (Pedro: "demora 2, 3 minutos"): antes de abrir uma pasta pela rede pergunta ao PC se responde (ping de
' 0,4 s): um nome/IP que nao existe ja nao fica minutos a espera. So se nenhum responder ao ping faz a procura antiga.
Private Function RaizProducao() As String
    Dim c As String, v As Variant
    On Error Resume Next
    c = mRaizPed
    If Len(c) = 0 Then c = GetSetting("MUTOH", "Pedidos", "Raiz", "")
    If Len(c) > 0 Then
        If PingRapido(c) Then
            If PastaAcessivel(c) Then mRaizPed = c: RaizProducao = c: Exit Function
        End If
    End If
    For Each v In Array("\\PRODUCAO\PRODUCAO", "\\192.168.1.5\PRODUCAO", "\\192.168.1.8\PRODUCAO", PASTA_TS)
        If PingRapido(CStr(v)) Then
            If PastaAcessivel(CStr(v)) Then
                c = CStr(v): mRaizPed = c: SaveSetting "MUTOH", "Pedidos", "Raiz", c
                RaizProducao = c: Exit Function
            End If
        End If
    Next v
    If PastaAcessivel(PASTA_REDE) Then
        c = PASTA_REDE
    ElseIf PastaAcessivel(PASTA_TS) Then
        c = PASTA_TS
    Else
        c = ""
    End If
    If Len(c) > 0 Then mRaizPed = c: SaveSetting "MUTOH", "Pedidos", "Raiz", c
    RaizProducao = c
End Function

' True se o PC da pasta \\PC\... responde a um ping de 0,4 s (Win32_PingStatus). Em caso de erro diz True (tenta na mesma).
Private Function PingRapido(ByVal pasta As String) As Boolean
    Dim h As String, q As Object, r As Object
    On Error GoTo Erro
    h = pasta
    If Left$(h, 2) = "\\" Then h = Mid$(h, 3)
    If InStr(h, "\") > 0 Then h = Left$(h, InStr(h, "\") - 1)
    If Len(h) = 0 Or InStr(h, ":") > 0 Then PingRapido = True: Exit Function     ' disco local
    Set q = GetObject("winmgmts:\\.\root\cimv2").ExecQuery("SELECT StatusCode FROM Win32_PingStatus WHERE Address='" & h & "' AND Timeout=400")
    For Each r In q
        If Not IsNull(r.StatusCode) Then PingRapido = (r.StatusCode = 0)
    Next r
    Exit Function
Erro:
    PingRapido = True
End Function

' le o pedido.txt (UTF-8) de uma pasta de pedido; devolve "" se nao houver
Private Function LerTextoUtf8(ByVal fic As String) As String
    Dim st As Object
    On Error GoTo Nao
    If Len(Dir(fic)) = 0 Then Exit Function
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8"
    st.Open
    st.LoadFromFile fic
    LerTextoUtf8 = st.ReadText
    st.Close
    Exit Function
Nao:
    LerTextoUtf8 = ""
End Function

' valor de um campo do pedido.txt ("campo=valor" por linha)
Public Function PedidoCampo(ByVal pasta As String, ByVal campo As String) As String
    ' 05/12 18:00: guarda o ultimo pedido.txt lido durante 10 s (o preencher da ficha pedia o mesmo ficheiro 20+ vezes pela rede)
    If StrComp(pasta, mPcPasta, vbTextCompare) <> 0 Or Abs(Timer - mPcT) > 10 Then
        mPcTxt = LerTextoUtf8(pasta & "\pedido.txt"): mPcPasta = pasta: mPcT = Timer
    End If
    PedidoCampo = CampoTxt(mPcTxt, pasta, campo)
End Function

' o mesmo, com o pedido.txt ja lido (t): le-se o ficheiro UMA vez por pedido (antes eram 7 leituras pela rede por linha)
Private Function CampoTxt(ByVal t As String, ByVal pasta As String, ByVal campo As String) As String
    Dim ln As Variant, k As String
    On Error Resume Next
    t = Replace(t, vbCr, "")
    For Each ln In Split(t, vbLf)
        k = LCase$(Trim$(Split(ln & "=", "=")(0)))
        If k = LCase$(campo) Then CampoTxt = Trim$(Mid$(ln, InStr(ln, "=") + 1)): Exit Function
    Next ln
    ' sem pedido.txt: o numero e o cliente vem do nome da pasta "T-005 - CLIENTE"
    k = Mid$(pasta, InStrRev(pasta, "\") + 1)
    If LCase$(campo) = "pedido" Then CampoTxt = Trim$(Split(k & " - ", " - ")(0))
    If LCase$(campo) = "cliente" And InStr(k, " - ") > 0 Then CampoTxt = Trim$(Mid$(k, InStr(k, " - ") + 3))
End Function

' "pasta|T-xxx|cliente|trabalho|entrega|quem|data" por linha, o mais recente primeiro
Public Function PedidosLista() As String
    Dim raiz As String, p As String, d As String, nomes As New Collection, v As Variant, r As String, pa As String, e As String
    Dim pf As Variant, tx As String, t0 As Double, t1 As Double, i As Long
    On Error Resume Next
    t0 = Timer
    raiz = RaizProducao()
    LogServico "pedidos: pasta " & IIf(Len(raiz) > 0, raiz, "(sem ligacao)") & " em " & Format(Timer - t0, "0.0") & " s"
    If Len(raiz) = 0 Then PedidosLista = "#SEMREDE#": Exit Function
    t1 = Timer
    p = raiz & "\PEDIDOS\"
    ' 05/12 18:00 (Pedro): os pedidos novos chamam-se P-xxx (os antigos T-xxx): entram os dois
    For Each pf In Array("T-*", "P-*")
        d = Dir(p & pf, vbDirectory)
        Do While Len(d) > 0
            If (GetAttr(p & d) And vbDirectory) <> 0 Then nomes.Add d
            d = Dir()
        Loop
    Next pf
    ' 05/12 18:45 (Pedro: "se nao diz avancar, nao atribuis numero"): so entram os pedidos AVANCADOS no telemovel
    ' (enviado=sim no pedido.txt); os outros ficam de fora
    Dim ok As New Collection, txs As New Collection
    For Each v In nomes
        pa = p & CStr(v)
        tx = LerTextoUtf8(pa & "\pedido.txt")             ' uma so leitura por pedido
        If PedSim(CampoTxt(tx, pa, "enviado")) Then ok.Add CStr(v): txs.Add tx
    Next v
    ' a tabela mostra 8 linhas: ficam os 8 mais recentes (os P-xxx novos aparecem sempre), o mais recente primeiro
    For Each v In ok
        i = i + 1
        If i > ok.Count - 8 Then
            pa = p & CStr(v)
            tx = txs(i)
            e = CampoTxt(tx, pa, "entrega")
            If Len(CampoTxt(tx, pa, "hora")) > 0 Then e = Trim$(e & " " & CampoTxt(tx, pa, "hora"))
            ' 05/12 22:55 (Pedro): o mais recente em CIMA (cada pedido entra a frente dos anteriores)
            r = pa & "|" & CampoTxt(tx, pa, "pedido") & "|" & CampoTxt(tx, pa, "cliente") & "|" & _
                CampoTxt(tx, pa, "trabalho") & "|" & e & "|" & CampoTxt(tx, pa, "quem") & "|" & DataPedido(CampoTxt(tx, pa, "data")) & vbLf & r
        End If
    Next v
    If Len(r) > 0 Then r = Left$(r, Len(r) - 1)
    LogServico "pedidos: " & nomes.Count & " na pasta PEDIDOS (T-/P-), " & ok.Count & " avancados, lidos em " & Format(Timer - t1, "0.0") & " s"
    PedidosLista = r
End Function

' 05/12 19:24 (Pedro): data e hora do pedido na lista ("dd/mm/aaaa hh:mm" do pedido.txt -> "05/12 17:57")
Private Function DataPedido(ByVal s As String) As String
    s = Trim$(s)
    If s Like "##/##/#### ##:##*" Then DataPedido = Left$(s, 5) & " " & Mid$(s, 12, 5) Else DataPedido = s
End Function

' janela com a lista; devolve a pasta do pedido escolhido ("" = fechou)
Private Function EscolherPedido() As String
    Dim f As frmObra
    On Error GoTo Nao
    PedidosModo = True
    Set f = New frmObra
    f.Show
    EscolherPedido = f.Escolha
    Unload f
    PedidosModo = False
    Exit Function
Nao:
    PedidosModo = False
    On Error Resume Next
    Unload f
    EditorLayout.EasyMsg "Pedidos: " & Err.Description, vbExclamation, TITULO
End Function

' poe no Corel os ficheiros do pedido (PDF, fotografias, desenhos), um ao lado do outro, e deixa-os escolhidos
Private Function AbrirPedidoNoCorel(ByVal pasta As String) As Boolean
    Dim d As String, fics As New Collection, v As Variant, ext As String, sr As ShapeRange, s As ShapeRange
    Dim x As Double, un As Long, n As Long
    On Error Resume Next
    d = Dir(pasta & "\*.*")
    Do While Len(d) > 0
        ext = LCase$(Mid$(d, InStrRev(d, ".") + 1))
        If InStr(";pdf;jpg;jpeg;png;tif;tiff;bmp;gif;webp;heic;ai;eps;svg;cdr;", ";" & ext & ";") > 0 Then fics.Add pasta & "\" & d
        d = Dir()
    Loop
    If fics.Count = 0 Then LogServico "pedido sem ficheiros: " & pasta: Exit Function
    ' 05/12 19:05 (Pedro): o pedido abre num desenho PROPRIO com o nome do cliente e da descricao (em vez de "Untitled").
    ' Aproveita o desenho aberto so se for um novo vazio (sem nome e sem objetos).
    Dim novoDoc As Boolean
    If ActiveDocument Is Nothing Then
        novoDoc = True
    ElseIf Len(ActiveDocument.FullFileName) > 0 Or ActiveDocument.ActivePage.Shapes.Count > 0 Then
        novoDoc = True
    End If
    If novoDoc Then CreateDocument
    If ActiveDocument Is Nothing Then Exit Function
    un = ActiveDocument.Unit
    ActiveDocument.Unit = cdrMillimeter
    Set sr = CreateShapeRange
    For Each v In fics
        Err.Clear
        ActiveDocument.ClearSelection
        ActiveLayer.Import CStr(v)
        If Err.Number <> 0 Then
            LogServico "pedido: nao consegui importar " & CStr(v) & " (" & Err.Description & ")"
        Else
            Set s = ActiveSelectionRange
            If s.Count > 0 Then
                If n > 0 Then s.Move (x + 10) - s.LeftX, 0
                x = s.RightX
                sr.AddRange s
                n = n + 1
                LogServico "pedido: importado " & CStr(v)
            End If
        End If
    Next v
    ActiveDocument.Unit = un
    If sr.Count > 0 Then NomearDesenhoPedido pasta, CStr(fics(1))
    If sr.Count > 0 Then sr.CreateSelection: ActiveWindow.ActiveView.ToFitSelection
    AbrirPedidoNoCorel = (sr.Count > 0)
End Function

' grava o desenho do pedido em %TEMP%\EASY PEDIDOS\<CLIENTE> - <DESCRICAO>.cdr para o separador do Corel ter esse nome.
' Sem cliente: o numero do pedido e o nome do 1.o ficheiro. No fim do servico o EASY grava-o em CLIENTES como sempre.
Private Sub NomearDesenhoPedido(ByVal pasta As String, ByVal fic1 As String)
    Dim cli As String, de As String, nm As String, pd As String, f As String, k As Long
    On Error Resume Next
    cli = PedidoCampo(pasta, "cliente"): de = PedidoCampo(pasta, "trabalho")
    If Len(cli) > 0 Then
        nm = cli & IIf(Len(de) > 0, " - " & de, "")
    Else
        f = Mid$(fic1, InStrRev(fic1, "\") + 1)
        If InStrRev(f, ".") > 0 Then f = Left$(f, InStrRev(f, ".") - 1)
        nm = PedidoCampo(pasta, "pedido") & IIf(Len(f) > 0, " - " & f, "")
    End If
    nm = NomePasta(nm)
    If Len(nm) = 0 Then Exit Sub
    pd = Environ$("TEMP") & "\EASY PEDIDOS"
    MkDir pd
    f = pd & "\" & nm & ".cdr"
    Do While Len(Dir(f)) > 0 And k < 50          ' ja existe (outro pedido com o mesmo nome): poe (2), (3)...
        k = k + 1: f = pd & "\" & nm & " (" & (k + 1) & ").cdr"
    Loop
    Err.Clear
    ActiveDocument.SaveAs f
    If Err.Number = 0 Then LogServico "pedido: desenho com o nome " & f Else LogServico "pedido: nao consegui dar nome ao desenho (" & Err.Description & ")"
End Sub

' preenche a NOVA FICHA com o pedido (05/12 04:55, Pedro: "os dados que saem dos pedidos ficam logo preenchidos na ficha")
' cliente, trabalho, entrega (com hora), responsavel, observacoes, a impressao (vinil/lonas/laminacao -> janela SERVICOS)
' e as medidas/quantidades/placas de cada objeto (vao para as observacoes da ficha)
Private Sub PreencherComPedido(ByVal pasta As String)
    Dim i As Long, o As String, med As String, e As String, h As String, v As String, ob As String, x As String
    On Error Resume Next
    NovaCli = UCase$(PedidoCampo(pasta, "cliente"))
    NovaDesc = PedidoCampo(pasta, "trabalho")
    e = PedidoCampo(pasta, "entrega")
    If e Like "####-##-##*" Then e = Mid$(e, 9, 2) & "/" & Mid$(e, 6, 2) & "/" & Left$(e, 4)
    h = PedidoCampo(pasta, "hora")
    NovaEnt = e
    If h Like "#*:##" Then NovaHora = h                            ' a hora vai para a caixa Hora da janela SERVICOS
    NovaResp = UCase$(PedidoCampo(pasta, "quem"))
    ' impressao: os mesmos textos que a janela SERVICOS escreve (frmMateriais.Restaurar marca as caixas)
    NovaMat = ""
    v = PedSemAcentos(PedidoCampo(pasta, "vinil"))
    If InStr(v, "mono") > 0 Then
        NovaMat = NovaMat & "Vinil monom" & ChrW(233) & "rico" & vbLf
    ElseIf InStr(v, "poli") > 0 Then
        NovaMat = NovaMat & "Vinil polim" & ChrW(233) & "rico" & vbLf
    ElseIf InStr(v, "cast") > 0 Then
        NovaMat = NovaMat & "Vinil cast" & vbLf
    ElseIf InStr(v, "fosco") > 0 Then
        NovaMat = NovaMat & "Vinil fosco" & vbLf
    ElseIf InStr(v, "transp") > 0 Then
        NovaMat = NovaMat & "Vinil transparente" & IIf(PedSim(PedidoCampo(pasta, "vinil_espelhado")), " (espelhado)", "") & vbLf
    ElseIf InStr(v, "micro") > 0 Then
        x = "Vinil microperfurado"                                   ' (a janela SERVICOS nao tem esta caixa)
    End If
    If PedSim(PedidoCampo(pasta, "lonas")) Or PedSim(PedidoCampo(pasta, "lonas_vulc")) Or PedSim(PedidoCampo(pasta, "lonas_ilhos")) Then
        NovaMat = NovaMat & "Lonas" & vbLf
        If PedSim(PedidoCampo(pasta, "lonas_vulc")) Then NovaMat = NovaMat & "Lonas vulcanizada" & vbLf
        If PedSim(PedidoCampo(pasta, "lonas_ilhos")) Then NovaMat = NovaMat & "Lonas com ilh" & ChrW(243) & "s" & vbLf
    End If
    If PedSim(PedidoCampo(pasta, "tecido")) Then NovaMat = NovaMat & "Tecido" & vbLf
    If PedSim(PedidoCampo(pasta, "rollup")) Then NovaMat = NovaMat & "Roll-ups" & vbLf
    v = PedSemAcentos(PedidoCampo(pasta, "laminacao"))
    If InStr(v, "brilho") > 0 Then NovaMat = NovaMat & "Lamina" & ChrW(231) & ChrW(227) & "o brilho" & vbLf
    If InStr(v, "mate") > 0 Then NovaMat = NovaMat & "Lamina" & ChrW(231) & ChrW(227) & "o mate" & vbLf
    ' objetos: "Objeto 1: 100 x 50 cm - 2 un - PVC 5 mm branco - Contorno - CNC"
    For i = 1 To 30
        o = PedidoCampo(pasta, "objeto" & i)
        v = PedObjetoTxt(pasta, i)
        If Len(o) = 0 And Len(v) = 0 Then Exit For
        If Len(v) > 0 Then o = v
        med = med & IIf(Len(med) > 0, vbCrLf, "") & "Objeto " & i & ": " & o
    Next i
    ob = "Pedido Telegram " & PedidoCampo(pasta, "pedido")
    If Len(h) > 0 Then ob = ob & " - entrega " & h
    If Len(PedidoCampo(pasta, "observacoes")) > 0 Then ob = ob & vbCrLf & PedidoCampo(pasta, "observacoes")
    If Len(PedidoCampo(pasta, "nota")) > 0 Then ob = ob & vbCrLf & PedidoCampo(pasta, "nota")
    If Len(x) > 0 Then ob = ob & vbCrLf & x
    If Len(med) > 0 Then ob = ob & vbCrLf & med
    NovaObs = ob
    LogServico "pedido " & PedidoCampo(pasta, "pedido") & ": ficha preenchida (impressao: " & Replace(NovaMat, vbLf, "; ") & ")"
End Sub

' ---- 05/12 18:35 (Pedro: "os dados preenchidos no pedido tem que passar para a ficha") ----
' impressao do pedido no formato da janela Objeto (frmSangria.ExtrasImpressao): "monomérico", "transparente (espelhado)",
' "microperfurado", "lona vulcanizada com ilhós", "roll-up", "tecido"
Private Function PedVinObj() As String
    Dim v As String, r As String
    On Error Resume Next
    v = PedSemAcentos(PedidoCampo(mPedPasta, "vinil"))
    If InStr(v, "mono") > 0 Then
        r = "monom" & ChrW(233) & "rico"
    ElseIf InStr(v, "poli") > 0 Then
        r = "polim" & ChrW(233) & "rico"
    ElseIf InStr(v, "cast") > 0 Then
        r = "cast"
    ElseIf InStr(v, "fosco") > 0 Then
        r = "fosco"
    ElseIf InStr(v, "transp") > 0 Then
        r = "transparente" & IIf(PedSim(PedidoCampo(mPedPasta, "vinil_espelhado")), " (espelhado)", "")
    ElseIf InStr(v, "micro") > 0 Then
        r = "microperfurado"
    ElseIf PedSim(PedidoCampo(mPedPasta, "lonas")) Or PedSim(PedidoCampo(mPedPasta, "lonas_vulc")) Or PedSim(PedidoCampo(mPedPasta, "lonas_ilhos")) Then
        r = "lona"
        If PedSim(PedidoCampo(mPedPasta, "lonas_vulc")) Then r = r & " vulcanizada"
        If PedSim(PedidoCampo(mPedPasta, "lonas_ilhos")) Then r = r & " com ilh" & ChrW(243) & "s"
    ElseIf PedSim(PedidoCampo(mPedPasta, "rollup")) Then
        r = "roll-up"
    ElseIf PedSim(PedidoCampo(mPedPasta, "tecido")) Then
        r = "tecido"
    End If
    PedVinObj = r
End Function
Private Function PedLamObj() As String
    Dim v As String
    On Error Resume Next
    v = PedSemAcentos(PedidoCampo(mPedPasta, "laminacao"))
    If InStr(v, "brilho") > 0 Then PedLamObj = "brilho"
    If InStr(v, "mate") > 0 Then PedLamObj = "mate"
End Function
' placa/cor/quantidade/corte/maquina do objeto i do pedido na janela Objeto (so se o pedido tiver esse objeto;
' com um so objeto no pedido serve para todos)
Private Sub PedPreencherObjeto(f As Object, ByVal i As Long, ByVal n As Long)
    Dim k As Long, no As Long, pl As String, mm As String, cr As String, q As Long, ct As String, mq As String, ds As String, p As String
    On Error Resume Next
    no = Val(PedidoCampo(mPedPasta, "objetos"))
    If no = 1 Then k = 1 Else If i <= no Then k = i
    If k > 0 Then
        p = "objeto" & k & "_"
        pl = PedidoCampo(mPedPasta, p & "placa"): mm = PedidoCampo(mPedPasta, p & "placa_mm")
        cr = PedidoCampo(mPedPasta, p & "cor_placa"): q = Val(PedidoCampo(mPedPasta, p & "quantidade"))
        ct = PedSemAcentos(PedidoCampo(mPedPasta, p & "corte")): mq = PedSemAcentos(PedidoCampo(mPedPasta, p & "maquina"))
    End If
    If Len(pl) = 0 And Val(PedidoCampo(mPedPasta, "placas")) = 1 Then pl = PedidoCampo(mPedPasta, "placa1"): mm = PedidoCampo(mPedPasta, "placa1_mm")
    If Len(cr) = 0 Then cr = PedidoCampo(mPedPasta, "cor_placa")
    If Len(pl) > 0 Then
        Select Case PedSemAcentos(pl)
            Case "alveolar": pl = "Alveolar"
            Case "acrilico": pl = "ACR" & ChrW(205) & "LICO"
            Case "madeira": pl = "MADEIRA"
        End Select
        If Len(mm) > 0 And Val(mm) > 0 And InStr(pl, "PVC") = 0 And pl <> "DBOND" Then pl = pl & " " & mm & " mm"
    End If
    If InStr(ct, "contorno") > 0 Then ct = "C" Else ct = "R"
    If InStr(mq, "cnc") > 0 Then
        ds = "CNC"
    ElseIf InStr(mq, "laser") > 0 Then
        ds = "LASER"
    ElseIf InStr(mq, "cut") > 0 Or InStr(mq, "plot") > 0 Then
        ds = "PLOT"
    End If
    If Len(pl) = 0 And q < 1 And ct = "R" And Len(ds) = 0 Then Exit Sub
    f.Restaurar SANGRIA_NORMAL, pl, "", IIf(q >= 1, q, 1), ct, 0, ds, cr
    LogServico "pedido " & mPedT & ": objeto " & i & " preenchido (placa " & pl & IIf(Len(cr) > 0, " " & cr, "") & ", qtd " & q & ", corte " & ct & IIf(Len(ds) > 0, ", " & ds, "") & ")"
End Sub

' "Sim" / "true" / "1" / "x" do pedido.txt
Private Function PedSim(ByVal s As String) As Boolean
    s = PedSemAcentos(s)
    PedSim = (s = "sim" Or s = "true" Or s = "1" Or s = "x" Or s = "s" Or s = "yes")
End Function

Private Function PedSemAcentos(ByVal s As String) As String
    Dim a As Variant, b As Variant, k As Long
    s = LCase$(Trim$(s))
    a = Array(225, 224, 226, 227, 233, 234, 237, 243, 244, 245, 250, 231)
    b = Array("a", "a", "a", "a", "e", "e", "i", "o", "o", "o", "u", "c")
    For k = 0 To UBound(a)
        s = Replace(s, ChrW(a(k)), b(k))
    Next k
    PedSemAcentos = s
End Function

' medidas, quantidade, placa, cor, corte e maquina de um objeto do pedido ("" se o pedido nao as tem)
Private Function PedObjetoTxt(ByVal pasta As String, ByVal i As Long) As String
    Dim r As String, l As String, a As String, q As String, k As Variant, v As String
    On Error Resume Next
    l = PedidoCampo(pasta, "objeto" & i & "_largura_mm")
    a = PedidoCampo(pasta, "objeto" & i & "_altura_mm")
    If Len(l) > 0 Or Len(a) > 0 Then r = l & " x " & a & " mm"
    q = PedidoCampo(pasta, "objeto" & i & "_quantidade")
    If Len(q) > 0 Then r = r & IIf(Len(r) > 0, " - ", "") & q & " un"
    For Each k In Array("placa", "cor_placa", "corte", "maquina")
        v = PedidoCampo(pasta, "objeto" & i & "_" & k)
        If Len(v) > 0 And PedSemAcentos(v) <> "nenhuma" And PedSemAcentos(v) <> "nenhum" Then r = r & IIf(Len(r) > 0, " - ", "") & IIf(k = "cor_placa", "cor ", "") & v
    Next k
    PedObjetoTxt = r
End Function

' ficha concluida: os ficheiros do pedido vao para a pasta do cliente (a mesma do .cdr) e o pedido sai de PEDIDOS
Private Sub ArrumarPedido()
    Dim dst As String, d As String, nomes As New Collection, v As Variant, raiz As String, n As Integer, t As String
    On Error Resume Next
    If Len(mPedPasta) = 0 Then Exit Sub
    If Len(mCorelNovo) > 0 Then dst = Left$(mCorelNovo, InStrRev(mCorelNovo, "\") - 1)
    If Len(dst) = 0 Or Not PastaAcessivel(dst) Then LogServico "pedido " & mPedT & ": sem pasta do cliente, fica em PEDIDOS": Exit Sub
    d = Dir(mPedPasta & "\*.*")
    Do While Len(d) > 0
        nomes.Add d
        d = Dir()
    Loop
    For Each v In nomes
        If LCase$(CStr(v)) <> "pedido.txt" Then
            Err.Clear
            If Len(Dir(dst & "\" & CStr(v))) > 0 Then Kill mPedPasta & "\" & CStr(v) Else Name mPedPasta & "\" & CStr(v) As dst & "\" & CStr(v)
            If Err.Number <> 0 Then
                Err.Clear
                FileCopy mPedPasta & "\" & CStr(v), dst & "\" & CStr(v)
                If Err.Number = 0 Then Kill mPedPasta & "\" & CStr(v)
            End If
        End If
    Next v
    ' registo do que foi feito (o bot do Telegram pode ler PEDIDOS\FEITOS para tirar o pedido da lista dele)
    raiz = RaizProducao()
    If Len(raiz) > 0 Then
        MkDir raiz & "\PEDIDOS\FEITOS"
        t = LerTextoUtf8(mPedPasta & "\pedido.txt")
        n = FreeFile
        Open raiz & "\PEDIDOS\FEITOS\" & mPedT & ".txt" For Output As #n
        Print #n, "pedido=" & mPedT
        Print #n, "ficha=" & mNumero
        Print #n, "feito=" & Format(Now, "yyyy-mm-dd hh:nn") & " no Corel (" & Environ$("COMPUTERNAME") & ")"
        Print #n, "pasta=" & dst
        Close #n
    End If
    Kill mPedPasta & "\pedido.txt"
    RmDir mPedPasta
    LogServico "pedido " & mPedT & ": ficheiros passados para " & dst & " (ficha " & mNumero & ")"
    mPedPasta = "": mPedT = ""
End Sub
' ========================== fim PEDIDOS ==========================

' Janela pequenina "FICHA DE SERVICO" com 3 quadrados (Pedidos | Criar | Editar): devolve "Criar", "Editar" ou "" (fechou na cruz / Esc).
' Usa o frmAviso sem texto (so os botoes). Se o frmAviso nao existir neste PC segue logo para Criar (o de sempre).
Private Function EscolherCriarEditar() As String
    Dim f As Object
    On Error Resume Next
    Set f = VBA.UserForms.Add("frmAviso")
    If Err.Number <> 0 Or f Is Nothing Then Err.Clear: EscolherCriarEditar = "Criar": Exit Function
    f.Preparar "", "FICHA DE SERVI" & ChrW(199) & "O", "Pedidos|*Criar|Editar"
    f.Show
    EscolherCriarEditar = f.Resposta
    Unload f
End Function

' 04/12 23:30 (Pedro): carregar no botao do EASY sem nenhum objeto selecionado -> aviso "Escolha os objetos".
' O aviso fica aberto SEM prender o Corel: escolhem-se os objetos no Corel e carrega-se em OK; entra logo na Nova ficha.
' OK ainda sem nada escolhido = o aviso volta. Cancelar / cruz = nao faz nada. Com objetos ja escolhidos nao aparece.
Private Function EsperarObjetos() As Boolean
    Dim f As Object, r As String, t As Double
    On Error Resume Next
    If ActiveDocument Is Nothing Then EsperarObjetos = True: Exit Function     ' sem documento: o aviso de sempre mais a frente
    If ActiveSelectionRange.Count > 0 Then EsperarObjetos = True: Exit Function
    Do
        Err.Clear
        Set f = VBA.UserForms.Add("frmAviso")
        If Err.Number <> 0 Then
            Err.Clear
            EsperarObjetos = (MsgBox("Escolha os objetos." & vbCrLf & vbCrLf & "Selecione no CorelDRAW os objetos do trabalho e depois carregue em OK.", vbOKCancel, "EASY PRINT") = vbOK)
            If EsperarObjetos Then EsperarObjetos = (ActiveSelectionRange.Count > 0)
            Exit Function
        End If
        f.Preparar "Escolha os objetos" & vbCrLf & vbCrLf & "Selecione no CorelDRAW os objetos do trabalho" & vbCrLf & "e depois carregue em OK.", "EASY PRINT", "Cancelar|*OK"
        f.Show 0                                   ' sem prender: da para escolher os objetos no Corel
        Do While f.Visible
            t = Timer
            Do While Abs(Timer - t) < 0.05: DoEvents: Loop
        Loop
        r = f.Resposta
        Unload f
        Set f = Nothing
        If r <> "OK" Then LogServico "escolher objetos: cancelado": Exit Function
        If ActiveSelectionRange.Count > 0 Then EsperarObjetos = True: Exit Function
    Loop
End Function

' Janela "Aguarde" (AguardeEasy.ps1, 04/12 pedido do Pedro): ao andar para tras/para a frente e ao abrir a ficha o Corel
' parecia parado. Um programa a parte vigia o Corel enquanto o servico esta aberto: se o Corel fica ocupado mais de meio
' segundo mostra uma janela do EASY com uma ampulheta e uma barra a andar ("o CorelDRAW nao esta parado"); quando o Corel
' responde, esconde-se. Nao tira o foco ao Corel. Fecha-se quando o ficheiro aguarde_ativo.txt e apagado (AguardeDesligar).
Private Sub AguardeLigar()
    Dim ps As String, sinal As String, n As Integer, hw As String
    On Error Resume Next
    ps = PB() & "\AguardeEasy.ps1"
    If Len(Dir(ps)) = 0 Then ps = "C:\EASY\Instalador Servi" & ChrW(231) & "os\AguardeEasy.ps1"
    If Len(Dir(ps)) = 0 Then Exit Sub
    sinal = PB() & "\aguarde_ativo.txt"
    n = FreeFile
    Open sinal For Output As #n
    Print #n, Format(Now, "yyyy-mm-dd hh:nn:ss")
    Close #n
    hw = "0": hw = CStr(Application.AppWindow.Handle)
    CreateObject("WScript.Shell").Run "powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File """ & ps & """ -Janela " & hw & " -Sinal """ & sinal & """", 0, False
    Err.Clear
End Sub

Private Sub AguardeDesligar()
    On Error Resume Next
    Kill PB() & "\aguarde_ativo.txt"
    Kill PB() & "\aguarde_forcar.txt"
    Err.Clear
End Sub

' 05/12 18:00 (Pedro): mostrar a ampulheta JA (sem esperar que o Corel pareca parado), ex.: ao carregar em PEDIDOS ate a
' tabela aparecer. O AguardeEasy.ps1 ve o ficheiro aguarde_forcar.txt e mostra-a no meio do ecra; apagar = esconde.
' (Um ficheiro esquecido com mais de 90 s e ignorado pelo AguardeEasy.ps1.)
Private Sub AguardeForcar(ByVal ligar As Boolean)
    Dim n As Integer
    On Error Resume Next
    If ligar Then
        n = FreeFile
        Open PB() & "\aguarde_forcar.txt" For Output As #n
        Print #n, Format(Now, "yyyy-mm-dd hh:nn:ss")
        Close #n
    Else
        Kill PB() & "\aguarde_forcar.txt"
    End If
    Err.Clear
End Sub

' NUCLEO - abrir uma area do menu pelo NOME do modulo dela (<Prefixo>Area.Abrir), com GMSManager.RunMacro:
' nao ha ligacao direta ao modulo da area, por isso uma area que falte ou tenha erros nao estraga o resto do EASY.
' Devolve False se o modulo da area nao existe (quem chama faz o de sempre / "EM BREVE").
Private Function AbrirAreaMenu(ByVal area As String) As Boolean
    Dim modulo As String, pj As Object, cp As Object, existe As Boolean, en As Long, ed As String
    Select Case UCase$(area)
        Case "MUTOH", "BOTAO": modulo = "BotArea"
        Case "UV": modulo = "UvArea"
        Case "DTF": modulo = "DtfArea"
        Case "CNC": modulo = "CncArea"
        Case "LASER": modulo = "LasArea"
        Case "CUT": modulo = "CutArea"
        Case "XEROX": modulo = "XrxArea"
        Case "EDITAR": modulo = "EdtArea"
        Case Else: Exit Function
    End Select
    On Error Resume Next
    For Each pj In Application.VBE.VBProjects
        If StrComp(pj.Name, "GlobalMacros", vbTextCompare) = 0 Then
            For Each cp In pj.VBComponents
                If StrComp(cp.Name, modulo, vbTextCompare) = 0 Then existe = (cp.CodeModule.CountOfLines > 0)
            Next
        End If
    Next
    Err.Clear
    If Not existe Then
        If area <> "MUTOH" And area <> "EDITAR" Then EditorLayout.EasyMsg area & ": EM BREVE", vbInformation, "SERVI" & ChrW(199) & "O"
        AbrirAreaMenu = (area <> "MUTOH" And area <> "EDITAR")
        Exit Function
    End If
    AbrirAreaMenu = True
    LogServico "area " & area & ": abrir " & modulo & ".Abrir"
    Application.GMSManager.RunMacro "GlobalMacros", modulo & ".Abrir"
    en = Err.Number: ed = Err.Description
    Err.Clear
    On Error GoTo 0
    If en <> 0 Then
        LogServico "area " & area & ": ERRO " & en & " " & ed
        EditorLayout.EasyMsg "A " & ChrW(225) & "rea " & area & " deu um erro e foi fechada:" & vbCrLf & ed & vbCrLf & vbCrLf & _
               "O resto do EASY continua a funcionar.", vbExclamation, "EASY PRINT"
    End If
End Function

' O InstaladorMUTOH nunca e trocado pela atualizacao automatica (esta a correr nessa altura), por isso o Corel
' ficava com a versao antiga (sem o botao EASY no arranque e sem o aviso "Atualizado"). Aqui, ja fora dele e no fim
' do servico, troca-o quando o ficheiro mudou.
Private Sub GarantirInstalador()
    Dim proj As Object, p As Object, fic As String, ver As String
    On Error GoTo Fim
    ' 02/12: DESLIGADO - trocar o InstaladorMUTOH com o Corel aberto podia prender o Corel. Agora e o controlador
    ' (InstalarAuto.ps1, com o Corel fechado e o PC parado) que o troca.
    Exit Sub
    fic = PB() & "\InstaladorMUTOH.bas"
    If Len(Dir(fic)) = 0 Then Exit Sub
    ver = CStr(FileLen(fic)) & "|" & Format(FileDateTime(fic), "yyyymmddhhnnss")
    If GetSetting("MUTOH", "Atualizar", "Instalador", "") = ver Then Exit Sub
    ' nao trocar logo a seguir ao arranque ou a uma atualizacao: o modulo ainda pode ter temporizadores a correr
    If SegundosDesde(PB() & "\verificacao.log") < 90 Then Exit Sub
    If SegundosDesde(PB() & "\arranque.log") < 90 Then Exit Sub
    For Each p In Application.VBE.VBProjects
        If StrComp(p.Name, "GlobalMacros", vbTextCompare) = 0 Then Set proj = p
    Next
    If proj Is Nothing Then Exit Sub
    ImportarCod proj, fic, "InstaladorMUTOH", 1
    SaveSetting "MUTOH", "Atualizar", "Instalador", ver
    LogServico "InstaladorMUTOH atualizado (" & ver & ")"
    On Error Resume Next
    Set Application.VBE.ActiveVBProject = proj
    Application.VBE.CommandBars.FindControl(ID:=3).Execute
Fim:
End Sub

Private Function SegundosDesde(ByVal fic As String) As Double
    On Error GoTo Fim
    SegundosDesde = 99999
    If Len(Dir(fic)) = 0 Then Exit Function
    SegundosDesde = DateDiff("s", FileDateTime(fic), Now)
Fim:
End Function

Public Sub SangriaMirasEPlanificar()
    Executar MODO_ESTICAR, True
End Sub

Public Sub SangriaEMiras()
    Executar MODO_ESTICAR, False
End Sub

Public Sub SangriaEMirasProporcional()
    Executar MODO_PROPORCIONAL, False
End Sub

Public Sub SoMiras()
    Executar MODO_SO_MIRAS, False
End Sub

Public Sub Planificar()
    Executar 0, True
End Sub

'------------------------------------------------------------- Principal ---
' Grava o PDF primeiro numa pasta local e depois copia (o Corel nao grava PDF direto em pasta de rede)
Public Sub PubPDF(ByVal d As Document, ByVal destino As String)
    Dim tmp As String
    tmp = Environ$("TEMP") & "\ep_" & Format(Now, "hhnnss") & ".pdf"
    On Error Resume Next
    If Len(Dir(tmp)) > 0 Then Kill tmp
    Err.Clear
    On Error GoTo 0
    d.PublishToPDF tmp
    On Error Resume Next
    If Len(Dir(destino)) > 0 Then Kill destino
    Err.Clear
    FileCopy tmp, destino
    If Err.Number <> 0 Then
        LogServico "PDF nao copiado para " & destino & ": " & Err.Description
        Err.Clear
        FileCopy tmp, Environ$("USERPROFILE") & "\Desktop\" & Mid$(destino, InStrRev(destino, "\") + 1)
        RegPasta Environ$("USERPROFILE") & "\Desktop\"
    Else
        LogServico "PDF gravado: " & destino
        RegPasta Left$(destino, InStrRev(destino, "\"))
    End If
    Kill tmp
End Sub

' ---- JANELA "FICHA CONCLUIDA" (05/12/2026, Pedro): numero, cliente, descricao, entrega, responsavel e as pastas ----
Private Sub RegPasta(ByVal p As String)
    If Len(p) = 0 Then Exit Sub
    If InStr(1, vbLf & mPastasF & vbLf, vbLf & p & vbLf, vbTextCompare) > 0 Then Exit Sub
    If Len(mPastasF) > 0 Then mPastasF = mPastasF & vbLf
    mPastasF = mPastasF & p
End Sub

Public Function FichaCampo(ByVal q As String) As String
    Select Case LCase$(q)
        Case "num": FichaCampo = mNumero
        Case "cli": FichaCampo = mCli
        Case "desc": FichaCampo = mDescT
        Case "ent": FichaCampo = mDEntrega
        Case "resp": FichaCampo = mResp
    End Select
End Function

' "etiqueta|caminho" por linha: primeiro a pasta do cliente (desenho .cdr), depois as pastas dos PDFs de cada area
Public Function PastasFicha() As String
    Dim r As String, v As Variant, pc As String
    On Error Resume Next
    If Len(mCorelNovo) > 0 Then
        pc = Left$(mCorelNovo, InStrRev(mCorelNovo, "\"))
        r = "Cliente|" & CaminhoCurto(pc)
    End If
    For Each v In Split(mPastasF, vbLf)
        If Len(v) > 0 And StrComp(CStr(v), pc, vbTextCompare) <> 0 Then
            If Len(r) > 0 Then r = r & vbLf
            r = r & EtiquetaPasta(CStr(v)) & "|" & CaminhoCurto(CStr(v))
        End If
    Next
    PastasFicha = r
End Function

Private Function CaminhoCurto(ByVal p As String) As String
    Dim i As Long
    ' 05/12 02:52 (Pedro): mostrava "PRODUCAO\PRODUCAO\..." (partilha e pasta com o mesmo nome) -> conta a partir do ULTIMO PRODUCAO
    i = InStrRev(p, "\PRODUCAO\", -1, vbTextCompare)
    If i = 0 Then i = InStrRev(p, "\PRODU" & ChrW(199) & ChrW(195) & "O\", -1, vbTextCompare)
    If i > 0 Then CaminhoCurto = Mid$(p, i + 1) Else CaminhoCurto = p
End Function

Private Function EtiquetaPasta(ByVal p As String) As String
    Dim c As String, i As Long
    c = CaminhoCurto(p)
    If InStr(1, c, "\CLIENTES\", vbTextCompare) > 0 Then EtiquetaPasta = "Cliente": Exit Function
    If InStr(1, c, "\MUTOH\", vbTextCompare) > 0 Then EtiquetaPasta = "PRINT": Exit Function
    i = InStr(c, "\")
    If i > 0 And InStr(1, c, "PRODU", vbTextCompare) = 1 Then
        c = Mid$(c, i + 1)
        If InStr(c, "\") > 0 Then c = Left$(c, InStr(c, "\") - 1)
        EtiquetaPasta = UCase$(c)
    Else
        EtiquetaPasta = "PDF"
    End If
End Function

' Apaga as paginas Rolo/Corte de planos anteriores no mesmo ficheiro
Private Sub LimparPlanosAntigos()
    Dim i As Long, nm As String
    On Error Resume Next
    For i = ActiveDocument.Pages.Count To 2 Step -1
        nm = ActiveDocument.Pages(i).Name
        ' as paginas dos planos chamam-se "<material> - 1,00 m" (ou "... - plano 2"); antes so se apagavam as "Rolo"/"Corte",
        ' por isso cada servico no mesmo ficheiro acrescentava mais paginas "VINIL POLIMERICO - 1,00 m"
        If Left$(nm, 5) = "Rolo " Or Left$(nm, 5) = "Corte" Or nm Like "* - #*[.,]## m" Or nm Like "* - #*[.,]## m - plano *" Or nm Like "* - #*[.,]## m* - ESCALA 1:*" Then
            ActiveDocument.Pages(i).Delete
        End If
    Next i
    ActiveDocument.Pages(1).Activate
End Sub

Private Sub Executar(ByVal modo As Long, ByVal planif As Boolean)
    If Not mRetomar And Not mEditar Then mTemCache = False
    If ActiveDocument Is Nothing Then
        EditorLayout.EasyMsg "Abra um documento primeiro.", vbExclamation, TITULO
        Exit Sub
    End If

    If Not mEditar Then LimparPlanosAntigos      ' tambem no Anterior: senao o plano anterior ficava na pagina e saiam dois PDFs
    Dim alvos As Collection
    If (mRetomar Or mEditar) And Not mAlvosAnt Is Nothing Then
        Set alvos = mAlvosAnt
    Else
        Set alvos = ObterAlvos()
        Set mAlvosAnt = alvos
    End If
    If alvos.Count = 0 Then
        EditorLayout.EasyMsg "N" & ChrW(227) & "o h" & ChrW(225) & " nenhum objeto selecionado." & vbCrLf & "Selecione os objetos e volte a carregar.", _
               vbExclamation, TITULO
        Exit Sub
    End If

    If modo <> 0 Then
        mPrevModo = modo
        If Not PerguntarSangrias(alvos) Then Exit Sub
    End If

    Dim unidadeAntiga As cdrUnit
    unidadeAntiga = ActiveDocument.Unit
    Dim resumo As String

    ActiveDocument.BeginCommandGroup TITULO
    On Error GoTo Falhou
    ActiveDocument.Unit = cdrMillimeter
    Optimization = True
    SemPintarTudo True      ' 08/12 (crash 0xC0000409): o Trace nao deixa o Corel pintar a meio do trabalho

    ' Ao planificar, trabalha em cópias: os grupos originais ficam na página 1
    mDuplicados = planif
    mContAtivo = False
    mRepet = 0: mMatN = 0: mPgN = 0      ' lista de materiais (e de planos) do trabalho feita de novo
    If planif Then
        Dim copias As New Collection, orig As Shape
        Set mOrig = alvos
        For Each orig In alvos
            copias.Add orig.Duplicate(0, 0)
        Next orig
        Set alvos = copias
    End If

    Dim pecas As Collection, k As Long
    If modo = 0 Then
        Set pecas = alvos
    Else
        Set pecas = AplicarSangriaEMiras(alvos, modo)
        If planif Then Set pecas = PainelizarPecas(pecas)     ' 12/12: objetos > 1,55 m divididos em paineis (depois do bleed)
    End If

    ' Quantidade: faz as copias de cada peca (com bleed e miras) antes de planificar
    If planif And modo <> 0 Then
        Dim comQtd As New Collection, ip As Long, q As Long, nn As Long, totPl As Long
        mContAtivo = True
        CalcularRepeticoes pecas
        'o plano pode levar MAIS copias do que a quantidade pedida (PreencherFalhas enche os espacos vazios):
        'a tabela das pecas tem de ser dimensionada DEPOIS de calcular as copias de cada objeto
        For ip = 1 To pecas.Count
            totPl = totPl + QPlano(ip)
        Next ip
        ReDim mPecaObj(1 To totPl + pecas.Count + 1)
        For ip = 1 To pecas.Count
            comQtd.Add pecas(ip)
            nn = nn + 1: mPecaObj(nn) = ip
            q = QPlano(ip)      ' so um plano (uma folha): as copias que cabem; o RIP repete-o mRepet vezes
            For k = 2 To q
                comQtd.Add pecas(ip).Duplicate(0, 0)
                nn = nn + 1: mPecaObj(nn) = ip
            Next k
        Next ip
        Set pecas = comQtd
    End If

    ' 08/12 18:38 (crash 0xC0000409 mesmo com o ecra congelado): o Corel rebenta quando calcula/exporta o contorno das
    ' imagens DEPOIS de existirem as paginas enormes a escala. Agora os contornos sao todos calculados AQUI, antes de
    ' planificar; o CortesNoRolo so os copia.
    If planif Then PreCalcContornos
    If planif Then resumo = PlanificarPecas(pecas)

    ' 08/12 (crash VGCore 0xc0000409): com prints a escala o Corel NAO redesenha o ecra a meio do trabalho;
    ' so volta a desenhar depois dos cortes no rolo
    Dim semRedesenho As Boolean: semRedesenho = planif And TemEscala()
    If Not semRedesenho Then Optimization = False
    ActiveDocument.Unit = unidadeAntiga
    ActiveDocument.EndCommandGroup
    If Not semRedesenho Then
        ActiveWindow.Refresh
        Application.Refresh
    End If
    If planif Then
        Dim base As String: base = resumo
        Dim cortesFeitos As Boolean: cortesFeitos = mPlOk And Not (mOrig Is Nothing)
        LogServico "passo: cortes no rolo" & IIf(semRedesenho, " (sem redesenhar o ecra)", "")
        CortesNoRolo      ' cortes e miras Roland ja no rolo, para aparecerem no preview
        If semRedesenho Then Optimization = False
        mNumero = ProximoNumero(False)
        LogServico "passo: preview do rolo"
        mPrev = GerarPreviewConteudo()
        If Len(mPrev) = 0 Then LogServico "preview do rolo: VAZIO (sem imagem) pag=" & ActiveDocument.Pages.Count Else LogServico "preview do rolo: " & mPrev & IIf(Len(Dir(mPrev)) > 0, " (existe)", " (NAO existe)")
        LogServico "passo: previews dos planos"
        GerarPreviewsPlanos
        LogServico "passo: materiais"
        CalcularMateriais      ' planos, comprimento, largura e preview de cada material
        LogServico "passo: previews prontos"
        If cortesFeitos Then ActiveDocument.Undo      ' so serviu para o preview; refaz-se depois de confirmar
        LogServico "passo: undo dos cortes feito"
        mEscala = CalcEscala()
        LogServico "passo: escala " & mEscala
        InfoImpressao
        LogServico "passo: info impressao"
        ' 08/12 19:04 (crash 0xC0000409 com a janela Conclusao a abrir, dump 7584): a pagina ativa era o ultimo plano, enorme
        ' e a escala; ao mostrar a janela o Corel pintava essa pagina e rebentava. Agora, com a janela aberta, fica ativa a
        ' pagina dos originais (pequena); depois de fechar volta ao plano, ja com o ecra congelado.
        Dim pgFicha As Page
        On Error Resume Next
        Set pgFicha = ActiveDocument.ActivePage
        ActiveDocument.Pages(1).Activate
        ActiveWindow.ActiveView.ToFitPage
        LogServico "pagina dos originais ativa durante a janela da ficha"
        On Error GoTo Falhou
        SemPintarTudo False     ' a janela da ficha (e o Trace la dentro) ja pode pintar
        PerguntarFolha
        If Not mFolhaOk Then
            ' cancelado: nenhum PDF, nao gasta numero e desfaz o que a macro fez no documento
            mPecasTxt = ""
            On Error Resume Next
            ActiveDocument.Undo
            ActiveWindow.Refresh
            If mVoltarFolha Then mVoltarFolha = False: mRetomar = True: Executar modo, planif Else ApagarManuais
            Exit Sub
        End If
        SemPintarTudo True       ' 08/12: cortes finais no rolo sem o Corel pintar a meio (crash 0xC0000409)
        On Error Resume Next
        If Not pgFicha Is Nothing Then pgFicha.Activate      ' volta a pagina que estava antes da janela da ficha
        On Error GoTo Falhou
        CortesNoRolo
        SemPintarTudo False
        If Not Rever Then
            ' nao aprovado: nenhum ficheiro final, nao gasta numero; desfaz o que a macro fez no documento e volta a janela do servico
            mPecasTxt = ""
            mcMat = mMatSel: mcCli = mCli: mcDesc = mDescT: mcEnt = mDEntrega: mcResp = mResp: mcObs = mObsSel: mTemCache = True
            On Error Resume Next
            ActiveDocument.Undo
            ActiveWindow.Refresh
            mRetomar = True
            Executar modo, planif
            Exit Sub
        End If
        mNumero = ProximoNumero(True)
        If Len(mNumero) = 0 Then
            ApagarManuais
            ' sem numero do servidor: nao cria a ficha e desfaz o que a macro fez no documento
            mPecasTxt = ""
            On Error Resume Next
            ActiveDocument.Undo
            ActiveWindow.Refresh
            Exit Sub
        End If
        ApagarManuais                             ' o contorno editado a mao ja esta nos cortes: tira a camada escondida antes de gravar o .cdr
        ' 05/12 02:54 (Pedro): a janela "Ficha concluida" aparece LOGO (sem ampulheta) e a barra amarela anda com o trabalho;
        ' "Concluido" e o OK so aparecem quando a barra chega ao fim
        AbrirProgresso
        ProgressoPasso 0.08, "A gravar o desenho do cliente..."
        GuardarCorelCliente ActiveDocument      ' desenho .cdr -> PRODUCAO\CLIENTES\letra (antes de a ficha seguir para o servidor)
        ProgressoPasso 0.25, "A gravar os PDF..."
        resumo = resumo & ExportarPDFPartes()
        InfoImpressao
        ProgressoPasso 0.6, "A criar a ficha de servi" & ChrW(231) & "o..."
        resumo = resumo & FolhaDeObra(base)
        ProgressoPasso 0.8, "A gravar os PDF das placas..."
        resumo = resumo & ExportarPDFPlacas()
        ProgressoPasso 0.88, "A gravar os PDF das placas..."
        resumo = resumo & ExportarPDFPlacas("PLOT")
        ProgressoPasso 0.95, "A gravar os PDF das placas..."
        resumo = resumo & ExportarPDFPlacas("LASER")
        ' DESLIGADO 01/12 19:58: ficha 0248 - o Corel bloqueou logo a seguir a reduzir a pagina no documento (janela Concluido).
        ' resumo = resumo & ReduzirPaginasGrandes()  ' Pedro 01/12 19:38: o desenho do Corel tambem fica a escala (como o PDF)
        If Len(mInfoImp) > 0 Then resumo = resumo & vbCrLf & vbCrLf & Replace(mInfoImp, vbCr, vbCrLf)
    End If
    mConcluiu = True: mVoltarMenu = False
    If Not mFP Is Nothing Then
        FimProgresso resumo
    ElseIf Len(resumo) > 0 Then
        SemPintarTudo False
        MostrarConcluido resumo
    End If
    SemPintarTudo False
    Exit Sub

Falhou:
    SemPintarTudo False
    FecharProgresso
    ApagarManuais
    Optimization = False
    ActiveDocument.Unit = unidadeAntiga
    ActiveDocument.EndCommandGroup
    Application.Refresh
    EditorLayout.EasyMsg "Erro: " & Err.Description, vbCritical, TITULO
End Sub

' REVISAO antes de criar os ficheiros finais, dentro do proprio Corel: a janela verde fica aberta (sem bloquear o Corel) com
' o numero de planos e o que cada um leva; o utilizador ve os planos no Corel e carrega OK (cria ficheiros e ficha) ou
' Cancelar (nao cria nada, nao gasta numero e o documento volta ao que estava).
Private Function Rever() As Boolean
    Dim f As frmObra, i As Long, n As Long, t As String, tm As Single, o As Long
    On Error GoTo Plano_B
    Rever = True
    n = ActiveDocument.Pages.Count
    If n < 2 Then Exit Function
    For o = 1 To NObjetos()
        t = t & LinhaObjeto(o) & vbLf
    Next o
    If Len(t) > 0 Then t = Left$(t, Len(t) - 1)
    ConfirmarTexto = t
    ConfirmarModo = True: ConcluidoModo = True
    Set f = New frmObra
    f.Show vbModeless
    Do While f.Visible
        tm = Timer
        Do While Timer - tm < 0.05
            DoEvents
        Loop
    Loop
    Rever = f.Confirmou
    Unload f
    ConfirmarModo = False: ConcluidoModo = False
    Exit Function
Plano_B:
    ConfirmarModo = False: ConcluidoModo = False
    On Error Resume Next
    Unload f
    Rever = (EditorLayout.EasyMsg("Os planos est" & ChrW(227) & "o prontos no Corel. Est" & ChrW(225) & " tudo bem?" & vbCrLf & "Sim = criar os ficheiros e a ficha   N" & ChrW(227) & "o = cancelar", vbYesNo + vbQuestion, TITULO) = vbYes)
End Function


' Fim do trabalho: janela verde "Concluido" com OK. Se houve avisos (peca que nao coube, PDF que falhou) mostra-os como antes.
Private Sub LogServico(ByVal t As String)
    Dim n As Integer
    On Error Resume Next
    n = FreeFile
    Open PB() & "\servico.log" For Append As #n
    Print #n, Format(Now, "hh:nn:ss") & "  " & t
    Close #n
End Sub

' ---- janela "Ficha concluida" com a barra a andar (05/12 02:54) ----
Private Sub AbrirProgresso()
    On Error GoTo Nao
    AguardeDesligar                       ' sem ampulheta: quem mostra que o EASY esta a trabalhar e a barra amarela
    ConcluidoModo = True: ProgressoFC = True
    Set mFP = New frmObra
    mFP.Show vbModeless
    DoEvents
    LogServico "ficha concluida: janela aberta (a gravar)"
    Exit Sub
Nao:
    LogServico "ficha concluida: janela de progresso falhou (" & Err.Description & ")"
    On Error Resume Next
    Unload mFP
    Set mFP = Nothing
    ConcluidoModo = False: ProgressoFC = False
End Sub

Private Sub ProgressoPasso(ByVal frac As Single, ByVal txt As String)
    On Error Resume Next
    If mFP Is Nothing Then Exit Sub
    mFP.Progresso frac, txt
End Sub

Private Sub FimProgresso(ByVal resumo As String)
    Dim tm As Single
    On Error Resume Next
    If InStr(1, resumo, "consegui gravar", vbTextCompare) > 0 Then LogServico "PDF falhou (ficha concluida mostrada na mesma)"
    If InStr(1, resumo, "cabem", vbTextCompare) > 0 Then
        FecharProgresso
        EditorLayout.EasyMsg resumo, vbExclamation, TITULO
        Exit Sub
    End If
    mFP.Terminar
    LogServico "ficha concluida: barra cheia, a espera do OK"
    Do While mFP.Visible
        tm = Timer
        Do While Abs(Timer - tm) < 0.05
            DoEvents
        Loop
    Loop
    FecharProgresso
End Sub

Private Sub FecharProgresso()
    On Error Resume Next
    If Not mFP Is Nothing Then Unload mFP
    Set mFP = Nothing
    ConcluidoModo = False: ProgressoFC = False
End Sub

Private Sub MostrarConcluido(ByVal resumo As String)
    Dim f As frmObra
    LogServico "janela verde"

    If InStr(1, resumo, "consegui gravar", vbTextCompare) > 0 Then LogServico "PDF falhou (janela verde mostrada na mesma)"
    If InStr(1, resumo, "cabem", vbTextCompare) > 0 Then
        EditorLayout.EasyMsg resumo, vbExclamation, TITULO
        Exit Sub
    End If
    On Error GoTo Plano_B
    ConcluidoModo = True
    Set f = New frmObra
    f.Show
    Unload f
    ConcluidoModo = False
    Exit Sub
Plano_B:
    ConcluidoModo = False
    EditorLayout.EasyMsg "Conclu" & ChrW(237) & "do.", vbInformation, TITULO
End Sub

' Pergunta a sangria de CADA objeto, um a um (cada janela mostra a imagem desse objeto).
' A caixa "usar nos restantes" permite aplicar a mesma sangria aos que faltam.
Private Function PerguntarSangrias(ByRef alvos As Collection) As Boolean
    Dim f As frmSangria
    Dim caminho As String, info As String
    Dim x As Double, y As Double, w As Double, h As Double
    Dim sr As ShapeRange
    Dim i As Long, n As Long
    Dim fixarBleed As Boolean, fixarPlaca As Boolean, fixarQtd As Boolean, ultima As Double, fixarVinil As Boolean
    Dim unidadeAntiga As cdrUnit

Reiniciar:
    n = alvos.Count
    Dim inicio As Long, nAnt As Long
    inicio = 1
    fixarBleed = False: fixarPlaca = False: fixarQtd = False: ultima = 0: fixarVinil = False
    If mEditar Then mEditar = False: mManterSang = True    ' editar ficha antiga: abre no 1.o objeto com os valores carregados
    If mRetomar Then
        mRetomar = False
        On Error Resume Next
        nAnt = 0: nAnt = UBound(mLista)
        On Error GoTo 0
        If nAnt = n Then inicio = n: mManterSang = True    ' volta ao ultimo objeto com as escolhas guardadas
    End If
    If inicio = 1 Then
        nAnt = 0
        On Error Resume Next
        nAnt = UBound(mLista)
        On Error GoTo 0
        If Not (mManterSang And nAnt = n) Then
            ReDim mLista(1 To n): ReDim mPlacas(1 To n): ReDim mDescs(1 To n): ReDim mQtd(1 To n): ReDim mCortes(1 To n): ReDim mLeads(1 To n): ReDim mDests(1 To n): ReDim mCores(1 To n): ReDim mSemM(1 To n): ReDim mContP(1 To n): ReDim mContD(1 To n): ReDim mTraceT(1 To n): ReDim mManShp(1 To n): ReDim mManDx(1 To n): ReDim mManDy(1 To n): ReDim mRots(1 To n): ReDim mCapO(1 To n): ReDim mPrevObj(1 To n): ReDim mVin(1 To n): ReDim mLam(1 To n): ReDim mBlAp(1 To n): ReDim mCanto(1 To n): ReDim mPnl(1 To n)
        End If
    End If
    mManterSang = False
    If Not mAfSet Then mAfX = ESPACO_PECAS: mAfY = ESPACO_PECAS: mAfSet = True
    Dim ultSem As Boolean
    Dim ultPlaca As String, ultDesc As String, ultQtd As Long, ultVin As String, ultLam As String, ultCanto As Boolean
    unidadeAntiga = ActiveDocument.Unit
    ActiveDocument.Unit = cdrMillimeter
    ' 05/12 18:35 (Pedro): os dados do pedido do telemovel passam para a janela Objeto (impressao, placa, quantidade...)
    If Len(mPedPasta) > 0 And Len(ultVin) = 0 And Len(ultLam) = 0 Then ultVin = PedVinObj(): ultLam = PedLamObj()

    For i = inicio To n
        On Error Resume Next
        Set sr = New ShapeRange
        sr.Add alvos(i)
        sr.GetBoundingBox x, y, w, h, False
        info = "Objeto " & i & " de " & n & vbCrLf & _
               "Medida real: " & Format(w, "0") & " x " & Format(h, "0") & " mm"
        caminho = GerarPreview(sr, w, h, i)
        mPrevObj(i) = caminho
        On Error GoTo 0

        If fixarBleed And fixarPlaca And fixarQtd Then
            ' as duas opcoes "usar nos restantes" ligadas: nao pergunta mais, passa ao final
            PorPnl i, "": mContP(i) = False: mContD(i) = 0: GuardarTrace i, 0: mSemM(i) = ultSem: mLista(i) = ultima: mCanto(i) = ultCanto: mPlacas(i) = "": mDescs(i) = "": mQtd(i) = IIf(fixarQtd, ultQtd, 1)
            PorImp i, ultVin, ultLam
        Else
            Set f = New frmSangria
            f.Preparar caminho, info, SANGRIA_NORMAL, SANGRIA_DOBRAR, n - i, _
                       IIf(fixarBleed, IIf(ultima = 0, 0.000001, ultima), 0), fixarPlaca, "", ultQtd, "", fixarQtd
            If i = 1 Then f.SemAnterior
            If fixarBleed And ultCanto Then f.FixoCanto      ' bleed igual nos restantes: o "so esquerda e baixo" tambem
            If mLista(i) <> 0 Then
                f.Restaurar mLista(i), mPlacas(i), mDescs(i), mQtd(i), mCortes(i), mLeads(i), mDests(i), mCores(i), mRots(i), CantoDe(i)
                f.Extras mSemM(i), mAfX, mAfY
                f.ExtrasContorno mContP(i), mContD(i): f.ExtrasTrace TraceTolDe(i)
                f.ExtrasPainel PnlDe(i)
            Else
                f.Extras ultSem, mAfX, mAfY
                If Len(mPedPasta) > 0 Then PedPreencherObjeto f, i, n     ' pedido: placa, cor, quantidade, corte e maquina
            End If
            If fixarVinil Then
                f.ExtrasImpressao ultVin, ultLam: f.FixarVinil      ' "Igual nos restantes" do vinil: fica o do objeto anterior
            ElseIf Len(VinDe(i)) > 0 Or Len(LamDe(i)) > 0 Then
                f.ExtrasImpressao VinDe(i), LamDe(i)
            Else
                f.ExtrasImpressao ultVin, ultLam
            End If
            Set mPrevAlvos = alvos: mPrevIdx = i
            Dim trT As Double, trL As Double
            Do
                f.PedirTrace = False: f.PedirVer = False
                f.Show
                PrevCorelApagar
                If f.PedirVer Then
                    Dim novos As Collection, wAnt As Double, hAnt As Double, xAnt As Double, yAnt As Double
                    wAnt = 0: hAnt = 0
                    On Error Resume Next
                    alvos(i).GetBoundingBox xAnt, yAnt, wAnt, hAnt, False
                    On Error GoTo 0
                    Dim mudouA As Boolean, vivoA As Boolean, tipoA As Long
                    mudouA = EditarPreviewCorel(False, f.Sangria, f.Corte, f.Lead, (f.Corte = "C" Or Len(f.Destino) > 0 Or Len(f.placa) > 0))
                    ' 05/12 19:15 (Pedro, PRODUCAO): limpou/apagou partes do objeto no Corel - o objeto antigo deixou de existir
                    ' ("The referenced object no longer exists" no preview). Passa a usar o que ficou selecionado (ou tudo da pagina).
                    vivoA = True
                    On Error Resume Next
                    Err.Clear: tipoA = alvos(i).Type: If Err.Number <> 0 Then vivoA = False
                    Err.Clear
                    If Not vivoA Then
                        LogServico "editar no Corel: o objeto antigo ja nao existe (limpo/apagado), uso o que esta selecionado"
                        If ActiveSelectionRange.Count = 0 Then ActivePage.Shapes.All.CreateSelection
                        ' 05/12 19:30: era UM objeto - o que ficou junta-se num grupo (antes cada pedaco virava um objeto: 49)
                        If ActiveSelectionRange.Count > 1 Then ActiveSelectionRange.Group.CreateSelection
                        mudouA = True
                    End If
                    On Error GoTo 0
                    If mudouA Then
                        ' agrupou / acrescentou / apagou objetos: refaz as perguntas SO com o que ficou selecionado no Corel
                        Set novos = Nothing
                        If ActiveSelectionRange.Count > 0 Then Set novos = ObterAlvos()
                        If Not novos Is Nothing Then
                            Unload f
                            Set alvos = novos
                            Set mAlvosAnt = alvos
                            mManterSang = False
                            LogServico "editar no Corel: " & alvos.Count & " objeto(s) selecionado(s), refaco as perguntas"
                            GoTo Reiniciar
                        End If
                    End If
                    On Error Resume Next
                    Set sr = New ShapeRange              ' refaz a imagem do preview com o objeto como ficou
                    sr.Add alvos(i)
                    sr.GetBoundingBox x, y, w, h, False
                    mPrevObj(i) = GerarPreview(sr, w, h, i)
                    ' 01/12 (Pedro): depois de editar, o preview da janela tem de mostrar o corte (antes so a imagem do
                    ' objeto). O objeto mudou: a linha de corte guardada ja nao serve, calcula-se outra vez.
                    Dim pEd As String, folga As Double
                    mPrevCutKey = "": Set mPrevCutCrv = Nothing
                    ' mudou o tamanho (mais do que o bleed acrescenta): o contorno feito a mao no Trace era do tamanho
                    ' antigo e ja nao serve - passa a ser calculado sozinho para o tamanho novo
                    folga = 2 * Abs(f.Sangria) + SANGRIA_NORMAL + 1
                    If wAnt > 0 And ManualObj(i) Then
                        If Abs(w - wAnt) > folga Or Abs(h - hAnt) > folga Then
                            LimparManualObj i
                            LogServico "editar no Corel: tamanho mudou (" & Format(wAnt, "0") & "x" & Format(hAnt, "0") & " -> " & Format(w, "0") & "x" & Format(h, "0") & "), contorno feito a mao descartado"
                        End If
                    End If
                    PrevCanto = f.BleedCanto
                    pEd = PreviewObjeto(f.Sangria, f.Corte, f.Lead, f.SemMiras, (f.Corte = "C" Or Len(f.Destino) > 0 Or Len(f.placa) > 0))
                    If Len(pEd) = 0 Then pEd = mPrevObj(i)
                    f.AtualizarPreview pEd
                    ' 01/12 17:54 (Pedro): a "Medida real" da janela passa a ser a do objeto como ficou depois de editar
                    CallByName f, "AtualizarMedida", VbMethod, MedidaSemBleed(i, alvos(i))
                    On Error GoTo 0
                End If
                If f.PedirTrace Then
                    trT = f.TraceTol: trL = f.TraceLead
                    TraceContorno.PreviewBleedMm = f.Sangria      ' 06/12 (Pedro): o preview do Trace mostra a imagem aumentada
                    TraceContorno.PreviewBlApMm = BlApDe(mPrevIdx): TraceContorno.PreviewCantoBl = f.BleedCanto   ' 06/12: corte da imagem REAL
                    If TraceAjustar(trT, trL) Then
                        f.TraceTol = trT
                        GuardarManualObj mPrevIdx
                    End If
                End If
            Loop While f.PedirTrace Or f.PedirVer
            If f.Voltar Then
                PorImp i, f.Vinil, f.Laminacao
                mRots(i) = f.Rotulos
                mSemM(i) = f.SemMiras Or mRots(i): mAfX = f.AfastX: mAfY = f.AfastY   ' rotulos: plano sem miras
                If f.Sangria <> 0 Then mLista(i) = f.Sangria: mCanto(i) = f.BleedCanto: mPlacas(i) = f.placa: mDescs(i) = f.Descricao: mQtd(i) = f.Quantidade: mCortes(i) = f.Corte: mLeads(i) = f.Lead: mDests(i) = f.Destino: mCores(i) = f.Cor: mContP(i) = f.ContPrint: mContD(i) = f.ContDist: GuardarTrace i, f.TraceTol
                PorPnl i, f.PainelCfg
                Unload f
                If i = 1 Then
                    mManterSang = True
                    mVoltarMenu = True
                    ActiveDocument.Unit = unidadeAntiga
                    Exit Function
                End If
                i = i - 2: fixarBleed = False: fixarPlaca = False: fixarQtd = False: fixarVinil = False
                GoTo Seguinte
            End If
            If f.Cancelado Then
                Unload f
                ApagarManuais
                ActiveDocument.Unit = unidadeAntiga
                Exit Function
            End If
            mRots(i) = f.Rotulos
            PorImp i, f.Vinil, f.Laminacao: ultVin = f.Vinil: ultLam = f.Laminacao
            mSemM(i) = f.SemMiras Or mRots(i): ultSem = f.SemMiras: mAfX = f.AfastX: mAfY = f.AfastY
            mLista(i) = f.Sangria: mCanto(i) = f.BleedCanto: mPlacas(i) = f.placa: mDescs(i) = f.Descricao: mQtd(i) = f.Quantidade: mCortes(i) = f.Corte: mLeads(i) = f.Lead: mDests(i) = f.Destino: mCores(i) = f.Cor: mContP(i) = f.ContPrint: mContD(i) = f.ContDist: GuardarTrace i, f.TraceTol
            PorPnl i, f.PainelCfg
            ultima = f.Sangria: ultCanto = f.BleedCanto: ultPlaca = f.placa: ultDesc = f.Descricao: If Not fixarQtd Then ultQtd = f.Quantidade: If Not f.RestoQtd Then ultQtd = 1   ' ja fixa: mantem a quantidade (antes voltava a 1 no objeto seguinte)
            If f.RestoBleed Then fixarBleed = True
            If f.RestoPlaca Then fixarPlaca = True
            If f.RestoQtd Then fixarQtd = True
            If f.RestoVinil Then fixarVinil = True
            Unload f
        End If
Seguinte:
    Next i

    ActiveDocument.Unit = unidadeAntiga
    PerguntarSangrias = True
End Function

' Valor fixo do utilizador: C:\MUTOH\escala_janelas.txt com um numero (percentagem do tamanho original das janelas).
' Se existir, e usado tal e qual (100 = tamanho original, 60 = 60 %) e a medicao automatica e ignorada. Devolve 0 se nao existir.
Private Function AjusteJanelas() As Double
    Dim f As Integer, ln As String, v As Double
    AjusteJanelas = 0
    On Error GoTo Fim
    If Len(Dir(PB() & "\escala_janelas.txt")) = 0 Then Exit Function
    f = FreeFile
    Open PB() & "\escala_janelas.txt" For Input As #f
    Line Input #f, ln
    Close #f
    v = Val(Replace(Trim$(ln), ",", "."))
    If v >= 30 And v <= 150 Then AjusteJanelas = v / 100
Fim:
End Function

' Guarda os valores medidos (ajuda a afinar a escala em cada monitor): C:\MUTOH\escala_log.txt
Private Sub RegistarEscala(ByVal fisMm As Long, ByVal monW As Long, ByVal monH As Long, ByVal winW As Long, ByVal winH As Long, ByVal k As Double, ByVal modo As String)
    Dim f As Integer
    On Error Resume Next
    f = FreeFile
    Open PB() & "\escala_log.txt" For Output As #f
    Print #f, Format(Now, "yyyy-mm-dd hh:nn:ss") & "  monitor " & fisMm & " mm fisicos, " & monW & "x" & monH & " px; janela " & winW & "x" & winH & " px; fator " & Format(k, "0.00") & " (" & modo & ")"
    Close #f
End Sub

' Fator (<= 1) para encolher a janela "titulo" (largura larguraPt pontos) em monitores grandes.
' 1) Se existir C:\MUTOH\escala_janelas.txt usa esse valor.
' 2) Se o tamanho em mm do monitor for fiavel (GetDeviceCaps/EDID), iguala o tamanho FISICO ao de um portatil de 15".
' 3) Se nao for fiavel (ex.: 309 mm num ecra de secretaria), usa so os pixels.
' Em ecras com muitos pixels (altura >= 1000) ou monitores grandes, a janela nunca passa de MAX_ALTURA_ECRA da altura do ecra.
Public Function FatorEcra(ByVal titulo As String, ByVal larguraPt As Double) As Double
    Dim h As LongPtr, hm As LongPtr, rf As RECT, mi As MONITORINFOEX_MR, dc As LongPtr
    Dim fisMm As Long, monW As Long, monH As Long, winW As Long, winH As Long
    Dim medido As Double, alvo As Double, dev As String, cap As Double, k As Double, modo As String, ppi As Double
    FatorEcra = 1
    On Error GoTo Fim
    h = FindWindowA(vbNullString, titulo)
    If h = 0 Then Exit Function
    GetWindowRect h, rf
    hm = MonitorFromWindow(h, 2)            ' MONITOR_DEFAULTTONEAREST
    mi.cbSize = Len(mi)
    If GetMonitorInfoA(hm, mi) = 0 Then Exit Function
    monW = mi.rcMonitor.Right - mi.rcMonitor.Left
    monH = mi.rcMonitor.Bottom - mi.rcMonitor.Top
    winW = rf.Right - rf.Left
    winH = rf.Bottom - rf.Top
    If monW < 600 Or monH < 400 Or winW < 100 Or winH < 100 Then Exit Function
    dev = mi.szDevice
    If InStr(dev, vbNullChar) > 0 Then dev = Left$(dev, InStr(dev, vbNullChar) - 1)
    dc = CreateDCA("DISPLAY", dev, vbNullString, 0)
    If dc <> 0 Then
        fisMm = GetDeviceCaps(dc, 4)        ' HORZSIZE: largura fisica em mm (pode vir errada)
        DeleteDC dc
    End If

    k = AjusteJanelas()
    If k > 0 Then
        modo = "valor fixo do ficheiro"
    Else
        modo = "pixels"
        k = 1
        ' tamanho fisico so se for fiavel (pixels logicos por polegada <= 140)
        If fisMm >= 150 And fisMm <= 1500 Then
            ppi = monW / (fisMm / 25.4)
            If ppi <= 140 Then
                modo = "mm do monitor"
                medido = winW / monW * fisMm            ' largura fisica atual da janela (mm)
                alvo = larguraPt * 4 / 3 * MM_POR_PX_REF
                If medido > 0 Then k = alvo / medido
                If fisMm > 450 Then k = k * 0.85          ' monitores grandes: mais pequenas (vistos de mais longe)
            Else
                fisMm = 0                                ' valor irreal: ignora
            End If
        Else
            fisMm = 0
        End If
        ' ecras com muitos pixels (ex.: 1920x1080 a 100 %) ou monitores grandes: limite de altura
        If monH >= 1000 Or fisMm > 450 Then
            cap = MAX_ALTURA_ECRA * monH / winH
            If cap < k Then k = cap
        End If
    End If
    If k > 1 Then k = 1
    If k < 0.4 Then k = 0.4
    FatorEcra = k
    RegistarEscala fisMm, monW, monH, winW, winH, k, modo
Fim:
End Function
' Poe a janela (pelo titulo) no centro da janela do CorelDRAW (um pouco para a direita), sempre DENTRO de um monitor.
' - So centra a 1.a vez de cada janela: depois o utilizador pode arrasta-la (para ver o desenho) e ela nao volta ao centro.
' - Se o Corel estiver minimizado ou fora do ecra (coordenadas absurdas), centra no monitor onde o Corel esta.
' - Nunca deixa a janela fora da area visivel do monitor.
Public Sub CentrarJanela(ByVal titulo As String, Optional ByVal modo As Long = 0)
    Dim h As LongPtr, hc As LongPtr, hm As LongPtr, rc As RECT, rf As RECT, mi As MONITORINFOEX_MR
    Dim x As Long, y As Long, w As Long, ht As Long, jaFoi As Boolean, corelOk As Boolean, larg As Long
    On Error Resume Next
    h = FindWindowA(vbNullString, titulo)
    If h = 0 Then Exit Sub
    GetWindowRect h, rf
    w = rf.Right - rf.Left: ht = rf.Bottom - rf.Top
    jaFoi = (InStr(mJanCentradas, ";" & CStr(h) & ";") > 0)
    hc = Application.AppWindow.Handle
    If jaFoi Then
        hm = MonitorFromWindow(h, 2)                 ' ja foi centrada: so garante que continua visivel
    Else
        If hc <> 0 Then
            If IsIconic(hc) = 0 Then
                GetWindowRect hc, rc
                corelOk = ((rc.Right - rc.Left) > 300 And (rc.Bottom - rc.Top) > 200 And rc.Left > -10000 And rc.Top > -10000)
            End If
            hm = MonitorFromWindow(hc, 2)
        Else
            rc.Left = Application.AppWindow.Left: rc.Top = Application.AppWindow.Top
            rc.Right = rc.Left + Application.AppWindow.Width: rc.Bottom = rc.Top + Application.AppWindow.Height
            corelOk = ((rc.Right - rc.Left) > 300 And (rc.Bottom - rc.Top) > 200 And rc.Left > -10000 And rc.Top > -10000)
            hm = MonitorFromWindow(h, 2)
        End If
    End If
    mi.cbSize = Len(mi)
    If GetMonitorInfoA(hm, mi) = 0 Then Exit Sub
    If Not jaFoi Then
        If Not corelOk Then rc = mi.rcWork            ' Corel minimizado/fora do ecra: centra no monitor (mesma posicao relativa)
        If rc.Left < mi.rcWork.Left Then rc.Left = mi.rcWork.Left      ' Corel maior que o monitor: usa so a parte visivel
        If rc.Top < mi.rcWork.Top Then rc.Top = mi.rcWork.Top
        If rc.Right > mi.rcWork.Right Then rc.Right = mi.rcWork.Right
        If rc.Bottom > mi.rcWork.Bottom Then rc.Bottom = mi.rcWork.Bottom
        larg = rc.Right - rc.Left
        x = rc.Left + (larg * POS_MENU_PCT) \ 100 - w \ 2                  ' centro da janela a POS_MENU_PCT % da largura do Corel (a direita da folha, ~150 px antes do painel Objetos)
        y = rc.Top + ((rc.Bottom - rc.Top) - ht) \ 2
        If modo = 1 Then x = rc.Left + larg \ 2 - w \ 2                                  ' mesmo ao centro do Corel
        If modo = 2 Then x = rc.Right - (larg * 21) \ 100 - w - 6: y = rc.Top + ((rc.Bottom - rc.Top) * 18) \ 100   ' canto direito, antes do painel Objetos
        If modo = 4 Then x = rc.Right - w - 18: y = rc.Bottom - ht - 18                              ' canto inferior direito do Corel (quadrado de editar)
        If modo = 8 Then x = rc.Left + larg \ 2 - w \ 2: y = rc.Top + ((rc.Bottom - rc.Top) - ht) \ 2 - (rc.Bottom - rc.Top) \ 10   ' NOVA FICHA: ao centro, um pouco mais acima
        If modo = 5 Then x = rc.Left + (larg * 74) \ 100 - w \ 2                                     ' menu das AREAS: mais encostado a direita (antes do painel Objetos)
        If modo = 7 Then x = rc.Left + (larg * 74) \ 100 - w \ 2: y = rc.Top + ((rc.Bottom - rc.Top) * 12) \ 100   ' janela de REVER: no sitio do menu das areas, em cima
        If modo = 6 Then                                                                              ' ao centro do MONITOR (janela de concluido)
            x = mi.rcWork.Left + ((mi.rcWork.Right - mi.rcWork.Left) - w) \ 2
            y = mi.rcWork.Top + ((mi.rcWork.Bottom - mi.rcWork.Top) - ht) \ 2
        End If
        mJanCentradas = mJanCentradas & ";" & CStr(h) & ";"
        If Len(mJanCentradas) > 400 Then mJanCentradas = Right$(mJanCentradas, 200)
    Else
        x = rf.Left: y = rf.Top
    End If
    ' dentro da area visivel do monitor (a barra de titulo tem de ficar sempre acessivel)
    If x + w > mi.rcWork.Right Then x = mi.rcWork.Right - w
    If y + ht > mi.rcWork.Bottom Then y = mi.rcWork.Bottom - ht
    If x < mi.rcWork.Left Then x = mi.rcWork.Left
    If y < mi.rcWork.Top Then y = mi.rcWork.Top
    If x <> rf.Left Or y <> rf.Top Then SetWindowPos h, 0, x, y, 0, 0, &H1 Or &H4 Or &H10   ' SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE
End Sub

Private Function QtdDe(ByVal i As Long) As Long
    On Error Resume Next
    QtdDe = mQtd(i)
    If QtdDe < 1 Then QtdDe = 1
End Function

' Quantas vezes o RIP repete o plano (uma so folha com o plano; as copias por plano estao em QPlano)
Public Function NObjetos() As Long
    On Error Resume Next
    NObjetos = 0
    NObjetos = UBound(mQtd)
End Function

Public Function PreviewObj(ByVal i As Long) As String
    On Error Resume Next
    PreviewObj = mPrevObj(i)
End Function

' Linha da janela de rever: "Objeto 1: 3 planos (2 por plano)"
Public Function LinhaObjeto(ByVal i As Long) As String
    Dim np As Long, qp As Long
    On Error Resume Next
    np = PlanosDe(i): If np < 1 Then np = 1
    qp = QPlano(i): If qp < 1 Then qp = 1
    LinhaObjeto = "Objeto " & i & ": " & np & IIf(np = 1, " plano", " planos") & " (" & qp & " por plano)"
End Function

Public Function PlanosAImprimir() As Long
    Dim i As Long, s As Long
    On Error Resume Next
    PlanosAImprimir = mRepet
    If mRepet > 0 Then          ' total de planos a imprimir = soma dos planos de cada objeto
        For i = LBound(mRepetO) To UBound(mRepetO)
            s = s + mRepetO(i)
        Next i
        If s > 0 Then PlanosAImprimir = s
    End If
    If PlanosAImprimir < 1 Then
        For i = 1 To UBound(mQtd)
            If QtdDe(i) > PlanosAImprimir Then PlanosAImprimir = QtdDe(i)
        Next i
    End If
    If PlanosAImprimir < 1 Then PlanosAImprimir = 1
End Function

' Quantas vezes o RIP repete o plano do objeto i
Public Function PlanosDe(ByVal i As Long) As Long
    On Error Resume Next
    PlanosDe = 1
    PlanosDe = mRepetO(i)
    If PlanosDe < 1 Then PlanosDe = 1
End Function

' copias do objeto i que vao no plano unico
Private Function QPlano(ByVal i As Long) As Long
    On Error Resume Next
    QPlano = QtdDe(i)
    If mRepet > 0 Then QPlano = mQPl(i)
    If QPlano < 1 Then QPlano = 1
End Function

' Escolhe o menor numero de repeticoes R tal que as copias (quantidade / R, arredondado para cima) cabem num so plano
Private Sub CalcularRepeticoes(ByVal pecas As Collection)
    Dim n As Long, i As Long, k As Long, mg As Double, rolos(1 To 3) As Double, kEsc As Long
    Dim w() As Double, h() As Double, rl() As Long, und As cdrUnit
    Dim x As Double, y As Double, ww As Double, hh As Double, menor As Double, maior As Double, util As Double, larg As Double
    Dim qmax As Long, lo As Long, hi As Long, mid As Long
    On Error GoTo Falha
    n = pecas.Count
    ReDim mQPl(1 To n): ReDim w(1 To n): ReDim h(1 To n): ReDim rl(1 To n): ReDim mRepetO(1 To n)
    ReDim mSimIW(1 To n): ReDim mSimIH(1 To n)
    For i = 1 To n
        mQPl(i) = QtdDe(i)
        If mQPl(i) > qmax Then qmax = mQPl(i)
    Next i
    mRepet = 1
    und = ActiveDocument.Unit: ActiveDocument.Unit = cdrMillimeter
    mg = MargemPlan()
    rolos(1) = ROLO_1: rolos(2) = ROLO_2: rolos(3) = ROLO_3
    For i = 1 To n
        pecas(i).GetBoundingBox x, y, ww, hh, False
        If ww < hh Then menor = ww Else menor = hh
        If Not PERMITIR_RODAR Then menor = ww
        For k = 1 To 3
            If menor <= rolos(k) - 2 * mg + 0.001 Then rl(i) = k: Exit For
        Next k
        If rl(i) > kEsc Then kEsc = rl(i)
    Next i
    If kEsc = 0 Then GoTo Fim
    util = rolos(kEsc) - 2 * mg
    For i = 1 To n
        If rl(i) > 0 Then
            pecas(i).GetBoundingBox x, y, ww, hh, False
            If ww < hh Then menor = ww: maior = hh Else menor = hh: maior = ww
            If maior <= util + 0.001 Then larg = maior Else larg = menor
            If PERMITIR_RODAR And Abs(ww - larg) > 0.001 Then
                w(i) = hh: h(i) = ww
            Else
                w(i) = ww: h(i) = hh
            End If
            ' 08/12 20:40 (Pedro, ficha 0301: plano das pizzas com 6+4, faltavam 2): a planificacao arruma os rotulos pela
            ' medida do CORTE (o bleed vai para o espaco entre as pecas) - a simulacao tem de fazer igual, senao calcula
            ' menos copias por plano (5 por fila em vez de 6) e a ultima fila fica incompleta
            SimInsetsRot i, w(i), h(i)
        End If
    Next i
    ' cada objeto tem o SEU numero de repeticoes: o menor R tal que as copias desse objeto (quantidade / R) cabem num plano de MAX_PLANO mm
    mRepet = 1
    For i = 1 To n
        mRepetO(i) = 1
        If w(i) > 0 Then
            lo = 1: hi = QtdDe(i): If hi < 1 Then hi = 1
            Do While lo < hi
                mid = (lo + hi) \ 2
                If PlanosSimulados(w, h, n, util, mid, i) <= 1 Then hi = mid Else lo = mid + 1
            Loop
            mRepetO(i) = lo
        End If
        If mRepetO(i) > mRepet Then mRepet = mRepetO(i)
        mQPl(i) = (QtdDe(i) + mRepetO(i) - 1) \ mRepetO(i)
    Next i
    PreencherFalhas w, h, n, util      ' nunca deixar espacos vazios no plano: faz mais pecas
    mRepet = 1
    For i = 1 To n
        If mRepetO(i) > mRepet Then mRepet = mRepetO(i)
    Next i
Fim:
    ActiveDocument.Unit = und
    Exit Sub
Falha:
    mRepet = 1
    For i = 1 To n
        mQPl(i) = QtdDe(i)
        mRepetO(i) = 1
    Next i
    Resume Fim
End Sub

' Simula a arrumacao em filas (igual a planificacao) com cnt(i) copias de cada objeto: devolve os planos e as filas usadas
Private Function SimFilas(w() As Double, h() As Double, ByVal n As Long, ByVal util As Double, cnt() As Long, ByRef nFilas As Long) As Long
    Dim ord() As Long, i As Long, j As Long, tt As Long, q As Long, tot As Long
    Dim fY() As Double, fH() As Double, fU() As Double, nF As Long, nP As Long, ok As Boolean
    ReDim ord(1 To n)
    For i = 1 To n
        ord(i) = i
        If w(i) > 0 Then tot = tot + cnt(i)
    Next i
    For i = 2 To n
        tt = ord(i): j = i - 1
        Do While j >= 1
            If h(ord(j)) >= h(tt) Then Exit Do
            ord(j + 1) = ord(j): j = j - 1
        Loop
        ord(j + 1) = tt
    Next i
    ReDim fY(1 To tot + 2): ReDim fH(1 To tot + 2): ReDim fU(1 To tot + 2)
    For i = 1 To n
        tt = ord(i)
        If w(tt) > 0 Then
            For q = 1 To cnt(tt)
                If h(tt) > MaxPl(tt) + 0.001 Then
                    nP = nP + 1
                Else
                    ok = False
                    For j = 1 To nF
                        If fU(j) + AfastX() + w(tt) <= UtilDe(tt, util) - SimIW(tt) + 0.001 Then fU(j) = fU(j) + AfastX() + w(tt): ok = True: Exit For
                    Next j
                    If Not ok Then
                        If nF = 0 Then
                            nP = nP + 1: nF = 1: fY(1) = 0
                        ElseIf fY(nF) + fH(nF) + AfastY() + h(tt) > MaxPl(tt) - SimIH(tt) + 0.001 Then
                            nP = nP + 1: nF = 1: fY(1) = 0
                        Else
                            nF = nF + 1: fY(nF) = fY(nF - 1) + fH(nF - 1) + AfastY()
                        End If
                        fH(nF) = h(tt): fU(nF) = w(tt)
                    End If
                End If
            Next q
        End If
    Next i
    nFilas = nF
    SimFilas = nP
End Function

' 08/12 20:40: rotulos - tira a w/h o bleed que sai do corte (igual a planificacao: insL/insR/insT/insB)
Private Sub SimInsetsRot(ByVal i As Long, ByRef w As Double, ByRef h As Double)
    Dim bA As Double, bB As Double
    On Error Resume Next
    mSimIW(i) = 0: mSimIH(i) = 0
    If Not RotOn(i) Then Exit Sub
    bA = mLista(i): bB = bA
    If CantoDe(i) Then bB = SANGRIA_NORMAL
    If CorteDe(i) = "C" And LeadDe(i) > 0 Then bA = bA - LeadDe(i): bB = bB - LeadDe(i)
    If bA < 0 Then bA = 0
    If bB < 0 Then bB = 0
    If w - bA - bB > 1 And h - bA - bB > 1 Then
        w = w - bA - bB: h = h - bA - bB
        mSimIW(i) = bA + bB: mSimIH(i) = bA + bB
        LogServico "repeticoes rotulos obj " & i & ": pela medida do corte " & Format(w, "0") & " x " & Format(h, "0") & " mm"
    End If
End Sub
Private Function SimIW(ByVal i As Long) As Double
    On Error Resume Next
    SimIW = mSimIW(i)
End Function
Private Function SimIH(ByVal i As Long) As Double
    On Error Resume Next
    SimIH = mSimIH(i)
End Function

' Enche os espacos que sobram nas filas do plano com mais copias (e preferivel imprimir a mais que deixar vazios)
Private Sub PreencherFalhas(w() As Double, h() As Double, ByVal n As Long, ByVal util As Double)
    ' cada objeto tem o seu plano: enche as sobras das filas desse plano com mais copias do MESMO objeto
    Dim cnt() As Long, i As Long, nF0 As Long, nF1 As Long, volta As Long
    On Error Resume Next
    For i = 1 To n
        If w(i) > 0 And PlanoCurto(i) Then     ' 01/12 17:35: so objetos com planos curtos (os maiores vao todos juntos no rolo)
            ReDim cnt(1 To n)
            cnt(i) = mQPl(i)
            If SimFilas(w, h, n, util, cnt, nF0) = 1 Then
                ' 07/12 16:15 (Pedro): ROTULOS = plano sempre cheio ate ao maximo (500/600 mm), mais filas se couberem,
                ' e menos repeticoes no RIP (ex.: tucanos 301x132 so iam 6 por plano em 289 mm).
                For volta = 1 To 1000
                    cnt(i) = cnt(i) + 1
                    If RotOn(i) Then
                        If SimFilas(w, h, n, util, cnt, nF1) <> 1 Then cnt(i) = cnt(i) - 1: Exit For
                    ElseIf Not (SimFilas(w, h, n, util, cnt, nF1) = 1 And nF1 = nF0) Then
                        cnt(i) = cnt(i) - 1: Exit For
                    End If
                Next volta
                mQPl(i) = cnt(i)
                If RotOn(i) And cnt(i) > 0 Then
                    mRepetO(i) = (QtdDe(i) + cnt(i) - 1) \ cnt(i): If mRepetO(i) < 1 Then mRepetO(i) = 1
                End If
            End If
        End If
    Next i
End Sub

' Quantos planos (de no maximo MAX_PLANO) dao as copias com repeticao R (mesma arrumacao em filas da planificacao). Para ao passar de 1.
Private Function PlanosSimulados(w() As Double, h() As Double, ByVal n As Long, ByVal util As Double, ByVal R As Long, Optional ByVal soObj As Long = 0) As Long
    Dim ord() As Long, i As Long, j As Long, t As Long, q As Long, c As Long, tot As Long
    Dim fY() As Double, fH() As Double, fU() As Double, nF As Long, nP As Long, ok As Boolean
    ReDim ord(1 To n)
    For i = 1 To n
        ord(i) = i
        If w(i) > 0 Then tot = tot + (QtdDe(i) + R - 1) \ R
    Next i
    For i = 2 To n
        t = ord(i): j = i - 1
        Do While j >= 1
            If h(ord(j)) >= h(t) Then Exit Do
            ord(j + 1) = ord(j): j = j - 1
        Loop
        ord(j + 1) = t
    Next i
    ReDim fY(1 To tot + 2): ReDim fH(1 To tot + 2): ReDim fU(1 To tot + 2)
    For i = 1 To n
        t = ord(i)
        If w(t) > 0 And (soObj = 0 Or t = soObj) Then
            c = (QtdDe(t) + R - 1) \ R
            For q = 1 To c
                If h(t) > MaxPl(t) + 0.001 Then
                    nP = nP + 1
                Else
                    ok = False
                    For j = 1 To nF
                        If fU(j) + AfastX() + w(t) <= UtilDe(t, util) - SimIW(t) + 0.001 Then fU(j) = fU(j) + AfastX() + w(t): ok = True: Exit For
                    Next j
                    If Not ok Then
                        If nF = 0 Then
                            nP = nP + 1: nF = 1: fY(1) = 0
                        ElseIf fY(nF) + fH(nF) + AfastY() + h(t) > MaxPl(t) - SimIH(t) + 0.001 Then
                            nP = nP + 1: nF = 1: fY(1) = 0
                        Else
                            nF = nF + 1: fY(nF) = fY(nF - 1) + fH(nF - 1) + AfastY()
                        End If
                        fH(nF) = h(t): fU(nF) = w(t)
                    End If
                End If
                If nP > 1 Then PlanosSimulados = nP: Exit Function
            Next q
        End If
    Next i
    PlanosSimulados = nP
End Function

' Cada objeto tem o SEU plano (nunca se misturam objetos diferentes no mesmo plano): com R repeticoes, as copias de
' cada objeto (quantidade / R, arredondado para cima) tem de caber, sozinhas, num so plano
Private Function CabemSeparados(w() As Double, h() As Double, ByVal n As Long, ByVal util As Double, ByVal R As Long) As Boolean
    Dim i As Long
    For i = 1 To n
        If w(i) > 0 Then
            If PlanosSimulados(w, h, n, util, R, i) > 1 Then Exit Function
        End If
    Next i
    CabemSeparados = True
End Function

' Objeto a que pertence a peca T da planificacao (copias da mesma quantidade partilham o objeto)
' Grupo de planificacao da peca: 0 = vai tudo no mesmo plano; os rotulos tem um plano so deles (um por objeto)
' Grupo de planificacao: pecas de grupos diferentes NUNCA vao no mesmo plano.
' Um grupo por tipo de material (cada material tem os seus planos e o seu PDF) e um grupo so para cada objeto de rotulos.
Private Function GrpDe(ByVal T As Long) As Long
    Dim o As Long
    On Error Resume Next
    o = ObjDe(T)
    ' 01/12 17:03 (Pedro): nunca misturar objetos diferentes no mesmo plano - cada objeto tem os SEUS planos, todos
    ' iguais (o RIP repete-os), mesmo que saiam pecas a mais. Ordem: por material, e dentro do material por objeto.
    ' 01/12 17:35 (Pedro): isso so nos planos CURTOS (rotulos, Roland/GraphTech ate 500 mm). Os objetos maiores
    ' (sem limite de plano) vao TODOS juntos no mesmo rolo do seu material; acima de 5 m entra o fator de escala.
    If RotOn(o) Then
        GrpDe = 100000 + o
    ElseIf PlanoCurto(o) Then
        GrpDe = MatIdx(o) * 1000 + o
    Else
        GrpDe = MatIdx(o) * 1000
        ' 08/12 (Pedro): se o plano do material passa os 8 m, as pecas com contorno vao para um plano (PDF) so delas
        If ComContorno(o) Then If SepCorteMat(MatIdx(o)) Then GrpDe = GrpDe + 500
        ' 08/12 14:04 (Pedro: "nao tem logica um plano separado dos outros"): quando o material nao cabe num plano,
        ' as copias de cada objeto ficam juntas (cada objeto nos seus planos), nao repartidas pelos planos dos outros
        If MatIdx(o) >= 0 And MatIdx(o) <= 999 Then If mPorObj(MatIdx(o)) And o < 500 Then GrpDe = GrpDe + o
    End If
End Function

Private Function ComContorno(ByVal o As Long) As Boolean
    On Error Resume Next
    ComContorno = (CorteDe(o) = "C")
End Function

Private Function SepCorteMat(ByVal mt As Long) As Boolean
    On Error Resume Next
    If mt >= 0 And mt <= 999 Then SepCorteMat = mSepCorte(mt)
End Function

' comprimento maximo do plano da peca T (com o equilibrio dos grupos grandes, se houver)
Private Function LimPl(ByVal T As Long) As Double
    Dim kk As Long
    On Error Resume Next
    LimPl = MaxPl(ObjDe(T))
    If RotOn(ObjDe(T)) Or PlanoCurto(ObjDe(T)) Then Exit Function
    kk = GrpDe(T)
    If kk >= 0 And kk <= 30000 Then If mLimG(kk) > 0 And mLimG(kk) < LimPl Then LimPl = mLimG(kk)
End Function

' 0 = peca com contorno (vai primeiro no plano), 1 = as outras
Private Function OrdCorte(ByVal T As Long) As Long
    Dim o As Long
    On Error Resume Next
    o = ObjDe(T)
    If RotOn(o) Or PlanoCurto(o) Then Exit Function
    If Not ComContorno(o) Then OrdCorte = 1
End Function

' Plano curto = objeto com comprimento maximo de plano (rotulos, Roland, GraphTech): tem planos so dele
Private Function PlanoCurto(ByVal o As Long) As Boolean
    On Error Resume Next
    PlanoCurto = (MaxPl(o) < MAX_PLANO_LONGO - 0.001)
End Function

Private Function ObjDe(ByVal T As Long) As Long
    ObjDe = T
    If mContAtivo Then
        On Error Resume Next
        ObjDe = mPecaObj(T)
    End If
End Function

Private Function QtdTotal() As Long
    Dim i As Long, t As Long
    On Error Resume Next
    For i = 1 To UBound(mQtd)
        t = t + QtdDe(i)
    Next i
    If t < 1 Then t = 1
    QtdTotal = t
End Function

' Exporta uma imagem pequena dos objetos para mostrar na janela
' idx = numero do objeto: CADA objeto tem o seu ficheiro. Com um ficheiro so, todas as miniaturas
' da janela de rever ficavam com a imagem do ultimo objeto (era sempre o mesmo ficheiro por cima).
Private Function GerarPreview(ByVal sr As ShapeRange, ByVal w As Double, ByVal h As Double, Optional ByVal idx As Long = 0) As String
    Dim p As String
    On Error Resume Next
    sr(1).Page.Activate      ' a imagem sai em branco se a pagina ativa nao for a do objeto (ex.: depois de voltar atras)
    On Error GoTo 0
    p = Environ("TEMP") & "\mutoh_prev"
    If idx > 0 Then p = p & "_obj" & idx
    GerarPreview = ExportarSel(sr, p & ".jpg", 800)
End Function

Private Function ObterAlvos() As Collection
    Dim c As New Collection
    Dim s As Shape
    ' So o que esta SELECIONADO. Sem nada selecionado devolve vazio e aparece o aviso (Pedro 01/12 13:45:
    ' "nao quero que selecione automaticamente" - antes apanhava todos os grupos da pagina).
    If ActiveSelectionRange.Count > 0 Then
        For Each s In ActiveSelectionRange
            c.Add s
        Next s
    End If
    Set ObterAlvos = c
End Function

' Miras de canto so nos cortes em RETANGULO. Contorno (leva as miras da Roland / retangulo a volta), rotulos ou
' corte na plotter (miras Roland): nunca leva miras, seja qual for o tamanho.
Private Function SemMDe(ByVal i As Long) As Boolean
    On Error Resume Next
    SemMDe = mSemM(i)
    If mRots(i) Then SemMDe = True
    If CorteDe(i) = "C" Then SemMDe = True
    If Entra(i, "PLOT") Then SemMDe = True
    If Entra(i, "GRAPH") Then SemMDe = True     ' GraphTech (por configurar): sem miras
End Function
Private Function AfastX() As Double
    If mAfSet Then AfastX = mAfX Else AfastX = ESPACO_PECAS
End Function
Private Function AfastY() As Double
    If mAfSet Then AfastY = mAfY Else AfastY = ESPACO_PECAS
End Function

'------------------------------------------------------- Sangria e miras ---
Private Function AplicarSangriaEMiras(ByVal alvos As Collection, ByVal modo As Long) As Collection
    Dim sa As Double
    Dim res As New Collection: mPecasTxt = ""
    Dim s As Shape, miras As ShapeRange, peca As ShapeRange, g As Shape
    Dim x As Double, y As Double, w As Double, h As Double
    Dim cx As Double, cy As Double, f As Double
    Dim idx As Long
    Dim fundo As Shape, fx As Double, fy As Double, fw As Double, fh As Double
    Dim x2 As Double, y2 As Double, w2 As Double, h2 As Double
    Dim sw As Shape, bl As Shape, tmpR As ShapeRange, feito As Boolean
    Dim mx As Double, my As Double, mw As Double, mh As Double
    If alvos.Count > 0 Then ReDim mFsx(1 To alvos.Count): ReDim mFsy(1 To alvos.Count)

    For Each s In alvos
        idx = idx + 1
        mFsx(idx) = 1: mFsy(idx) = 1
        mSangria = mLista(idx)
        sa = mSangria - BlApDe(idx)       ' o que falta aplicar (ao editar no Corel ja pode ter ido parte)
        ' Medida real = caixa do objeto ANTES da sangria (sem contar contornos)
        s.GetBoundingBox x, y, w, h, False
        CaixaReal idx, s, CantoDe(idx), mx, my, mw, mh    ' 01/12 18:57: medida real (sem bleed) para as miras
        mPecasTxt = mPecasTxt & Format(w, "0") & " x " & Format(h, "0") & " mm (bleed " & mSangria & " mm" & IIf(CantoDe(idx), " esq./baixo", "") & ")" & IIf(Len(mPlacas(idx)) > 0, " - " & mPlacas(idx), "") & IIf(Len(mDescs(idx)) > 0, " - " & mDescs(idx), "") & IIf(QtdDe(idx) > 1, "  x" & QtdDe(idx), "") & vbLf: cx = x + w / 2
        cy = y + h / 2

        ' imagem (so imagens): o bleed e a propria imagem a crescer 'bleed' mm para cada lado, sem manter a proporcao,
        ' sem calculos nem PowerShell. A imagem original cresce; o contorno de corte continua a ser o da imagem original.
        feito = False
        Set sw = s
        ' Bleed de imagem: a PROPRIA imagem cresce o bleed para cada lado (sem manter a proporcao, sem efeito de cores).
        ' O corte e sempre o contorno do objeto VERDADEIRO (imagem original, ver refCnt / mOrig), mesmo que corte parte da imagem.
        If sa <> 0 And CantoDe(idx) Then
            ' bleed so para a esquerda e para baixo: o canto de cima a direita fica no sitio
            Dim exC As Double
            exC = SANGRIA_NORMAL: If BlApDe(idx) > 0 Then exC = 0
            If TraceContorno.SoImagem(s) Then
                CrescerCanto s, sa, False, exC     ' 06/12 (Pedro): UMA so imagem, esticada (o corte ja foi feito na imagem real)
            ElseIf modo = MODO_PROPORCIONAL Then
                CrescerCanto s, sa, True, exC
            Else
                ' 01/12 18:57 (Pedro): vetores - so o limite de fora cresce, o miolo (texto, interior) nao mexe
                Set mBleedSolto = Nothing
                CrescerCantoVet s, mSangria, SANGRIA_NORMAL
                Set sw = JuntarBleed(s)
            End If
            feito = True
            LogServico "bleed " & Format(mSangria, "0.#") & " mm esquerda e baixo + " & SANGRIA_NORMAL & " mm direita e cima: " & Format(w, "0") & "x" & Format(h, "0") & _
                       " -> " & Format(w + sa + exC, "0") & "x" & Format(h + sa + exC, "0")
        ElseIf sa <> 0 And TraceContorno.SoImagem(s) Then
            ' 06/12 (Pedro): UMA so imagem, esticada 'sa' mm para cada lado (sem proporcao). O corte e calculado
            ' antes, na imagem real (mOrig), e nao mexe com o bleed.
            ' 06/12 18:50 (Pedro): a imagem estende-se 'sa' mm a toda a volta do corte (adapta-se ao corte; as pontas
            ' nao ficam cortadas). So se nao der, fica esticada como antes.
            Dim ext As Shape
            Set ext = TraceContorno.EstenderImagem(s, sa)
            If ext Is Nothing Then
                LogServico "bleed estendido nao saiu (" & TraceContorno.UltimoErro & "): imagem esticada"
                s.SetSizeEx cx, cy, w + 2 * sa, h + 2 * sa
            Else
                Set s = ext: Set sw = ext
            End If
            feito = True
            LogServico "bleed " & Format(mSangria, "0.#") & " mm: imagem " & IIf(ext Is Nothing, "esticada ", "estendida a volta do corte ") & Format(w, "0") & "x" & Format(h, "0") & _
                       " -> " & Format(w + 2 * mSangria, "0") & "x" & Format(h + 2 * mSangria, "0")
        End If

        If Not feito Then
        Select Case modo
            Case MODO_ESTICAR
                ' Cresce só a mancha exterior (maior objeto de fundo); o que está
                ' por cima, bitmaps incluídos, não é mexido. Se o objeto for só
                ' uma imagem, é a própria imagem que cresce.
                Set fundo = FundoMaior(s)
                fundo.GetBoundingBox fx, fy, fw, fh, False
                Set mBleedSolto = Nothing
                CrescerFundo s, fundo, mSangria    ' vetores: refaz sempre do zero
                Set sw = JuntarBleed(s)            ' 01/12: forma solta -> agrupa com o fundo do bleed (senao o bleed ficava para tras no rolo)
            Case MODO_PROPORCIONAL
                f = (w + 2 * sa) / w
                If (h + 2 * sa) / h > f Then f = (h + 2 * sa) / h
                s.SetSizeEx cx, cy, w * f, h * f
        End Select
        End If

        ' O contorno de corte (trace) e SEMPRE o da imagem original: o bleed e para ficar maior que o corte.
        ' (mFsx/mFsy ficam a 1: o contorno nao cresce com o bleed)

        If SemMDe(idx) Then
            sw.Name = "Peca"
            res.Add sw
        Else
            Set miras = DesenharMiras(sw.Layer, mx, my, mw, mh, CantoDe(idx))   ' 01/12 18:57: medida real
            Set peca = New ShapeRange
            peca.Add sw
            peca.AddRange miras
            Set g = peca.Group
            g.Name = "Peca"
            res.Add g
        End If
    Next s
    Set AplicarSangriaEMiras = res
End Function

' A mancha maior (maior área) dentro de um grupo; entra em subgrupos
Private Function FundoMaior(ByVal s As Shape) As Shape
    Dim c As Shape, melhor As Shape, pas As Long
    Dim x As Double, y As Double, w As Double, h As Double, a As Double, amax As Double
    If s.Type <> cdrGroupShape Then Set FundoMaior = s: Exit Function
    ' 1.o passo: so formas com enchimento ou imagens (a imagem/fundo cresce).
    ' As linhas de corte (sem enchimento / CutContour) ficam de fora: tem o mesmo tamanho da imagem e
    ' nao podem crescer, senao o corte sai por fora (bleed no corte em vez de na imagem).
    ' 2.o passo (so se nao houver nenhuma): qualquer forma.
    For pas = 1 To 2
        amax = 0: Set melhor = Nothing
        For Each c In s.Shapes
            If pas = 2 Or Not EhLinhaCorte(c) Then
                c.GetBoundingBox x, y, w, h, False
                a = w * h
                ' em empate (mesmo tamanho) fica a de baixo = o fundo (Shapes vem de cima para baixo)
                If a >= amax - 0.01 Then amax = a: Set melhor = c
            End If
        Next c
        If Not melhor Is Nothing Then Exit For
    Next pas
    If melhor Is Nothing Then Set FundoMaior = s Else Set FundoMaior = FundoMaior(melhor)
End Function

' Bleed: as formas exteriores do objeto (as caixas de cor que fazem a silhueta) crescem
' 'sang' mm para FORA, cada uma com a sua cor. O que esta por dentro (letras, icones) nao
' e mexido, a linha de corte fica onde esta, e os lados onde duas caixas se encostam tambem
' nao crescem: a juntura entre as cores fica no sitio e a silhueta toda (soldadura) cresce o bleed.
Private Sub CrescerFundo(ByVal s As Shape, ByVal fundo As Shape, ByVal sang As Double)
    Dim n As Long, fx As Double, fy As Double, fw As Double, fh As Double, gap As Double
    On Error Resume Next
    ' 09/12 (Pedro): o objeto ja traz a SUA linha de corte e ela esta por fora do desenho -> o bleed conta a partir
    ' dessa linha: o desenho cresce o que falta ate a linha + o bleed (senao o bleed ficava curto ou ate dentro do corte)
    If sang > 0 Then
        gap = FolgaCorte(s)
        If gap > 0.05 Then
            LogServico "bleed " & Format(sang, "0.#") & " mm a contar da linha de corte do ficheiro (esta " & Format(gap, "0.0#") & " mm por fora do desenho)"
            sang = sang + gap
        End If
    End If
    n = CrescerExteriores(s, sang)   ' apaga os fundos antigos e faz os novos (pode ser chamado as vezes que for)
    If n > 0 Then Exit Sub
    If sang <= 0 Then Exit Sub
    ' nao identifiquei formas exteriores: cresce o fundo maior a toda a volta
    fundo.GetBoundingBox fx, fy, fw, fh, False
    fundo.SetSizeEx fx + fw / 2, fy + fh / 2, fw + 2 * sang, fh + 2 * sang
    LogServico "bleed " & Format(sang, "0.#") & " mm: fundo " & Format(fw, "0") & "x" & Format(fh, "0") & _
               " -> " & Format(fw + 2 * sang, "0") & "x" & Format(fh + 2 * sang, "0") & " (forma unica)"
End Sub

' Bleed das formas exteriores: por TRAS de cada caixa de cor fica uma copia 'sang' mm maior,
' com a mesma cor e sem traco. As caixas originais nao mexem, por isso a junta entre as cores
' fica onde estava; e como a copia cresce a toda a volta, os degraus da silhueta (onde uma caixa
' e mais larga do que a de baixo) tambem levam tinta. Chamam-se "BleedEasy" e sao apagadas e
' refeitas de cada vez, por isso mudar o valor ou repetir nao soma bleeds.
Private Function CrescerExteriores(ByVal s As Shape, ByVal sang As Double, Optional ByVal canto As Boolean = False, _
                                   Optional ByVal ex As Double = SANGRIA_NORMAL) As Long
    Const TOL As Double = 0.5
    Dim lst As Collection, i As Long, j As Long, n As Long, sh As Shape, dup As Shape, atras As Shape
    Dim bx() As Double, by() As Double, bw() As Double, bh() As Double, ext() As Boolean
    Dim z As Long, zmax As Long
    On Error Resume Next
    LimparBleed s
    If sang <= 0 Then Exit Function
    Set lst = New Collection
    RecolherCheias s, lst
    n = lst.Count
    If n = 0 Then Exit Function
    ReDim bx(1 To n): ReDim by(1 To n): ReDim bw(1 To n): ReDim bh(1 To n): ReDim ext(1 To n)
    For i = 1 To n
        lst(i).GetBoundingBox bx(i), by(i), bw(i), bh(i), False
        ext(i) = True
    Next i
    ' fora as que estao dentro de outra (letras, icones): essas nao levam bleed
    For i = 1 To n
        For j = 1 To n
            If i <> j Then
                If bx(i) >= bx(j) - TOL And by(i) >= by(j) - TOL And _
                   bx(i) + bw(i) <= bx(j) + bw(j) + TOL And by(i) + bh(i) <= by(j) + bh(j) + TOL And _
                   bw(j) * bh(j) > bw(i) * bh(i) + 1 Then ext(i) = False
            End If
        Next j
    Next i
    ' a copia tem de ficar atras de TODAS as formas originais: procura a que esta mais atras
    Set atras = Nothing: zmax = -1
    For i = 1 To n
        z = -1: z = lst(i).ZOrder
        If z > zmax Then zmax = z: Set atras = lst(i)
    Next i
    For i = 1 To n
        If ext(i) Then
            Set sh = lst(i)
            Set dup = Nothing
            Set dup = sh.Duplicate(0, 0)
            If Not dup Is Nothing Then
                If canto Then
                    ' "esquerda e baixo": a copia cresce 'sang' para a esquerda e para baixo e 'ex' para a direita e para cima
                    dup.SetBoundingBox bx(i) - sang, by(i) - sang, bw(i) + sang + ex, bh(i) + sang + ex, False
                ElseIf Not BleedExato(sh, dup, sang) Then
                    dup.SetBoundingBox bx(i) - sang, by(i) - sang, bw(i) + 2 * sang, bh(i) + 2 * sang, False
                End If
                MioloNoSitio sh, dup                 ' 01/12 18:05: so o limite de fora cresce; os buracos (miolo) ficam onde estavam
                dup.Outline.SetNoOutline
                dup.Name = "BleedEasy"
                If Not atras Is Nothing Then dup.OrderBackOf atras Else dup.OrderBackOf sh
                If s.Type <> cdrGroupShape Then
                    If mBleedSolto Is Nothing Then Set mBleedSolto = New ShapeRange
                    mBleedSolto.Add dup
                End If
                CrescerExteriores = CrescerExteriores + 1
                If canto Then
                    LogServico "bleed " & Format(sang, "0.#") & " mm esq./baixo + " & Format(ex, "0.#") & " mm dir./cima: fundo atras de " & _
                               Format(bw(i), "0") & "x" & Format(bh(i), "0") & " com " & Format(bw(i) + sang + ex, "0") & "x" & Format(bh(i) + sang + ex, "0")
                Else
                    LogServico "bleed " & Format(sang, "0.#") & " mm: fundo atras de " & Format(bw(i), "0") & "x" & Format(bh(i), "0") & _
                               " com " & Format(bw(i) + 2 * sang, "0") & "x" & Format(bh(i) + 2 * sang, "0")
                End If
            End If
        End If
    Next i
End Function

' 01/12 16:46 (Pedro): o bleed das formas com cantos redondos nao ficava igual a volta (a copia era so
' esticada pela caixa, e os cantos saiam com outra curva). Agora a copia passa a ter a forma EXATA do
' contorno da forma 'sang' mm para fora (contorno do Corel). Imagens e falhas: fica a copia esticada.
Private Function BleedExato(ByVal sh As Shape, ByVal dup As Shape, ByVal sang As Double) As Boolean
    Dim tmp As Shape, oT As Object, ef As Object, sep As Object, best As Shape, c As Shape, k As Long
    Dim xx As Double, yy As Double, ww As Double, hh As Double, area As Double, oD As Object, oB As Object
    Dim j As Long, sx As Double, sy As Double, sw As Double, sth As Double
    On Error Resume Next
    If sh.Type = cdrBitmapShape Or dup.Type = cdrBitmapShape Then Exit Function
    Set tmp = sh.Duplicate(0, 0)
    If tmp Is Nothing Then Exit Function
    tmp.Outline.SetNoOutline
    tmp.MoveToLayer sh.Layer          ' fora do grupo (o contorno do Corel nao se aplica dentro de grupos)
    Err.Clear
    Set oT = tmp
    Set ef = oT.CreateContour(2, sang, 1)       ' 2 = contorno para fora
    If Err.Number <> 0 Or ef Is Nothing Then Err.Clear: tmp.Delete: Exit Function
    Set sep = ef.Separate
    If Err.Number <> 0 Or sep Is Nothing Then Err.Clear: tmp.Delete: Exit Function
    ' a forma do contorno: a maior (se vier num grupo, a maior la de dentro)
    area = -1
    For k = 1 To sep.Count
        Set c = sep(k)
        If c.Type = cdrGroupShape Then
            For j = 1 To c.Shapes.Count
                c.Shapes(j).GetBoundingBox xx, yy, ww, hh, False
                If ww * hh > area Then area = ww * hh: Set best = c.Shapes(j)
            Next j
        ElseIf Not c Is tmp Then
            c.GetBoundingBox xx, yy, ww, hh, False
            If ww * hh > area Then area = ww * hh: Set best = c
        End If
    Next k
    If Not best Is Nothing Then
        best.GetBoundingBox xx, yy, ww, hh, False
        sh.GetBoundingBox sx, sy, sw, sth, False
        If ww > sw + sang Then          ' e mesmo o contorno de fora (maior do que a forma)
            dup.ConvertToCurves
            Set oD = dup: Set oB = best
            If best.Type <> cdrCurveShape Then best.ConvertToCurves
            Err.Clear
            oD.Curve.CopyAssign oB.Curve
            If Err.Number = 0 Then BleedExato = True
            Err.Clear
        End If
    End If
    For k = sep.Count To 1 Step -1
        sep(k).Delete
    Next k
    Err.Clear
    tmp.Delete
    Err.Clear
End Function

' 01/12 18:05 (Pedro): no bleed de vetores so o LIMITE DE FORA do objeto cresce. O miolo (buracos e
' tudo o que esta por dentro do contorno de fora) nao pode mexer. O contorno do Corel (e a copia esticada)
' tambem mexia nos buracos: aqui a copia do bleed perde os caminhos de dentro e recebe os da forma original,
' no sitio exato onde estavam.
Private Sub MioloNoSitio(ByVal sh As Shape, ByVal dup As Shape)
    Dim oD As Object, oS As Object, tmp As Shape, i As Long, n As Long, nIn As Long
    Dim dentro() As Boolean
    On Error Resume Next
    If sh.Type = cdrBitmapShape Or dup.Type <> cdrCurveShape Then Exit Sub
    Set oD = dup
    ' 1) copia do bleed: tira os caminhos de dentro (os buracos que o bleed encolheu ou mexeu)
    n = oD.Curve.SubPaths.Count
    If n >= 2 Then
        dentro = SubPathsDentro(oD.Curve)
        For i = n To 1 Step -1
            If dentro(i) Then oD.Curve.SubPaths(i).Delete
        Next i
    End If
    Err.Clear
    ' 2) poe os caminhos de dentro da forma ORIGINAL, sem mexer
    Set tmp = sh.Duplicate(0, 0)
    If tmp Is Nothing Then Exit Sub
    If tmp.Type <> cdrCurveShape Then tmp.ConvertToCurves
    Set oS = tmp
    n = oS.Curve.SubPaths.Count
    nIn = 0
    If n >= 2 Then
        dentro = SubPathsDentro(oS.Curve)
        For i = 1 To n
            If dentro(i) Then nIn = nIn + 1
        Next i
        If nIn > 0 Then
            For i = n To 1 Step -1
                If Not dentro(i) Then oS.Curve.SubPaths(i).Delete
            Next i
            Err.Clear
            oD.Curve.AppendCurve oS.Curve
            If Err.Number = 0 Then
                LogServico "bleed: miolo no sitio (" & nIn & " caminho(s) de dentro sem bleed)"
            Else
                LogServico "bleed: miolo no sitio FALHOU (" & Err.Description & ")"
            End If
            Err.Clear
        End If
    End If
    tmp.Delete
    Err.Clear
End Sub

' Para cada caminho da curva: True se esta por dentro de outro caminho maior (buraco, ou ilha dentro de um buraco)
Private Function SubPathsDentro(ByVal crv As Object) As Boolean()
    Const TOL As Double = 0.01
    Dim n As Long, i As Long, j As Long, r() As Boolean
    Dim x() As Double, y() As Double, w() As Double, h() As Double
    Dim xx As Double, yy As Double, ww As Double, hh As Double
    On Error Resume Next
    n = crv.SubPaths.Count
    ReDim r(1 To IIf(n < 1, 1, n))
    If n < 2 Then SubPathsDentro = r: Exit Function
    ReDim x(1 To n): ReDim y(1 To n): ReDim w(1 To n): ReDim h(1 To n)
    For i = 1 To n
        xx = 0: yy = 0: ww = 0: hh = 0
        crv.SubPaths(i).GetBoundingBox xx, yy, ww, hh
        x(i) = xx: y(i) = yy: w(i) = ww: h(i) = hh
    Next i
    For i = 1 To n
        For j = 1 To n
            If i <> j Then
                If x(i) >= x(j) - TOL And y(i) >= y(j) - TOL And _
                   x(i) + w(i) <= x(j) + w(j) + TOL And y(i) + h(i) <= y(j) + h(j) + TOL And _
                   w(j) * h(j) > w(i) * h(i) + TOL Then r(i) = True: Exit For
            End If
        Next j
    Next i
    SubPathsDentro = r
End Function

' Apaga os fundos de bleed criados antes (para mudar o valor nao somar bleeds)
Private Sub LimparBleed(ByVal g As Shape)
    Dim c As Shape, i As Long
    On Error Resume Next
    If g.Type <> cdrGroupShape Then Exit Sub
    For i = g.Shapes.Count To 1 Step -1
        Set c = g.Shapes(i)
        If c.Type = cdrGroupShape Then
            LimparBleed c
        ElseIf StrComp(c.Name, "BleedEasy", vbTextCompare) = 0 Then
            c.Delete
        End If
    Next i
End Sub

' Formas com cor (ou imagens) do objeto, sem as linhas de corte e sem os fundos de bleed.
' Os fundos de bleed ("BleedEasy") tem cor, mas sao a margem que fica PARA LA do corte: se
' entrassem aqui, o corte era soldado a volta deles e ficava colado a cor, sem margem nenhuma.
Private Sub RecolherCheias(ByVal g As Shape, ByRef lst As Collection)
    Dim c As Shape
    On Error Resume Next
    If g.Type = cdrGroupShape Then
        For Each c In g.Shapes
            RecolherCheias c, lst
        Next c
        Exit Sub
    End If
    If StrComp(g.Name, "BleedEasy", vbTextCompare) = 0 Then Exit Sub
    If EhLinhaCorte(g) Then Exit Sub
    If g.Type = cdrBitmapShape Then lst.Add g: Exit Sub
    If g.Fill.Type <> cdrNoFill Then lst.Add g
End Sub

' Dois intervalos encostam-se (ha sobreposicao real)?
Private Function Sobrepoe(ByVal a1 As Double, ByVal s1 As Double, ByVal a2 As Double, ByVal s2 As Double) As Boolean
    Dim lo As Double, hi As Double
    lo = a1: If a2 > lo Then lo = a2
    hi = a1 + s1: If a2 + s2 < hi Then hi = a2 + s2
    Sobrepoe = (hi - lo) > 0.2
End Function

' 09/12: quanto a linha de corte do proprio ficheiro passa para FORA do desenho (o maior dos 4 lados); 0 se nao tem
Private Function FolgaCorte(ByVal s As Shape) As Double
    Dim lc As Shape, lst As New Collection, c As Shape, i As Long
    Dim cx As Double, cy As Double, cw As Double, ch As Double
    Dim x As Double, y As Double, w As Double, h As Double
    Dim ax0 As Double, ay0 As Double, ax1 As Double, ay1 As Double, g As Double, m As Double
    On Error Resume Next
    Set lc = MaiorLinhaCorte(s)
    If lc Is Nothing Then Exit Function
    RecolherCheias s, lst
    If lst.Count = 0 Then Exit Function
    For i = 1 To lst.Count
        lst(i).GetBoundingBox x, y, w, h, False
        If i = 1 Then
            ax0 = x: ay0 = y: ax1 = x + w: ay1 = y + h
        Else
            If x < ax0 Then ax0 = x
            If y < ay0 Then ay0 = y
            If x + w > ax1 Then ax1 = x + w
            If y + h > ay1 Then ay1 = y + h
        End If
    Next i
    lc.GetBoundingBox cx, cy, cw, ch, False
    m = 0
    g = ax0 - cx: If g > m Then m = g
    g = ay0 - cy: If g > m Then m = g
    g = (cx + cw) - ax1: If g > m Then m = g
    g = (cy + ch) - ay1: If g > m Then m = g
    If m > 50 Then m = 0        ' linha muito longe do desenho: nao e o contorno da peca
    FolgaCorte = m
End Function

Private Function MaiorLinhaCorte(ByVal g As Shape) As Shape
    Dim c As Shape, r As Shape, x As Double, y As Double, w As Double, h As Double, a As Double, amax As Double
    On Error Resume Next
    If g.Type <> cdrGroupShape Then
        If EhLinhaCorte(g) Then Set MaiorLinhaCorte = g
        Exit Function
    End If
    For Each c In g.Shapes
        Set r = Nothing
        Set r = MaiorLinhaCorte(c)
        If Not r Is Nothing Then
            r.GetBoundingBox x, y, w, h, False
            If w * h > amax Then amax = w * h: Set MaiorLinhaCorte = r
        End If
    Next c
End Function

' Linha de corte dentro do grupo: forma sem enchimento (so traco) ou chamada CutContour
Private Function EhLinhaCorte(ByVal c As Shape) As Boolean
    Dim nm As String
    On Error Resume Next
    If c.Type = cdrGroupShape Or c.Type = cdrBitmapShape Then Exit Function
    If InStr(1, c.Name, "CutContour", vbTextCompare) > 0 Then EhLinhaCorte = True: Exit Function
    ' sem traco nenhum e uma forma invisivel (caixa de apoio, moldura de texto): nao conta
    ' como corte. Antes contava e o bleed media a partir de uma linha que nem se ve.
    If c.Outline.Type = cdrNoOutline Then Exit Function
    nm = "": nm = c.Outline.Color.Name
    If InStr(1, nm, "CutContour", vbTextCompare) > 0 Then EhLinhaCorte = True: Exit Function
    If c.Fill.Type = cdrNoFill Then EhLinhaCorte = True
End Function

' Linhas de corte (CutContour) tambem na pagina do rolo, para sairem no PDF do print.
' Vale para todos os objetos que tem ficheiro de corte, haja ou nao linha de corte no objeto.
Private Sub CortesNoRolo()
    Dim r As Long, i As Long, n As Long, k As Long, t As Double
    Dim x As Double, y As Double, w As Double, h As Double, cx As Double, cy As Double
    Dim sh As Shape, pg As Page, lyr As Layer, cont() As Shape, usado() As Boolean, und As cdrUnit
    Dim ofx() As Double, ofy() As Double, ddx As Double, ddy As Double
    Dim shR() As Shape, dxR() As Double, dyR() As Double
    Dim eP As Long, sx0 As Double, sy0 As Double, sw0 As Double, sh0 As Double
    If Not mPlOk Or mOrig Is Nothing Then Exit Sub
    On Error Resume Next
    n = mOrig.Count
    ReDim cont(1 To n): ReDim usado(1 To n): ReDim ofx(1 To n): ReDim ofy(1 To n)
    ReDim shR(1 To mPlN): ReDim dxR(1 To mPlN): ReDim dyR(1 To mPlN)
    und = ActiveDocument.Unit: ActiveDocument.Unit = cdrMillimeter
    ActiveDocument.BeginCommandGroup "Easy Print cortes no rolo"
    ' limpa linhas de corte que tenham ficado de uma passagem anterior (preview): evita linhas duplicadas
    Dim kk As Long, jj As Long, lyL As Layer
    For kk = 1 To mPlNPag
        If Not mPlPagina(kk) Is Nothing Then
            Set lyL = mPlPagina(kk).ActiveLayer
            For jj = lyL.Shapes.Count To 1 Step -1
                If lyL.Shapes(jj).Name = "CutContour" Then lyL.Shapes(jj).Delete
            Next jj
        End If
    Next kk
    For r = 1 To mPlN
        i = mPlObj(r)
        If TemLinhaCorte(mOrig(i)) Then GoTo ProxR     ' o ficheiro ja tem a sua linha de corte: nao cria uma segunda
        If Entra(i, "CNC") Or Entra(i, "PLOT") Or Entra(i, "LASER") Or Entra(i, "GRAPH") Then   ' 01/12 15:45: GraphTech tambem leva o CutContour no plano do print
            Set pg = mPlPagina(mPlPg(r))
            If Not pg Is Nothing Then
                Set lyr = pg.ActiveLayer
                If CorteDe(i) = "C" And Not usado(i) Then
                    If cont(i) Is Nothing And mContPreOk Then
                        ' 08/12 18:38: contorno ja calculado antes das paginas a escala - so se copia (nada de Trace aqui)
                        On Error Resume Next
                        If i <= mContPreN Then
                            If Not mContPre(i) Is Nothing Then
                                Set cont(i) = mContPre(i).Duplicate
                                cont(i).MoveToLayer lyr
                                If Not cont(i) Is Nothing Then OfsContorno cont(i), mOrig(i), ofx(i), ofy(i), 1, 1
                            End If
                        End If
                    End If
                    If cont(i) Is Nothing Then
                        ' Imagem so com bleed: o print leva a imagem esticada (+bleed em cada lado). O contorno e calculado nessa
                        ' imagem tal como vai impressa (copia temporaria com o mesmo tamanho) e recua o bleed, para ficar no sitio da
                        ' imagem real e alinhado com ela (sem fator de escala nem desvio).
                        ' 06/12 (Pedro): o corte e SEMPRE o contorno da imagem REAL (medida antes do bleed), com o lead pedido.
                        ' O bleed (imagem esticada, mesmo sem proporcao) e outra coisa e nao entra no calculo do corte.
                        On Error Resume Next
                        Set cont(i) = ContornoReal(i, mOrig(i), LeadDe(i), lyr, TraceTolDe(i))
                        If Not cont(i) Is Nothing Then OfsContorno cont(i), mOrig(i), ofx(i), ofy(i), 1, 1
                    End If
                End If
                eP = 1
                If mPlPg(r) >= 1 And mPlPg(r) <= UBound(mPlEsc) Then eP = mPlEsc(mPlPg(r))
                If eP < 1 Then eP = 1
                cx = pg.LeftX + mPlCx(r) / eP: cy = pg.TopY - mPlCy(r) / eP
                Set sh = Nothing
                If cont(i) Is Nothing Then
                    mOrig(i).GetBoundingBox x, y, w, h, False
                    If mPlRot(r) Then t = w: w = h: h = t
                    w = w / eP: h = h / eP
                    Set sh = lyr.CreateRectangle(cx - w / 2, cy + h / 2, cx + w / 2, cy - h / 2)
                Else
                    ' o contorno-mestre fica sempre com o tamanho real; cada peca leva uma copia (reduzida se a pagina for a escala)
                    Set sh = cont(i).Duplicate
                    usado(i) = True
                    sh.MoveToLayer lyr
                    If eP > 1 Then
                        sh.GetBoundingBox sx0, sy0, sw0, sh0, False
                        sh.SetSizeEx sx0 + sw0 / 2, sy0 + sh0 / 2, sw0 / eP, sh0 / eP
                    End If
                    If mPlRot(r) Then sh.Rotate 90
                    sh.GetBoundingBox x, y, w, h, False
                    ddx = ofx(i) / eP: ddy = ofy(i) / eP
                    If mPlRot(r) Then t = ddx: ddx = -ddy: ddy = t
                    sh.Move cx + ddx - (x + w / 2), cy + ddy - (y + h / 2)
                End If
                If Not sh Is Nothing Then LinhaCorte sh
                If Not sh Is Nothing And Not cont(i) Is Nothing Then Set shR(r) = sh: dxR(r) = ddx: dyR(r) = ddy
            End If
        End If
ProxR:
    Next r
    ' ficheiro Cut escolhido: miras da Roland so nas paginas do PRINT (rolo)
    ' 01/12 15:40 (Pedro): decide PAGINA A PAGINA. Um plano so com pecas GraphTech NAO leva miras Roland nem cresce
    ' (antes bastava uma peca Roland no trabalho para todos os planos levarem miras).
    Dim temPlot As Boolean, temContPrint As Boolean, gx As Double, gy As Double, gw As Double, gh As Double
    Dim plotI() As Boolean, rr As Long
    ReDim plotI(1 To n)
    For i = 1 To n
        If Entra(i, "PLOT") Then plotI(i) = True
        ' peca com contorno de corte e maior que 50 cm: leva sempre miras da Roland (o corte faz-se pelas miras)
        If mCortes(i) = "C" And Not Entra(i, "GRAPH") Then
            gw = 0: gh = 0
            mOrig(i).GetBoundingBox gx, gy, gw, gh, False
            If gw > 500 Or gh > 500 Then plotI(i) = True
        End If
    Next i
    For k = 1 To mPlNPag
        If mPlPgW(k) > 0 And Not mPlPagina(k) Is Nothing Then
            temPlot = False: temContPrint = False
            For rr = 1 To mPlN
                If mPlPg(rr) = k Then
                    If plotI(mPlObj(rr)) Then temPlot = True
                    If ContOn(mPlObj(rr)) Then temContPrint = True
                End If
            Next rr
            ' 08/12 13:45 (Pedro): "podes imprimir todos seguidos, mas tem que ir todos com miras" - todos os prints levam
            ' miras da Roland (so um plano apenas com pecas GraphTech fica sem elas, como antes)
            If Not temPlot Then
                For rr = 1 To mPlN
                    If mPlPg(rr) = k Then
                        If Not Entra(mPlObj(rr), "GRAPH") Then temPlot = True: Exit For
                    End If
                Next rr
            End If
            If temPlot Then
                mPlPagina(k).Activate
                Dim wEt As Double, hEt As Double, eEt As Long
                MirasEntrePlanos mPlPagina(k)
                If mPlEsc(k) > 1 Then
                    MirasRolandEscala IIf(temContPrint, 9.5, 10), mPlEsc(k)   ' pagina a escala 1:N: miras tambem a 1:N
                Else
                    MirasRoland.CriarMirasRoland IIf(temContPrint, 9.5, -1)     ' com retangulo de contorno: bolas a 10 mm do retangulo (a pagina tem +0,5 mm)
                End If
                eEt = 1: If mPlEsc(k) > 1 Then eEt = mPlEsc(k)
                wEt = mPlPagina(k).SizeWidth * eEt: hEt = mPlPagina(k).SizeHeight * eEt   ' com a faixa das miras (o que gasta de vinil)
                EtiquetaPlano k, wEt, hEt
                ' a pagina do print cresce com as miras; a pagina de corte fica do tamanho original (mPlPgW/H, mPlCx/Cy nao mudam)
            Else
                LogServico "plano " & k & ": sem miras Roland (nenhuma peca para a Roland neste plano)"
            End If
        End If
    Next k
    ' alinha cada linha de corte pela posicao REAL da sua peca (depois de a pagina crescer com as miras)
    Dim bx As Double, by As Double, bw As Double, bh As Double, sx As Double, sy As Double, sw2 As Double, sh2 As Double
    For r = 1 To mPlN
        If Not shR(r) Is Nothing Then
            Err.Clear
            mPlShp(r).GetBoundingBox bx, by, bw, bh, False
            If Err.Number = 0 Then
                shR(r).GetBoundingBox sx, sy, sw2, sh2, False
                shR(r).Move (bx + bw / 2 + dxR(r)) - (sx + sw2 / 2), (by + bh / 2 + dyR(r)) - (sy + sh2 / 2)
            End If
            Err.Clear
        End If
    Next r
    ' contornos-mestre (tamanho real) ja nao fazem falta: so ficam as copias colocadas nas pecas
    For i = 1 To n
        If Not cont(i) Is Nothing Then cont(i).Delete
        Set cont(i) = Nothing
    Next i
    ActiveDocument.EndCommandGroup
    ActiveDocument.Unit = und
End Sub

' Miras Roland numa pagina que ja nasceu a escala 1:N (mesmo desenho do MirasRoland.CriarMirasRoland, tudo dividido por N:
' depois de impresso a N x 100 % as bolas ficam com 12 mm e a 10 mm, como as normais). Copia local de proposito: assim nao
' depende de uma versao nova do modulo MirasRoland.
Private Sub MirasRolandEscala(ByVal folgaV As Double, ByVal esc As Long)
    Dim doc As Document, pg As Page, fv As Double, d As Double
    Dim x As Double, y As Double, w As Double, h As Double
    Dim esq As Double, dir_ As Double, inf As Double, sup As Double
    Dim marcas As ShapeRange, s As Shape, bx As Double, by As Double, bw As Double, bh As Double, dx As Double, dy As Double
    On Error GoTo Falha
    If esc < 1 Then esc = 1
    Set doc = ActiveDocument
    Set pg = ActivePage
    doc.Unit = cdrMillimeter
    fv = folgaV / esc: d = 12 / esc
    x = pg.LeftX: y = pg.BottomY: w = pg.SizeWidth: h = pg.SizeHeight
    esq = x + d / 2: dir_ = x + w - d / 2
    inf = y - fv - d / 2: sup = y + h + fv + d / 2
    Set marcas = CreateShapeRange
    marcas.Add BolaEsc(esq, sup, d)
    marcas.Add BolaEsc(dir_, sup, d)
    marcas.Add BolaEsc(esq, inf, d)
    marcas.Add BolaEsc(dir_, inf, d)
    Set s = ActiveLayer.CreateRectangle2(esq + d / 2 + 9 / esc, sup - d / 2 + 4 / esc, 15 / esc, 5 / esc)
    s.Fill.ApplyUniformFill CreateCMYKColor(0, 0, 0, 100): s.Outline.SetNoOutline
    marcas.Add s
    Set s = marcas.Group
    s.Name = "Miras Roland"
    pg.SetSize w, h + 2 * (fv + d)
    s.GetBoundingBox bx, by, bw, bh
    dx = pg.LeftX - bx: dy = pg.BottomY - by
    If Abs(dx) > 0.0001 Or Abs(dy) > 0.0001 Then pg.Shapes.All.Move dx, dy
    doc.DrawingOriginX = doc.DrawingOriginX + pg.LeftX
    doc.DrawingOriginY = doc.DrawingOriginY + pg.BottomY
    LogServico "miras Roland a escala 1:" & esc
    Exit Sub
Falha:
    LogServico "miras Roland a escala: erro " & Err.Number & " " & Err.Description
End Sub

Private Function BolaEsc(ByVal cx As Double, ByVal cy As Double, ByVal d As Double) As Shape
    Dim s As Shape
    Set s = ActiveLayer.CreateEllipse2(cx, cy, d / 2, d / 2)
    s.Fill.ApplyUniformFill CreateCMYKColor(0, 0, 0, 100)
    s.Outline.SetNoOutline
    Set BolaEsc = s
End Function

' Miras Roland de cada plano dentro da pagina unica do rolo: as de cima do 1o plano e as de baixo do
' ultimo plano sao as da propria macro da Roland (a volta da pagina); aqui ficam as do meio.
Private Sub MirasEntrePlanos(ByVal pg As Page)
    Dim p As Long
    On Error Resume Next
    If mBlkN < 2 Then Exit Sub
    For p = 1 To mBlkN - 1
        BolasMiras pg, pg.TopY - (mBlkBot(p) + 16), False          ' em baixo do plano p
        BolasMiras pg, pg.TopY - (mBlkTop(p + 1) - 16), True       ' em cima do plano p+1
    Next p
End Sub

Private Sub BolasMiras(ByVal pg As Page, ByVal yc As Double, ByVal comBarra As Boolean)
    Dim sr As ShapeRange, s As Shape, lyr As Layer, xe As Double, xd As Double
    Set lyr = pg.ActiveLayer
    xe = pg.LeftX + 6: xd = pg.LeftX + pg.SizeWidth - 6
    Set sr = CreateShapeRange
    Set s = lyr.CreateEllipse2(xe, yc, 6, 6): s.Fill.ApplyUniformFill CreateCMYKColor(0, 0, 0, 100): s.Outline.SetNoOutline: sr.Add s
    Set s = lyr.CreateEllipse2(xd, yc, 6, 6): s.Fill.ApplyUniformFill CreateCMYKColor(0, 0, 0, 100): s.Outline.SetNoOutline: sr.Add s
    If comBarra Then
        Set s = lyr.CreateRectangle2(xe + 6 + 9, yc - 6 + 4, 15, 5): s.Fill.ApplyUniformFill CreateCMYKColor(0, 0, 0, 100): s.Outline.SetNoOutline: sr.Add s
    End If
    Set s = sr.Group
    s.Name = "Miras Roland plano"
End Sub

' Preview ao vivo na janela do bleed: o objeto com o bleed, as miras e a linha de corte escolhidos.
' Faz tudo numa copia, exporta e apaga a copia.
' clicar no preview da janela "Bleed, Placas e Corte": mostra o objeto com bleed, miras e corte no proprio Corel
' Preview: esconde a janela, deixa editar o desenho no Corel e volta a mostrar a janela com tudo o que estava preenchido.
' rolo=True: a ultima pagina (plano) inteira; rolo=False: o objeto deste passo do bleed.
Private Function EditarPreviewCorel(ByVal rolo As Boolean, Optional ByVal sang As Double = 0, _
                                    Optional ByVal corte As String = "", Optional ByVal lead As Double = 0, _
                                    Optional ByVal temCorte As Boolean = False) As Boolean
    Dim ok As Boolean, sr As ShapeRange, nAntes As Long, lcTmp As Shape
    On Error Resume Next
    PrevCorelApagar
    If Not rolo Then
        ' conta ANTES de eu proprio acrescentar seja o que for: a conta serve so para saber se foi
        ' o utilizador que agrupou/acrescentou/apagou objetos. Se contasse as minhas, a janela
        ' recomecava as perguntas do zero e ele perdia tudo o que ja tinha preenchido.
        nAntes = ContarFormasPag()
        Set lcTmp = PorBleedECorteReal(mPrevIdx, sang, corte, lead, temCorte)
        If Not mPrevAlvos Is Nothing Then
            Set sr = New ShapeRange
            sr.Add mPrevAlvos(mPrevIdx)
            sr.CreateSelection
            ActiveWindow.ActiveView.ToFitSelection
        End If
    End If
    ' SEM grupo de comandos aberto: com ele aberto o Corel nao deixava agrupar nem desagrupar enquanto a janela estava a espera
    ok = TraceContorno.EditarNoCorel(rolo)
    If Not lcTmp Is Nothing Then lcTmp.Delete: Set lcTmp = Nothing   ' a linha de corte definitiva e feita no fim
    ActiveWindow.Refresh
    If ok And Not rolo Then EditarPreviewCorel = (ContarFormasPag() <> nAntes)
End Function

' Formas da pagina, sem contar as que o plugin poe la (fundos de bleed e a linha de corte de ver)
Private Function ContarFormasPag() As Long
    Dim c As Shape, n As Long
    On Error Resume Next
    For Each c In ActivePage.Shapes
        If StrComp(c.Name, "BleedEasy", vbTextCompare) <> 0 Then n = n + 1
    Next c
    ContarFormasPag = n
End Function

' Antes de deixar editar no Corel: poe no proprio desenho o bleed pedido (so o que ainda falta)
' e desenha a linha de corte CutContour, para ele ver as duas coisas. O bleed fica mesmo aplicado
' (fica registado em mBlAp para o trabalho nao o aplicar outra vez); a linha de corte e so para ver
' e e apagada ao sair, porque a definitiva e feita no fim do servico.
Private Function PorBleedECorteReal(ByVal idx As Long, ByVal sang As Double, ByVal corte As String, _
                                    ByVal lead As Double, ByVal temCorte As Boolean) As Shape
    Dim s As Shape, fundo As Shape, lc As Shape, lyr As Layer, d As Double
    Dim x As Double, y As Double, w As Double, h As Double, cx As Double, cy As Double, ff As Double
    On Error Resume Next
    If mPrevAlvos Is Nothing Then Exit Function
    Set s = mPrevAlvos(idx)
    If s Is Nothing Then Exit Function
    Set lyr = s.Layer
    ' 1.o a linha de corte, calculada sobre o objeto SEM o bleed novo
    If temCorte And Not TemLinhaCorte(s) Then
        Set lc = Nothing
        If corte = "C" Then Set lc = ContornoReal(idx, s, lead, lyr)     ' 06/12: imagem REAL (sem o bleed ja aplicado)
        If lc Is Nothing Then
            s.GetBoundingBox x, y, w, h, False
            Set lc = lyr.CreateRectangle(x, y + h, x + w, y)
        End If
        If Not lc Is Nothing Then
            LinhaCorte lc
            lc.Name = "CutContour"
            lc.OrderToFront
            Set PorBleedECorteReal = lc
            LogServico "editar no Corel: linha de corte desenhada para ver"
        End If
    End If
    ' 2.o o bleed que ainda falta
    d = sang - BlApDe(idx)
    If Abs(d) > 0.001 Then
        s.GetBoundingBox x, y, w, h, False
        cx = x + w / 2: cy = y + h / 2
        If TraceContorno.SoImagem(s) And BlApDe(idx) <= 0 Then
            ' 06/12 (Pedro): imagem - o desenho fica SEMPRE com a medida real (o corte faz-se nela). O bleed so e
            ' aplicado nas copias dos planos, no fim; nunca na imagem original (senao o ficheiro ficava com a imagem esticada).
            LogServico "editar no Corel: imagem fica real (o bleed de " & Format(sang, "0.#") & " mm so vai nos planos)"
            Exit Function
        End If
        If PrevCanto Then
            Dim exE As Double
            exE = SANGRIA_NORMAL: If BlApDe(idx) > 0 Then exE = 0      ' os 3 mm da direita e de cima so na 1.a vez
            If TraceContorno.SoImagem(s) Then
                CrescerCanto s, d, False, exE
            ElseIf mPrevModo = MODO_PROPORCIONAL Then
                CrescerCanto s, d, True, exE
            Else
                CrescerCantoVet s, sang, SANGRIA_NORMAL     ' 01/12 18:57: vetores - refaz do zero, o miolo nao mexe
            End If
        ElseIf TraceContorno.SoImagem(s) Then
            s.SetSizeEx cx, cy, w + 2 * d, h + 2 * d
        ElseIf mPrevModo = MODO_PROPORCIONAL Then
            ff = (w + 2 * d) / w
            If (h + 2 * d) / h > ff Then ff = (h + 2 * d) / h
            s.SetSizeEx cx, cy, w * ff, h * ff
        Else
            Set fundo = FundoMaior(s)
            CrescerFundo s, fundo, sang      ' vetores: refaz sempre do zero, nao soma
        End If
        If TraceContorno.SoImagem(s) Or mPrevModo = MODO_PROPORCIONAL Then PorBlAp idx, sang   ' vetores (normal ou canto): copias BleedEasy, refeitas do zero
        LogServico "editar no Corel: bleed " & Format(sang, "0.#") & " mm aplicado ao desenho (faltava " & Format(d, "0.#") & " mm)"
    End If
End Function

' 01/12 18:57 (Pedro): bleed "esquerda e baixo" em VETORES. Antes esticava a forma do fundo (CrescerCanto) e mexia
' no texto / interior. Agora e igual ao bleed normal: copias "BleedEasy" por tras das formas de fora, maiores para a
' esquerda e baixo ('sang') e para a direita e cima ('ex'); o miolo fica no sitio (MioloNoSitio). Refaz sempre do zero.
Private Sub CrescerCantoVet(ByVal s As Shape, ByVal sang As Double, ByVal ex As Double)
    Dim n As Long
    On Error Resume Next
    n = CrescerExteriores(s, sang, True, ex)
    If n > 0 Or sang <= 0 Then Exit Sub
    CrescerCanto FundoMaior(s), sang, False, ex      ' nao identifiquei formas de fora: como antes
End Sub

' 01/12 18:57 (Pedro): as miras sao sempre da MEDIDA REAL do objeto (sem o bleed). Caixa de tudo o que nao e
' fundo de bleed ("BleedEasy"); se o bleed ja foi aplicado a propria peca (imagens/proporcional ao editar), tira-o.
Private Sub CaixaReal(ByVal i As Long, ByVal s As Shape, ByVal canto As Boolean, _
                      ByRef x As Double, ByRef y As Double, ByRef w As Double, ByRef h As Double)
    Dim x0 As Double, y0 As Double, x1 As Double, y1 As Double, tem As Boolean, b As Double
    On Error Resume Next
    CaixaSemBleedEasy s, x0, y0, x1, y1, tem
    If tem Then
        x = x0: y = y0: w = x1 - x0: h = y1 - y0
    Else
        s.GetBoundingBox x, y, w, h, False
    End If
    b = BlApDe(i)
    If b > 0 Then
        If canto Then
            If w - b - SANGRIA_NORMAL > 0 And h - b - SANGRIA_NORMAL > 0 Then x = x + b: y = y + b: w = w - b - SANGRIA_NORMAL: h = h - b - SANGRIA_NORMAL
        Else
            If w - 2 * b > 0 And h - 2 * b > 0 Then x = x + b: y = y + b: w = w - 2 * b: h = h - 2 * b
        End If
    End If
End Sub
Private Sub CaixaSemBleedEasy(ByVal g As Shape, ByRef x0 As Double, ByRef y0 As Double, ByRef x1 As Double, ByRef y1 As Double, ByRef tem As Boolean)
    Dim c As Shape, x As Double, y As Double, w As Double, h As Double
    On Error Resume Next
    If StrComp(g.Name, "BleedEasy", vbTextCompare) = 0 Then Exit Sub
    If g.Type = cdrGroupShape Then
        For Each c In g.Shapes
            CaixaSemBleedEasy c, x0, y0, x1, y1, tem
        Next c
        Exit Sub
    End If
    g.GetBoundingBox x, y, w, h, False
    If Not tem Then
        x0 = x: y0 = y: x1 = x + w: y1 = y + h: tem = True
    Else
        If x < x0 Then x0 = x
        If y < y0 Then y0 = y
        If x + w > x1 Then x1 = x + w
        If y + h > y1 Then y1 = y + h
    End If
End Sub

' bleed "esquerda e baixo": cresce d mm para a esquerda e d mm para baixo, e o bleed normal (ex) para a direita e para
' cima (pedido do Pedro 29/11: "continuar a fazer 3 mm na direita e em cima"). ex = 0 quando so se acrescenta a diferenca
' de um bleed que ja foi aplicado (editar no Corel), para os 3 mm nao irem duas vezes.
' (proporcional = sem deformar: cresce o que for preciso para ter pelo menos esses mm nos lados)
Private Sub CrescerCanto(ByVal s As Shape, ByVal d As Double, ByVal proporcional As Boolean, Optional ByVal ex As Double = SANGRIA_NORMAL)
    Dim x As Double, y As Double, w As Double, h As Double, nw As Double, nh As Double, f As Double
    On Error Resume Next
    If s Is Nothing Then Exit Sub
    s.GetBoundingBox x, y, w, h, False
    If w <= 0 Or h <= 0 Then Exit Sub
    If proporcional Then
        f = (w + d + ex) / w
        If (h + d + ex) / h > f Then f = (h + d + ex) / h
        nw = w * f: nh = h * f
    Else
        nw = w + d + ex: nh = h + d + ex
    End If
    s.SetSizeEx x + w + ex - nw / 2, y + h + ex - nh / 2, nw, nh   ' direita e topo crescem ex; esquerda e baixo o resto
End Sub

Private Function CantoDe(ByVal i As Long) As Boolean
    On Error Resume Next
    CantoDe = mCanto(i)
End Function

' Medida real do objeto i ("L x A mm") sem o bleed que o EASY ja lhe pos (fundos "BleedEasy" e bleed aplicado ao editar)
Private Function MedidaSemBleed(ByVal i As Long, ByVal s As Shape) As String
    Dim c As Shape, x As Double, y As Double, w As Double, h As Double, b As Double
    Dim x0 As Double, y0 As Double, x1 As Double, y1 As Double, tem As Boolean, und As cdrUnit
    On Error Resume Next
    und = ActiveDocument.Unit: ActiveDocument.Unit = cdrMillimeter
    If s.Type = cdrGroupShape Then
        For Each c In s.Shapes
            If StrComp(c.Name, "BleedEasy", vbTextCompare) <> 0 Then
                c.GetBoundingBox x, y, w, h, False
                If Not tem Then
                    x0 = x: y0 = y: x1 = x + w: y1 = y + h: tem = True
                Else
                    If x < x0 Then x0 = x
                    If y < y0 Then y0 = y
                    If x + w > x1 Then x1 = x + w
                    If y + h > y1 Then y1 = y + h
                End If
            End If
        Next c
    End If
    If tem Then
        w = x1 - x0: h = y1 - y0
    Else
        s.GetBoundingBox x, y, w, h, False
    End If
    b = BlApDe(i)
    If b > 0 Then
        If PrevCanto Then b = b + SANGRIA_NORMAL Else b = 2 * b
        If w - b > 0 Then w = w - b
        If h - b > 0 Then h = h - b
    End If
    ActiveDocument.Unit = und
    MedidaSemBleed = Format(w, "0") & " x " & Format(h, "0") & " mm"
End Function

Private Function BlApDe(ByVal i As Long) As Double
    On Error Resume Next
    BlApDe = mBlAp(i)
End Function

Private Sub PorBlAp(ByVal i As Long, ByVal v As Double)
    On Error Resume Next
    mBlAp(i) = v
End Sub

' Preview no proprio Corel SEM esconder a janela: o desenho aparece ao lado da ficha (as janelas ficam encostadas a direita).
' Clicar outra vez no preview atualiza o desenho com os valores novos; quem abriu a janela apaga o desenho no fim (PrevCorelApagar).
Public Sub PrevCorelMostrar(ByVal sang As Double, ByVal corte As String, ByVal lead As Double, ByVal semM As Boolean, ByVal temCorte As Boolean)
    On Error Resume Next
    PrevCorelApagar
    mManterPrev = True: Set mPrevSr = Nothing
    PreviewObjeto sang, corte, lead, semM, temCorte
    mManterPrev = False
    If mPrevSr Is Nothing Then Exit Sub
    mPrevSr.CreateSelection
    ActiveWindow.ActiveView.ToFitSelection
    ActiveWindow.Refresh
    Application.Refresh
End Sub

Public Sub PrevCorelApagar()
    On Error Resume Next
    If mPrevSr Is Nothing Then Exit Sub
    mPrevSr.Delete
    Set mPrevSr = Nothing
    ActiveWindow.Refresh
End Sub

' Ficha de servico: mostra o rolo (ultima pagina) no Corel, ao lado da janela, sem a esconder
Public Sub PrevRoloMostrar()
    On Error Resume Next
    ActiveDocument.Pages(ActiveDocument.Pages.Count).Activate
    ActiveWindow.ActiveView.ToFitPage
    ActiveWindow.Refresh
    Application.Refresh
End Sub

Private Sub VerPreviewCorel(ByVal sang As Double, ByVal corte As String, ByVal lead As Double, ByVal semM As Boolean, ByVal temCorte As Boolean)
    On Error Resume Next
    mManterPrev = True: Set mPrevSr = Nothing
    PreviewObjeto sang, corte, lead, semM, temCorte
    mManterPrev = False
    If mPrevSr Is Nothing Then Exit Sub
    mPrevSr.CreateSelection
    ActiveWindow.ActiveView.ToFitSelection
    ActiveWindow.Refresh
    TraceContorno.VerRolo False
    mPrevSr.Delete
    Set mPrevSr = Nothing
    ActiveWindow.Refresh
End Sub

' converte em curvas, se puder (sem erro se nao der: grupos, ja curvas...)
Private Sub EmCurvas(ByVal s As Shape)
    On Error Resume Next
    If s Is Nothing Then Exit Sub
    If s.Type <> cdrCurveShape And s.Type <> cdrGroupShape Then s.ConvertToCurves
    Err.Clear
End Sub
' preview que falhou a meio: apaga o que ficou criado
Private Sub ApagarRestoPrev(ByVal sr As ShapeRange, ByVal d As Shape, ByVal lc As Shape)
    On Error Resume Next
    If Not sr Is Nothing Then sr.Delete
    Err.Clear
    If Not lc Is Nothing Then lc.Delete
    Err.Clear
    If Not d Is Nothing Then d.Delete
    Err.Clear
    If Not mBleedSolto Is Nothing Then mBleedSolto.Delete: Set mBleedSolto = Nothing
    Err.Clear
End Sub

' Forma solta com bleed: junta a forma e os fundos "BleedEasy" num grupo, para andarem sempre juntos.
' Se nao for preciso (ja era grupo, ou nao houve fundos), devolve a propria forma.
Private Function JuntarBleed(ByVal s As Shape) As Shape
    Dim sr As ShapeRange, g As Shape
    On Error Resume Next
    Set JuntarBleed = s
    If mBleedSolto Is Nothing Then Exit Function
    If mBleedSolto.Count > 0 And s.Type <> cdrGroupShape Then
        Set sr = New ShapeRange
        sr.Add s
        sr.AddRange mBleedSolto
        Set g = sr.Group
        If Not g Is Nothing Then Set JuntarBleed = g: LogServico "bleed: forma solta agrupada com o fundo do bleed"
    End If
    Set mBleedSolto = Nothing
End Function
Public Function PreviewObjeto(ByVal sang As Double, ByVal corte As String, ByVal lead As Double, _
                              ByVal semM As Boolean, ByVal temCorte As Boolean) As String
    Dim s As Shape, d As Shape, sr As ShapeRange, lc As Shape, fundo As Shape, lyr As Layer
    Dim x As Double, y As Double, w As Double, h As Double, fx As Double, fy As Double, fw As Double, fh As Double
    Dim f As Double, cx As Double, cy As Double, und As cdrUnit, ant As Double, p As String
    On Error GoTo Fim
    If mPrevAlvos Is Nothing Then Exit Function
    Set s = mPrevAlvos(mPrevIdx)
    s.Page.Activate
    und = ActiveDocument.Unit: ActiveDocument.Unit = cdrMillimeter
    ant = mSangria: mSangria = sang
    s.GetBoundingBox x, y, w, h, False
    cx = x + w / 2: cy = y + h / 2
    Set d = s.Duplicate(0, 0)
    Set lyr = d.Layer
    If sang <> 0 And PrevCanto Then
        If TraceContorno.SoImagem(d) Then
            CrescerCanto d, sang, False     ' 06/12 (Pedro): uma so imagem, esticada
        ElseIf mPrevModo = MODO_PROPORCIONAL Then
            CrescerCanto d, sang, True
        Else
            Set mBleedSolto = Nothing
            CrescerCantoVet d, sang, SANGRIA_NORMAL      ' 01/12 18:57: vetores - o miolo nao mexe
        End If
    ElseIf sang <> 0 Then
        If TraceContorno.SoImagem(d) And mPrevModo <> MODO_PROPORCIONAL Then
            ' 06/12 (Pedro): igual ao trabalho - UMA so imagem, esticada (o corte e o da imagem real, calculado antes)
            Dim dExt As Shape
            Set dExt = TraceContorno.EstenderImagem(d, sang, 1600)     ' 06/12 18:50: estendida a volta do corte (19:45: em pequeno, so para ver)
            If dExt Is Nothing Then
                LogServico "preview: bleed estendido nao saiu (" & TraceContorno.UltimoErro & "): imagem esticada"
                d.SetSizeEx cx, cy, w + 2 * sang, h + 2 * sang
            Else
                Set d = dExt
            End If
        ElseIf mPrevModo = MODO_PROPORCIONAL Then
            f = (w + 2 * sang) / w
            If (h + 2 * sang) / h > f Then f = (h + 2 * sang) / h
            d.SetSizeEx cx, cy, w * f, h * f
        Else
            Set fundo = FundoMaior(d)
            fundo.GetBoundingBox fx, fy, fw, fh, False
            Set mBleedSolto = Nothing
            CrescerFundo d, fundo, sang
        End If
    End If
    Set sr = CreateShapeRange
    sr.Add d
    If Not mBleedSolto Is Nothing Then sr.AddRange mBleedSolto: Set mBleedSolto = Nothing   ' 01/12: o bleed da forma solta tambem entra no preview
    ' no preview as linhas (miras e corte) vao proporcionais ao tamanho da peca, para se verem na janela pequena
    Dim lwP As Double, mrP As ShapeRange, ishp As Long
    lwP = w: If h > lwP Then lwP = h
    lwP = lwP / 300: If lwP < 0.25 Then lwP = 0.25
    Dim lwV As Double                     ' linha bem visivel no preview: ~3 pixeis da imagem da janela
    lwV = w: If h > lwV Then lwV = h
    lwV = (lwV + 2 * Abs(sang)) / PX_PREV_JANELA * 3: If lwV < 0.3 Then lwV = 0.3
    If corte = "C" Then semM = True          ' contorno: sem miras (so a Roland), igual ao trabalho final
    If Not semM Then
        Dim px As Double, py As Double, pw As Double, ph As Double
        CaixaReal mPrevIdx, s, PrevCanto, px, py, pw, ph
        Set mrP = DesenharMiras(lyr, px, py, pw, ph, PrevCanto)
        If Not mManterPrev Then
            For ishp = 1 To mrP.Count
                mrP(ishp).Outline.SetProperties lwP
            Next ishp
        End If
        sr.AddRange mrP
    End If
    If temCorte Then
        If corte = "C" And TemLinhaCorte(s) Then
            ' 09/12 (Pedro): o ficheiro ja tem a sua linha de corte - o preview mostra ESSA (igual ao trabalho final)
            Dim lcF As Shape
            Set lcF = MaiorLinhaCorte(s)
            If Not lcF Is Nothing Then
                On Error Resume Next
                Set lc = lyr.CreateCurve(lcF.DisplayCurve)
                On Error GoTo Fim
            End If
        ElseIf corte = "C" Then
            ' a linha de corte so muda com o objeto e a distancia: guarda-a e reaproveita (o calculo demora uns segundos)
            Dim ck As String, man As Boolean
            ck = CStr(s.StaticID) & "|" & CStr(mPrevIdx) & "|" & CStr(lead) & "|" & CStr(IIf(PrevCanto, 0, sang))
            man = ManualObj(mPrevIdx)
            If Not man And ck = mPrevCutKey And Not mPrevCutCrv Is Nothing Then
                Set lc = lyr.CreateCurve(mPrevCutCrv)
            Else
                mCorteBlPrev = IIf(PrevCanto, 0, sang): mCorteBlPrevOn = True
                Set lc = ContornoReal(mPrevIdx, s, lead, lyr)     ' 06/12: igual ao trabalho final (imagem real)
                mCorteBlPrevOn = False
                Set mPrevCutCrv = Nothing: mPrevCutKey = ""
                If Not lc Is Nothing And Not man Then If lc.Type = cdrCurveShape Then Set mPrevCutCrv = lc.Curve.GetCopy: mPrevCutKey = ck
            End If
        End If
        If lc Is Nothing Then LogServico "preview: contorno nao calculado, uso o retangulo": Set lc = lyr.CreateRectangle(x, y + h, x + w, y)
        LinhaCorte lc
        If Not mManterPrev Then
            ' 01/12 (Pedro): o corte tem de se VER no preview pequeno - linha mais grossa (~3 pixeis) e cor magenta
            ' 06/12 17:30 (Pedro): contorno (Trace) com linha fina (~1,5 pixeis) - a grossa tapava as folhas finas a magenta
            If corte = "C" Then lc.Outline.SetProperties lwV / 2 Else lc.Outline.SetProperties lwV
            lc.Outline.Color.RGBAssign 236, 0, 140
        End If
        lc.OrderToFront
        sr.Add lc
    ElseIf sang > 0.001 And Not mManterPrev Then
        ' 01/12 (Pedro): sem corte, o bleed tem a mesma cor do desenho e nao se via. Linha cinzenta no tamanho
        ' real da peca: o que fica por fora dela e o bleed.
        Dim lb As Shape
        Set lb = lyr.CreateRectangle(x, y + h, x + w, y)
        lb.Fill.ApplyNoFill
        lb.Outline.SetProperties lwV * 0.6
        lb.Outline.Color.RGBAssign 90, 90, 90
        lb.OrderToFront
        sr.Add lb
    End If
    mPrevN = 1 - mPrevN
    If mManterPrev Then
        Set mPrevSr = sr
    Else
        p = ExportarSel(sr, Environ("TEMP") & "\mutoh_prev_v" & mPrevN & ".jpg", PX_PREV_JANELA)
        PreviewObjeto = p
        sr.Delete
    End If
Fim:
    If Err.Number <> 0 Then
        LogServico "preview erro: " & Err.Number & " " & Err.Description
        ApagarRestoPrev sr, d, lc        ' 01/12: as copias do preview ja nao ficam esquecidas no desenho
    End If
    mSangria = ant
    ActiveDocument.Unit = und
End Function

' Tem linha de corte dentro do objeto (forma sem enchimento ou chamada CutContour)?
Private Function TemLinhaCorte(ByVal g As Shape) As Boolean
    Dim c As Shape
    On Error Resume Next
    If g.Type = cdrGroupShape Then
        For Each c In g.Shapes
            If c.Type = cdrGroupShape Then
                If TemLinhaCorte(c) Then TemLinhaCorte = True: Exit Function
            ElseIf EhLinhaCorte(c) Then
                TemLinhaCorte = True: Exit Function
            End If
        Next c
    Else
        TemLinhaCorte = EhLinhaCorte(g)
    End If
End Function

' 2 traços em cada canto, alinhados com as linhas de corte (x, y, w, h),
' começando fora da sangria para não ficarem impressos dentro da peça.
' 01/12 18:57 (Pedro): canto = bleed "esquerda e baixo": as miras ficam na MEDIDA REAL (x, y, w, h = corte); a direita
' e em cima comecam logo depois dos 3 mm do bleed (SANGRIA_NORMAL), a esquerda e em baixo depois do bleed grande.
Private Function DesenharMiras(ByVal lyr As Layer, ByVal x As Double, ByVal y As Double, _
                               ByVal w As Double, ByVal h As Double, Optional ByVal canto As Boolean = False) As ShapeRange
    Dim x0 As Double, x1 As Double, y0 As Double, y1 As Double
    Dim a As Double, b As Double, aD As Double, bD As Double
    x0 = x: x1 = x + w
    y0 = y: y1 = y + h
    a = IIf(mSangria > 0, mSangria, 0) + MIRA_AFASTAMENTO   ' bleed negativo: miras fora do corte
    b = a + MIRA_COMPRIMENTO
    aD = a: bD = b                                           ' direita e cima
    If canto Then aD = SANGRIA_NORMAL + MIRA_AFASTAMENTO: bD = aD + MIRA_COMPRIMENTO

    Dim sr As New ShapeRange
    sr.Add Linha(lyr, x0 - b, y0, x0 - a, y0)   ' inferior esquerdo
    sr.Add Linha(lyr, x0, y0 - b, x0, y0 - a)
    sr.Add Linha(lyr, x1 + aD, y0, x1 + bD, y0)   ' inferior direito
    sr.Add Linha(lyr, x1, y0 - b, x1, y0 - a)
    sr.Add Linha(lyr, x0 - b, y1, x0 - a, y1)   ' superior esquerdo
    sr.Add Linha(lyr, x0, y1 + aD, x0, y1 + bD)
    sr.Add Linha(lyr, x1 + aD, y1, x1 + bD, y1)   ' superior direito
    sr.Add Linha(lyr, x1, y1 + aD, x1, y1 + bD)

    ' Miras intermédias: a cada MIRA_PASSO nos lados maiores que MIRA_PASSO
    Dim d As Double
    If h > MIRA_PASSO + 0.001 Then
        d = MIRA_PASSO
        Do While d < h - 0.001
            ' traço em cima da linha de corte (paralelo ao lado)
            sr.Add Linha(lyr, x0, y1 - d - (b - a) / 2, x0, y1 - d + (b - a) / 2, MIRA_INTERMEDIA_ESPESSURA)
            sr.Add Linha(lyr, x1, y1 - d - (b - a) / 2, x1, y1 - d + (b - a) / 2, MIRA_INTERMEDIA_ESPESSURA)
            If LINHA_ATRAVES Then sr.Add Linha(lyr, x0, y1 - d, x1, y1 - d, MIRA_INTERMEDIA_ESPESSURA)
            d = d + MIRA_PASSO
        Loop
    End If
    If w > MIRA_PASSO + 0.001 Then
        d = MIRA_PASSO
        Do While d < w - 0.001
            ' traço em cima da linha de corte (paralelo ao lado)
            sr.Add Linha(lyr, x0 + d - (b - a) / 2, y0, x0 + d + (b - a) / 2, y0, MIRA_INTERMEDIA_ESPESSURA)
            sr.Add Linha(lyr, x0 + d - (b - a) / 2, y1, x0 + d + (b - a) / 2, y1, MIRA_INTERMEDIA_ESPESSURA)
            If LINHA_ATRAVES Then sr.Add Linha(lyr, x0 + d, y0, x0 + d, y1, MIRA_INTERMEDIA_ESPESSURA)
            d = d + MIRA_PASSO
        Loop
    End If
    Set DesenharMiras = sr
End Function

Private Function Linha(ByVal lyr As Layer, ByVal xa As Double, ByVal ya As Double, _
                       ByVal xb As Double, ByVal yb As Double, _
                       Optional ByVal espessura As Double = MIRA_ESPESSURA) As Shape
    Dim L As Shape
    Set L = lyr.CreateLineSegment(xa, ya, xb, yb)
    L.Outline.Width = espessura
    L.Outline.Color.RegistrationAssign   ' cor de registo (sai em todas as tintas)
    L.Name = "Mira"
    Set Linha = L
End Function

'---------------------------------------------------------- Planificação ---
' --- Contorno do PRINT (por objeto): caixa "Contorno" + distancia em mm na janela de cada objeto ---
' Objeto de rotulos?
Private Function RotOn(ByVal i As Long) As Boolean
    On Error Resume Next
    RotOn = mRots(i)
End Function

' Largura util do plano deste objeto: os rotulos vao sempre no rolo de 1,00 m
Private Function UtilDe(ByVal obj As Long, ByVal util As Double) As Double
    Dim u As Double
    UtilDe = util
    On Error Resume Next
    If Not RotOn(obj) Then Exit Function
    u = ROLO_1 - 2 * MargemPlan()
    If u > 0 And u < util Then UtilDe = u
End Function

' Comprimento maximo do plano deste objeto: rotulos = 50 cm (ou ate 90 cm quando assim se aproveita o rolo);
' tudo o resto vai no mesmo rolo, ate ao limite do PDF
Private Function MaxPl(ByVal obj As Long) As Double
    MaxPl = MAX_PLANO_LONGO
    On Error Resume Next
    If obj < 1 Then Exit Function
    If RotOn(obj) Then
        MaxPl = MAX_PLANO
        If mCapO(obj) > 0 Then MaxPl = mCapO(obj)
    End If
    If Entra(obj, "GRAPH") Or Entra(obj, "PLOT") Then If MaxPl > MAX_PLANO_GRAPH Then MaxPl = MAX_PLANO_GRAPH   ' GraphTech e Roland: planos ate 500 mm de comprimento (Pedro 01/12 13:50)
    ' 08/12 13:22 (Pedro): Roland com objeto maior que 500 mm: continua com miras, mas as copias vao TODAS juntas no mesmo
    ' plano (ate 8 m), em vez de uma por plano para o RIP repetir
    If Entra(obj, "PLOT") And Not Entra(obj, "GRAPH") And Not RotOn(obj) Then
        Dim bx As Double, by As Double, bw As Double, bh As Double
        bw = 0: bh = 0
        mOrig(obj).GetBoundingBox bx, by, bw, bh, False
        If bw > MAX_PLANO_GRAPH Or bh > MAX_PLANO_GRAPH Then MaxPl = MAX_PLANO_LONGO
    End If
End Function

Private Function ContOn(ByVal i As Long) As Boolean
    On Error Resume Next
    ContOn = mContP(i)
End Function
Private Function ContDist(ByVal i As Long) As Double
    On Error Resume Next
    ContDist = mContD(i)
    If ContDist < 0 Then ContDist = 0
End Function
' margem do rolo: a normal, ou a maior distancia de contorno se for maior (o contorno nunca fica fora da pagina)
Private Function MargemPlan() As Double
    Dim i As Long
    MargemPlan = MARGEM_ROLO
    If Not mContAtivo Then Exit Function
    On Error Resume Next
    For i = 1 To UBound(mContP)
        If ContOn(i) Then If ContDist(i) > MargemPlan Then MargemPlan = ContDist(i)
    Next i
End Function
' retangulo de contorno do PRINT: sem enchimento, linha PRETA de 1 mm (nao e CutContour)
Private Sub DesenharContorno(ByVal pg As Page, ByVal l As Double, ByVal b As Double, ByVal r As Double, ByVal tp As Double, Optional ByVal esc As Long = 1)
    Dim s As Shape
    On Error Resume Next
    If esc < 1 Then esc = 1
    Set s = pg.ActiveLayer.CreateRectangle(l, tp, r, b)
    s.Fill.ApplyNoFill
    s.Outline.SetProperties 1 / esc      ' pagina a escala 1:N: a linha fica com 1 mm depois de impressa a N x 100 %
    s.Outline.Color.CMYKAssign 0, 0, 0, 100
    s.OverprintOutline = False
    s.Name = "CONTORNO PRINT"
End Sub

' 08/12 (Pedro): "desde que sejam todos a mesma escala". Se um print precisa de 1:2 (mais de 5 m), os outros do mesmo
' trabalho tambem passam a 1:2: a pagina e cada objeto sao reduzidos a volta do canto de cima a esquerda da pagina.
Private Sub MesmaEscala()
    Dim i As Long, e As Long, f As Double, pg As Page, s As Shape, L As Layer, r As Long
    Dim lx As Double, ty As Double, x As Double, y As Double, w As Double, h As Double, nx As Double, ny As Double
    On Error Resume Next
    If mPlNPag < 2 Then Exit Sub
    e = 1
    For i = 1 To mPlNPag
        If mPlEsc(i) > e Then e = mPlEsc(i)
    Next i
    If e <= 1 Then Exit Sub
    For i = 1 To mPlNPag
        If mPlEsc(i) < e And mPlEsc(i) >= 1 Then
            f = e / mPlEsc(i)
            Set pg = Nothing: Set pg = ActiveDocument.Pages(mPlIdx(i))
            If Not pg Is Nothing Then
                lx = pg.LeftX: ty = pg.TopY
                Dim xs() As Double, ys() As Double, ws() As Double, hs() As Double, sh() As Shape, ns As Long
                ns = 0: ReDim sh(1 To 1)
                For Each L In pg.Layers
                    If Not L.IsSpecialLayer And Not L.Master Then
                        For Each s In L.Shapes
                            ns = ns + 1
                            ReDim Preserve sh(1 To ns): ReDim Preserve xs(1 To ns): ReDim Preserve ys(1 To ns): ReDim Preserve ws(1 To ns): ReDim Preserve hs(1 To ns)
                            Set sh(ns) = s
                            s.GetBoundingBox xs(ns), ys(ns), ws(ns), hs(ns), False
                            xs(ns) = xs(ns) - lx: ys(ns) = ty - (ys(ns) + hs(ns))     ' distancia ao canto de cima a esquerda
                        Next s
                    End If
                Next L
                pg.SetSize pg.SizeWidth / f, pg.SizeHeight / f
                lx = pg.LeftX: ty = pg.TopY
                For r = 1 To ns
                    Set s = sh(r)
                    s.GetBoundingBox x, y, w, h, False
                    s.SetSizeEx x + w / 2, y + h / 2, ws(r) / f, hs(r) / f
                    If s.Name = "CONTORNO PRINT" Then s.Outline.Width = s.Outline.Width / f
                    s.GetBoundingBox x, y, w, h, False
                    nx = lx + xs(r) / f: ny = ty - ys(r) / f
                    s.Move nx - x, ny - (y + h)
                Next r
                LogServico "plano " & i & ": passou de 1:" & mPlEsc(i) & " para 1:" & e & " (todos os prints a mesma escala)"
                mPlEsc(i) = e
            End If
        End If
    Next i
End Sub

' ha algum print a escala (pagina reduzida)?
Private Function TemEscala() As Boolean
    Dim i As Long
    On Error Resume Next
    For i = 1 To mPlNPag
        If mPlEsc(i) > 1 Then TemEscala = True: Exit Function
    Next i
End Function

Private Function PlanificarPecas(ByVal pecas As Collection) As String
    Dim rolos(1 To 3) As Double, mg As Double
    mg = MargemPlan()
    rolos(1) = ROLO_1: rolos(2) = ROLO_2: rolos(3) = ROLO_3

    Dim n As Long: n = pecas.Count
    Dim shp() As Shape, pw() As Double, ph() As Double, rolo() As Long
    ReDim shp(1 To n): ReDim pw(1 To n): ReDim ph(1 To n): ReDim rolo(1 To n)

    Dim i As Long, k As Long, j As Long
    Dim x As Double, y As Double, w As Double, h As Double
    Dim menor As Double, maior As Double, util As Double, larg As Double
    Dim naoCabem As Long
    Dim pl() As Long, nPl As Long, planAtual As Long, compPl() As Double, idxP() As Long, mP As Long, p As Long, iPag As Long, offPl() As Double, acc As Double, nPlTot As Long, plO() As Long, pp As Long, compO() As Double, mgb As Double, maxd As Double
    Dim rotd() As Boolean, pgW As Double, pgH As Double, ox As Double, oy As Double, objAnt As Long
    Dim cntM(0 To 24) As Long, seqM(0 To 24) As Long, gPg As Long, gg As Long, nmPg As String
    Dim ux0 As Double, uy0 As Double, ux1 As Double, uy1 As Double, g2 As Boolean, d2 As Double, algCont As Boolean, algLinha As Boolean
    Dim escP As Long, mxL As Double
    ReDim rotd(1 To n)
    ' 06/12 (Pedro): rotulos - as repeticoes sao pela medida do CORTE (imagem real), nao pela do bleed.
    ' insL/insR/insT/insB = quanto o bleed passa para fora do corte em cada lado (as pecas arrumam-se pelo corte
    ' e o bleed de cada uma pode ir para o espaco entre elas)
    Dim insL() As Double, insR() As Double, insT() As Double, insB() As Double, iob As Long, bA As Double, bB As Double, tq As Double
    ReDim insL(1 To n): ReDim insR(1 To n): ReDim insT(1 To n): ReDim insB(1 To n)
    mPlOk = False: mPlN = 0
    mPlNPag = 0
    Erase mSepCorte: Erase mPorObj
    ReDim mPlPgW(1 To n + 1): ReDim mPlPgH(1 To n + 1): ReDim mPlPagina(1 To n + 1): ReDim mPlEsc(1 To n + 1): ReDim mPlIdx(1 To n + 1)
    If mContAtivo Then ReDim mPlPg(1 To n): ReDim mPlObj(1 To n): ReDim mPlCx(1 To n): ReDim mPlCy(1 To n): ReDim mPlRot(1 To n): ReDim mPlShp(1 To n)

    ' 1) Ver em que rolo cabe cada peça (o mais estreito possível)
    Dim kEscolhido As Long
    For i = 1 To n
        Set shp(i) = pecas(i)
        shp(i).GetBoundingBox x, y, w, h, False
        If w < h Then menor = w Else menor = h
        If Not PERMITIR_RODAR Then menor = w

        rolo(i) = 0
        For k = 1 To 3
            If menor <= rolos(k) - 2 * mg + 0.001 Then rolo(i) = k: Exit For
        Next k
        If rolo(i) = 0 Then
            naoCabem = naoCabem + 1
            If mDuplicados Then shp(i).Delete   ' cópia que não cabe: apaga só a cópia
        ElseIf rolo(i) > kEscolhido Then
            kEscolhido = rolo(i)
        End If
    Next i

    ' Um só rolo para o trabalho todo: o mais estreito onde cabe a maior peça
    ' (tudo cabe em 1 m -> 1 m; alguma peça precisa de 1,37 -> tudo em 1,37; etc.)
    If kEscolhido > 0 Then
        util = rolos(kEscolhido) - 2 * mg
        Dim utilI As Double
        For i = 1 To n
            If rolo(i) > 0 Then
                If RotOn(ObjDe(i)) And rolo(i) = 1 Then
                    rolo(i) = 1                      ' rotulos: folha sempre no rolo de 1,00 m
                Else
                    rolo(i) = kEscolhido
                End If
                utilI = rolos(rolo(i)) - 2 * mg
                shp(i).GetBoundingBox x, y, w, h, False
                If w < h Then menor = w: maior = h Else menor = h: maior = w
                ' Peça deitada (lado maior na largura do rolo) gasta menos comprimento
                If maior <= utilI + 0.001 Then larg = maior Else larg = menor
                If PERMITIR_RODAR And Abs(w - larg) > 0.001 Then
                    shp(i).Rotate 90
                    rotd(i) = True
                    shp(i).GetBoundingBox x, y, w, h, False
                End If
                pw(i) = w: ph(i) = h
                iob = ObjDe(i)
                If RotOn(iob) Then
                    On Error Resume Next
                    bA = mLista(iob): bB = bA
                    If CantoDe(iob) Then bB = SANGRIA_NORMAL        ' esq./baixo: bA a esquerda e em baixo, 3 mm a direita e em cima
                    If CorteDe(iob) = "C" And LeadDe(iob) > 0 Then bA = bA - LeadDe(iob): bB = bB - LeadDe(iob)
                    If bA < 0 Then bA = 0
                    If bB < 0 Then bB = 0
                    On Error GoTo 0
                    insL(i) = bA: insB(i) = bA: insR(i) = bB: insT(i) = bB
                    If rotd(i) Then           ' rodou 90 (sentido contrario aos ponteiros): esq.->baixo, baixo->dir., dir.->cima, cima->esq.
                        tq = insL(i): insL(i) = insT(i): insT(i) = insR(i): insR(i) = insB(i): insB(i) = tq
                    End If
                    If pw(i) - insL(i) - insR(i) > 1 And ph(i) - insT(i) - insB(i) > 1 Then
                        pw(i) = pw(i) - insL(i) - insR(i): ph(i) = ph(i) - insT(i) - insB(i)
                    Else
                        insL(i) = 0: insR(i) = 0: insT(i) = 0: insB(i) = 0
                    End If
                End If
            End If
        Next i
    End If

    ' 2) Arrumar em filas no rolo escolhido (maiores primeiro) e criar a página
    Dim idx() As Long, m As Long, T As Long
    Dim filaY() As Double, filaH() As Double, filaUsado() As Double, nFilas As Long
    Dim px() As Double, py() As Double, colocado As Boolean, comp As Double
    Dim pg As Page, resumo As String
    ReDim px(1 To n): ReDim py(1 To n)

    resumo = "Planificação concluída:" & vbCrLf
    For k = 1 To 3
        util = rolos(k) - 2 * mg
        m = 0
        ReDim idx(1 To n)
        For i = 1 To n
            If rolo(i) = k Then m = m + 1: idx(m) = i
        Next i

        If m > 0 Then
            ' ordenar por altura (comprimento no rolo), maior primeiro
            For i = 2 To m
                T = idx(i): j = i - 1
                Do While j >= 1
                    If GrpDe(idx(j)) < GrpDe(T) Then Exit Do
                    If GrpDe(idx(j)) = GrpDe(T) Then
                        ' 08/12 (Pedro): pecas com contorno juntas no principio do plano, nunca misturadas com as outras
                        If OrdCorte(idx(j)) < OrdCorte(T) Then Exit Do
                        If OrdCorte(idx(j)) = OrdCorte(T) And ph(idx(j)) >= ph(T) Then Exit Do
                    End If
                    idx(j + 1) = idx(j): j = j - 1
                Loop
                idx(j + 1) = T
            Next i

            ' planos de no maximo MAX_PLANO mm de comprimento; peca maior que isso: uma so por plano
            Dim ordAnt As Long, refazer As Boolean, gPl() As Long, gMix() As Long, gq As Long
            Dim balFase As Long, balIt As Long, bAt(0 To 30000) As Boolean, bP(0 To 30000) As Long, bLo(0 To 30000) As Double, bHi(0 To 30000) As Double
            Dim kMin(0 To 30000) As Long, kMax(0 To 30000) As Long, kk2 As Long, algB As Boolean
            balFase = 0: balIt = 0: Erase mLimG: Erase bAt
Arrumar:
            ReDim pl(1 To n): ReDim compPl(1 To n + 1)
            nPl = 0: planAtual = 0: nFilas = 0
            ReDim filaY(1 To m): ReDim filaH(1 To m): ReDim filaUsado(1 To m)
            For i = 1 To m
                T = idx(i)
                If ph(T) > MaxPl(ObjDe(T)) + 0.001 Then
                    nPl = nPl + 1: pl(T) = nPl: px(T) = 0: py(T) = 0
                End If
            Next i
            planAtual = nPl: objAnt = -1
            For i = 1 To m
                T = idx(i)
                If pl(T) = 0 Then
                    If GrpDe(T) <> objAnt Then nFilas = 0: objAnt = GrpDe(T): ordAnt = OrdCorte(T)    ' cada objeto tem plano so dele (01/12 17:03)
                    If OrdCorte(T) <> ordAnt Then
                        ' 08/12: acabaram as pecas com contorno - as outras comecam numa fila nova (nao se misturam)
                        For j = 1 To nFilas: filaUsado(j) = util + 1000000#: Next j
                        ordAnt = OrdCorte(T)
                    End If
                    colocado = False
                    If nFilas > 0 Then
                        For j = 1 To nFilas
                            If filaUsado(j) + AfastX() + pw(T) <= util - insL(T) - insR(T) + 0.001 Then
                                px(T) = filaUsado(j) + AfastX()
                                py(T) = filaY(j)
                                filaUsado(j) = px(T) + pw(T)
                                colocado = True
                                Exit For
                            End If
                        Next j
                    End If
                    If Not colocado Then
                        If nFilas = 0 Then
                            nPl = nPl + 1: planAtual = nPl
                            nFilas = 1: filaY(1) = 0
                        ElseIf filaY(nFilas) + filaH(nFilas) + AfastY() + ph(T) > LimPl(T) - insT(T) - insB(T) + 0.001 Then
                            nPl = nPl + 1: planAtual = nPl
                            nFilas = 1: filaY(1) = 0
                        Else
                            nFilas = nFilas + 1
                            filaY(nFilas) = filaY(nFilas - 1) + filaH(nFilas - 1) + AfastY()
                        End If
                        filaH(nFilas) = ph(T)
                        filaUsado(nFilas) = pw(T)
                        px(T) = 0: py(T) = filaY(nFilas)
                    End If
                    pl(T) = planAtual
                End If
            Next i
            ' 08/12 (Pedro): material (pecas grandes) que nao coube num plano de 8 m e tem pecas com e sem contorno:
            ' volta a arrumar com as de contorno num plano (PDF) e as outras noutro. Se coube, fica tudo junto.
            refazer = False
            ReDim gPl(0 To 999): ReDim gMix(0 To 999)
            If balFase > 0 Then GoTo Equilibrar
            For i = 1 To m
                T = idx(i)
                If OrdCorte(T) >= 0 And Not RotOn(ObjDe(T)) And Not PlanoCurto(ObjDe(T)) Then
                    gq = MatIdx(ObjDe(T))
                    If gq >= 0 And gq <= 999 And Not mPorObj(gq) Then
                        If gPl(gq) = 0 Then gPl(gq) = pl(T) Else If gPl(gq) <> pl(T) Then gPl(gq) = -1
                        gMix(gq) = gMix(gq) Or IIf(ComContorno(ObjDe(T)), 1, 2)
                    End If
                End If
            Next i
            For gq = 0 To 999
                If gPl(gq) = -1 And gMix(gq) = 3 Then mSepCorte(gq) = True: refazer = True: LogServico "material " & gq & ": passa de 8 m - pecas com contorno num plano e as outras noutro"
                If gPl(gq) = -1 And Not mPorObj(gq) Then mPorObj(gq) = True: refazer = True: LogServico "material " & gq & ": mais de 1 plano - cada objeto junto no seu plano"
            Next gq
            If refazer Then
                ' volta a ordenar (o grupo das pecas com contorno mudou) e a arrumar
                For i = 2 To m
                    T = idx(i): j = i - 1
                    Do While j >= 1
                        If GrpDe(idx(j)) < GrpDe(T) Then Exit Do
                        If GrpDe(idx(j)) = GrpDe(T) Then
                            If OrdCorte(idx(j)) < OrdCorte(T) Then Exit Do
                            If OrdCorte(idx(j)) = OrdCorte(T) And ph(idx(j)) >= ph(T) Then Exit Do
                        End If
                        idx(j + 1) = idx(j): j = j - 1
                    Loop
                    idx(j + 1) = T
                Next i
                GoTo Arrumar
            End If
Equilibrar:
            ' 08/12 14:00 (Pedro: "um plano sozinho que pertence aos outros de cima"): quando as pecas grandes de um grupo
            ' ocupam varios planos, reparte-as por igual (o menor comprimento que ainda da o mesmo numero de planos),
            ' em vez de encher os primeiros ate 8 m e deixar uma peca sozinha no ultimo.
            If balFase < 2 Then
                Erase kMin: Erase kMax
                For i = 1 To m
                    T = idx(i)
                    If Not RotOn(ObjDe(T)) And Not PlanoCurto(ObjDe(T)) Then
                        kk2 = GrpDe(T)
                        If kk2 >= 0 And kk2 <= 30000 Then
                            If kMin(kk2) = 0 Or pl(T) < kMin(kk2) Then kMin(kk2) = pl(T)
                            If pl(T) > kMax(kk2) Then kMax(kk2) = pl(T)
                        End If
                    End If
                Next i
                algB = False
                If balFase = 0 Then
                    For kk2 = 0 To 30000
                        If kMin(kk2) > 0 And kMax(kk2) > kMin(kk2) Then
                            bAt(kk2) = True: bP(kk2) = kMax(kk2) - kMin(kk2) + 1
                            bLo(kk2) = 0: bHi(kk2) = MAX_PLANO_LONGO
                            mLimG(kk2) = (bLo(kk2) + bHi(kk2)) / 2: algB = True
                        End If
                    Next kk2
                    If algB Then balFase = 1: balIt = 0: GoTo Arrumar
                Else
                    For kk2 = 0 To 30000
                        If bAt(kk2) Then
                            If kMax(kk2) - kMin(kk2) + 1 <= bP(kk2) Then bHi(kk2) = mLimG(kk2) Else bLo(kk2) = mLimG(kk2)
                            mLimG(kk2) = (bLo(kk2) + bHi(kk2)) / 2
                        End If
                    Next kk2
                    balIt = balIt + 1
                    If balIt >= 14 Then
                        For kk2 = 0 To 30000
                            If bAt(kk2) Then mLimG(kk2) = bHi(kk2): LogServico "grupo " & kk2 & ": " & bP(kk2) & " planos repartidos por igual (ate " & Format(bHi(kk2), "0") & " mm cada)"
                        Next kk2
                        balFase = 2
                    End If
                    GoTo Arrumar
                End If
            End If
            ' 06/12: rotulos arrumados pelo corte -> volta a caixa inteira (com o bleed) para o resto (pagina, mover a peca)
            For i = 1 To m
                T = idx(i)
                If insL(T) + insR(T) + insT(T) + insB(T) > 0 Then
                    px(T) = px(T) - insL(T): py(T) = py(T) - insT(T)      ' o bleed do 1.o pode ficar antes do 0 (a pagina acompanha)
                    pw(T) = pw(T) + insL(T) + insR(T): ph(T) = ph(T) + insT(T) + insB(T)
                End If
            Next i
            For i = 1 To m
                T = idx(i)
                If py(T) + ph(T) > compPl(pl(T)) Then compPl(pl(T)) = py(T) + ph(T)
            Next i

            ' quantos planos tem cada material (so se numeram as paginas quando o material tem mais do que um plano)
            Erase cntM: Erase seqM
            For p = 1 To nPl
                For i = 1 To m
                    If pl(idx(i)) = p Then
                        gg = MatIdx(ObjDe(idx(i)))
                        If gg >= 0 And gg <= 24 Then cntM(gg) = cntM(gg) + 1
                        Exit For
                    End If
                Next i
            Next p

            ' tudo numa SO pagina "Rolo": os planos (cada um com no max. MAX_PLANO) ficam um a seguir ao outro
            nPlTot = nPl
            ReDim plO(1 To n)
            For i = 1 To m: plO(idx(i)) = pl(idx(i)): Next i
            If nPl > 1 And Not PLANOS_SEPARADOS Then
                ReDim offPl(1 To nPl): ReDim compO(1 To nPl): acc = 0
                For p = 1 To nPl
                    offPl(p) = acc: compO(p) = compPl(p)
                    acc = acc + compPl(p) + 2 * mg + 64      ' espaco para as miras de cada plano
                Next p
                For i = 1 To m
                    T = idx(i): py(T) = py(T) + offPl(pl(T)): pl(T) = 1
                Next i
                compPl(1) = acc - (2 * mg + 64)
                nPl = 1
            End If

            For p = 1 To nPl
            mP = 0
            ReDim idxP(1 To m)
            For i = 1 To m
                If pl(idx(i)) = p Then mP = mP + 1: idxP(mP) = idx(i)
            Next i
            comp = compPl(p)

            ' tamanho da pagina: pelos objetos que lá estão (nunca mais larga que o rolo), com a margem do rolo de cada lado;
            ' com "Contorno plano" a pagina passa a ser exatamente o retangulo de contorno
            pgW = rolos(k): pgH = comp + 2 * mg: ox = mg: oy = mg: algCont = False: algLinha = False
            g2 = False
            For i = 1 To mP
                T = idxP(i)
                d2 = 0
                If mContAtivo Then
                    If ContOn(mPecaObj(T)) Then d2 = ContDist(mPecaObj(T)): algCont = True
                    If ContOn(mPecaObj(T)) And Not Entra(mPecaObj(T), "GRAPH") Then algLinha = True   ' GraphTech: sem retangulo desenhado
                End If
                If Not g2 Then
                    ux0 = mg + px(T) - d2: uy0 = mg + py(T) - d2: ux1 = mg + px(T) + pw(T) + d2: uy1 = mg + py(T) + ph(T) + d2: g2 = True
                Else
                    If mg + px(T) - d2 < ux0 Then ux0 = mg + px(T) - d2
                    If mg + py(T) - d2 < uy0 Then uy0 = mg + py(T) - d2
                    If mg + px(T) + pw(T) + d2 > ux1 Then ux1 = mg + px(T) + pw(T) + d2
                    If mg + py(T) + ph(T) + d2 > uy1 Then uy1 = mg + py(T) + ph(T) + d2
                End If
            Next i
            If algCont And Not algLinha Then
                ' so GraphTech: a pagina fica EXATAMENTE do tamanho do contorno (objeto + distancia), sem retangulo desenhado
                pgW = (ux1 - ux0): pgH = (uy1 - uy0)
                ox = mg - ux0: oy = mg - uy0
            ElseIf algCont Then
                pgW = (ux1 - ux0) + 1: pgH = (uy1 - uy0) + 1          ' +0,5 mm de cada lado: a linha de 1 mm fica toda dentro da pagina
                ox = mg - ux0 + 0.5: oy = mg - uy0 + 0.5
            ElseIf g2 Then
                pgW = (ux1 - ux0) + 2 * mg: pgH = (uy1 - uy0) + 2 * mg
                If pgW > rolos(k) Then pgW = rolos(k)                  ' nunca mais larga que o rolo
                ox = 2 * mg - ux0: oy = 2 * mg - uy0
            End If
            ' 01/12 21:30 (Pedro): a pagina do print JA NASCE a escala - nunca tem mais de 5 m no Corel. Antes nascia com o
            ' tamanho real (ex.: 30 m) e era reduzida de uma vez so para o PDF: era ai que o Corel prendia ou rebentava.
            ' A escala e a mesma regra do PDF (lado maior / 5 m, arredondado para cima). Contas de m2 usam o tamanho real.
            escP = 1
            If PDF_LONGO_ESCALA And ESCALA_NASCE Then
                mxL = pgH: If pgW > mxL Then mxL = pgW
                If mxL > 5000 Then escP = -Int(-mxL / 5000)
            End If
            Set pg = ActiveDocument.AddPagesEx(1, pgW / escP, pgH / escP)
            iPag = iPag + 1: mPlNPag = iPag
            mPlEsc(iPag) = escP
            If escP > 1 Then LogServico "plano " & iPag & ": " & Format(pgW, "0") & " x " & Format(pgH, "0") & " mm reais - pagina criada ja a escala 1:" & escP
            ' limites de cada plano (para as miras Roland de cada plano)
            mBlkN = nPlTot
            If PLANOS_SEPARADOS Then mBlkN = 1      ' cada plano tem a sua pagina: nao ha miras entre planos
            ReDim mBlkTop(1 To nPlTot): ReDim mBlkBot(1 To nPlTot)
            mgb = mg
            If algCont Then
                maxd = 0
                For i = 1 To mP
                    If ContOn(mPecaObj(idxP(i))) Then If ContDist(mPecaObj(idxP(i))) > maxd Then maxd = ContDist(mPecaObj(idxP(i)))
                Next i
                mgb = maxd
            End If
            If nPlTot > 1 And Not PLANOS_SEPARADOS Then
                For pp = 1 To nPlTot
                    mBlkTop(pp) = oy + offPl(pp) - mgb
                    mBlkBot(pp) = oy + offPl(pp) + compO(pp) + mgb
                Next pp
            End If
            ' nome da pagina: o material e a largura do rolo (antes era so "Rolo 1,00 m" em todas)
            On Error Resume Next
            gPg = 0
            If mP > 0 Then gPg = MatIdx(ObjDe(idxP(1)))
            If gPg >= 0 And gPg <= 24 Then seqM(gPg) = seqM(gPg) + 1
            nmPg = MatNomeI(gPg)
            If Len(nmPg) = 0 Then nmPg = "Rolo"
            ' 08/12 19:35: o nome da pagina TEM de ser curto. Os crashes 0xC0000409 (dumps 31800, 7584, 25572) tinham na pilha
            ' "VINIL MONOMÉRICO + LAM. MATE - 1,00 m - plano 4" (47 letras): o Corel rebenta a desenhar o separador da pagina
            ' (em baixo) com nomes compridos - igual ao de 02/12 com a ESCALA no nome. Maximo 30 letras: corta o material.
            Dim sufPg As String
            sufPg = " - " & Format(rolos(k) / 1000, "0.00") & " m" & _
                    IIf(gPg >= 0 And gPg <= 24, IIf(cntM(gPg) > 1, " - pl " & seqM(gPg), ""), "")
            If Len(nmPg) + Len(sufPg) > MAX_NOME_PAG Then nmPg = RTrim$(Left$(nmPg, MAX_NOME_PAG - Len(sufPg)))
            pg.Name = nmPg & sufPg
            If escP > 1 And ESCALA_NO_NOME Then pg.Name = Left$(pg.Name & " - ESCALA 1:" & escP & " (imprimir a " & (escP * 100) & " pc)", 120)
            mPlIdx(iPag) = pg.Index
            On Error GoTo 0

            For i = 1 To mP
                T = idxP(i)
                shp(T).MoveToLayer pg.ActiveLayer
                shp(T).GetBoundingBox x, y, w, h, False
                If escP > 1 Then
                    ' peca a peca (nunca a pagina toda de uma vez)
                    shp(T).SetSizeEx x + w / 2, y + h / 2, w / escP, h / escP
                    shp(T).GetBoundingBox x, y, w, h, False
                End If
                shp(T).Move (pg.LeftX + (ox + px(T)) / escP) - x, _
                            (pg.TopY - (oy + py(T)) / escP) - (y + h)
                If mContAtivo Then
                    shp(T).GetBoundingBox x, y, w, h, False
                    mPlN = mPlN + 1
                    mPlPg(mPlN) = iPag: mPlObj(mPlN) = mPecaObj(T): mPlRot(mPlN) = rotd(T): Set mPlShp(mPlN) = shp(T)
                    ' posicoes guardadas SEMPRE em mm reais (o ficheiro de corte e feito com o tamanho real)
                    mPlCx(mPlN) = ((x + w / 2) - pg.LeftX) * escP: mPlCy(mPlN) = (pg.TopY - (y + h / 2)) * escP
                    mPlPgW(iPag) = pgW: mPlPgH(iPag) = pgH: Set mPlPagina(iPag) = pg: mPlOk = True
                End If
            Next i

            ' contornos do PRINT: um retangulo por objeto, a volta de todas as copias da quantidade
            If mContAtivo Then
                Dim oo As Long, got As Boolean, c0 As Double, c1 As Double, c2 As Double, c3 As Double
                For oo = 1 To UBound(mContP)
                  For pp = 1 To nPlTot
                    If ContOn(oo) Then
                        got = False
                        For i = 1 To mP
                            T = idxP(i)
                            If mPecaObj(T) = oo And plO(T) = pp Then
                                shp(T).GetBoundingBox x, y, w, h, False
                                If Not got Then
                                    c0 = x: c1 = y: c2 = x + w: c3 = y + h: got = True
                                Else
                                    If x < c0 Then c0 = x
                                    If y < c1 Then c1 = y
                                    If x + w > c2 Then c2 = x + w
                                    If y + h > c3 Then c3 = y + h
                                End If
                            End If
                        Next i
                        If got And Not Entra(oo, "GRAPH") Then DesenharContorno pg, c0 - ContDist(oo) / escP, c1 - ContDist(oo) / escP, c2 + ContDist(oo) / escP, c3 + ContDist(oo) / escP, escP
                    End If
                  Next pp
                Next oo
            End If
            Next p

            resumo = resumo & vbCrLf & "Rolo " & Format(rolos(k) / 1000, "0.00") & " m: " & _
                     m & " peça(s), " & nPlTot & " plano(s)"
        End If
    Next k

    MesmaEscala      ' 08/12 (Pedro): todos os prints do trabalho a mesma escala

    If naoCabem > 0 Then
        resumo = resumo & vbCrLf & vbCrLf & naoCabem & _
                 " peça(s) não cabem em nenhum rolo (os originais ficam na página 1)."
    End If
    PlanificarPecas = resumo
End Function



Public Sub TestePDF()
    EditorLayout.EasyMsg "Pags=" & ActiveDocument.Pages.Count & vbCrLf & ExportarPDFPartes()
End Sub


' Grava em PDF a(s) página(s) da planificação (de página 2 até à última) no Ambiente de trabalho
Public Function ExportarPDFPlanificacao() As String
    On Error GoTo Erro
    Dim n As Long: n = ActiveDocument.Pages.Count
    If n < 2 Then Exit Function
    Dim desk As String
    desk = CreateObject("WScript.Shell").SpecialFolders("Desktop")
    Dim nome As String
    nome = ActiveDocument.Name
    If InStrRev(nome, ".") > 0 Then nome = Left$(nome, InStrRev(nome, ".") - 1)
    Dim ficheiro As String
    ficheiro = desk & "\MUTOH_" & nome & "_" & Format(Now, "yyyymmdd_hhnnss") & ".pdf"
    With ActiveDocument.PDFSettings
        .PublishRange = pdfPageRange
        .PageRange = "2-" & n
    End With
    PubPDF ActiveDocument, ficheiro
    ExportarPDFPlanificacao = vbCrLf & vbCrLf & "PDF gravado em: " & ficheiro
    Exit Function
Erro:
    ExportarPDFPlanificacao = vbCrLf & vbCrLf & "Não consegui gravar o PDF: " & Err.Description
End Function


' PDF não aceita páginas com mais de ~5 m: acima disso grava a escala reduzida (1:2, 1:3...)
Public Function ExportarPDFEscala() As String
    Dim n As Long, i As Long, fator As Long, escalou As Boolean
    Dim maxH As Double, desk As String, nome As String, ficheiro As String, sufixo As String
    Dim und As cdrUnit, msg As String
    On Error GoTo Erro
    n = ActiveDocument.Pages.Count
    If n < 2 Then Exit Function
    und = ActiveDocument.Unit
    ActiveDocument.Unit = cdrMillimeter
    fator = 1
    For i = 2 To n
        If FatorPdf(ActiveDocument.Pages(i)) > fator Then fator = FatorPdf(ActiveDocument.Pages(i))
    Next i
    desk = CreateObject("WScript.Shell").SpecialFolders("Desktop")
    nome = ActiveDocument.Name
    If InStrRev(nome, ".") > 0 Then nome = Left$(nome, InStrRev(nome, ".") - 1)
    If fator > 1 Then sufixo = "_escala_1-" & fator
    ficheiro = desk & "\MUTOH_" & nome & sufixo & "_" & Format(Now, "yyyymmdd_hhnnss") & ".pdf"
    If fator > 1 Then
        ActiveDocument.BeginCommandGroup "Easy Print escala PDF"
        For i = 2 To n
            If EscalarPagina(ActiveDocument.Pages(i), fator) Then escalou = True
        Next i
        ActiveDocument.EndCommandGroup
    End If
    With ActiveDocument.PDFSettings
        .PublishRange = pdfPageRange
        .PageRange = "2-" & n
    End With
    PubPDF ActiveDocument, ficheiro
    If escalou Then ActiveDocument.Undo
    ActiveDocument.Unit = und
    ExportarPDFEscala = vbCrLf & vbCrLf & "PDF gravado em: " & ficheiro
    If fator > 1 Then ExportarPDFEscala = ExportarPDFEscala & vbCrLf & "(escala 1:" & fator & " - o PDF não aceita páginas com mais de 5 m)"
    Exit Function
Erro:
    msg = Err.Description
    On Error Resume Next
    If escalou Then ActiveDocument.Undo
    ActiveDocument.Unit = und
    ExportarPDFEscala = vbCrLf & vbCrLf & "Não consegui gravar o PDF: " & msg
End Function

' Objetos da página sem as guias (as guias são "shapes" enormes e estragavam a escala)
Private Function ConteudoPagina(ByVal pg As Page) As ShapeRange
    Dim r As New ShapeRange, lyr As Layer, s As Shape
    For Each lyr In pg.Layers
        For Each s In lyr.Shapes
            If s.Type <> cdrGuidelineShape Then r.Add s
        Next s
    Next lyr
    Set ConteudoPagina = r
End Function

' ---------- PDFs com mais de 5 m ----------
' O PDF nao aceita paginas com mais de ~5 m. Conta o lado MAIOR da pagina (altura OU largura): antes so se via a altura e
' um plano deitado (largura de 8 m) saia a 1:1 com 8 m (29/11). Os ficheiros de corte (CUT / CNC / LASER) tambem.
Private Function MaiorLado(ByVal pg As Page) As Double
    Dim und As cdrUnit
    On Error Resume Next
    und = ActiveDocument.Unit: ActiveDocument.Unit = cdrMillimeter
    MaiorLado = pg.SizeHeight
    If pg.SizeWidth > MaiorLado Then MaiorLado = pg.SizeWidth
    ActiveDocument.Unit = und
End Function

' Escala com que a pagina ja esta desenhada no Corel (o nome da pagina diz "ESCALA 1:N"). 1 = tamanho real.
Private Function EscalaNasc(ByVal pg As Page) As Long
    Dim nm As String, p As Long
    On Error Resume Next
    EscalaNasc = 1
    Dim kk As Long
    If mPlNPag > 0 Then
        For kk = 1 To mPlNPag
            If mPlIdx(kk) = pg.Index And mPlEsc(kk) > 1 Then EscalaNasc = mPlEsc(kk): Exit Function
        Next kk
    End If
    nm = pg.Name
    p = InStr(1, nm, "ESCALA 1:", vbTextCompare)
    If p > 0 Then EscalaNasc = CLng(Val(Mid$(nm, p + 9)))
    If EscalaNasc < 1 Then EscalaNasc = 1
End Function

' fator de escala para a pagina caber num PDF (1 = escala real; 2 = 1:2 ...)
' Pagina que ja nasceu a escala: o fator e essa escala (o PDF sai como esta, so o nome do ficheiro diz a escala).
Private Function FatorPdf(ByVal pg As Page) As Long
    If EscalaNasc(pg) > 1 Then FatorPdf = EscalaNasc(pg): Exit Function
    FatorPdf = -Int(-MaiorLado(pg) / 5000)
    If FatorPdf < 1 Then FatorPdf = 1
    If Not PDF_LONGO_ESCALA Then FatorPdf = 1
End Function

Private Function TxtEscala(ByVal esc As Long) As String
    If esc > 1 Then TxtEscala = "ESCALA 1:" & esc & " - imprimir/cortar a " & (esc * 100) & " %, o PDF n" & ChrW(227) & "o aceita mais de 5 m" Else TxtEscala = "escala real 1:1"
End Function

' Grava as paginas pIni..pFim num PDF; se alguma passar dos 5 m grava-as a escala 1:N (o nome do ficheiro diz a escala)
' e volta a por as paginas ao tamanho real. Devolve N (1 = escala real).
Private Function PubPDFLimite(ByVal doc As Document, ByVal pIni As Long, ByVal pFim As Long, ByRef ficheiro As String) As Long
    Dim i As Long, esc As Long, f As Long, mexeu As Boolean
    esc = 1
    For i = pIni To pFim
        f = FatorPdf(doc.Pages(i))
        If f > esc Then esc = f
    Next i
    If esc > 1 Then
        ficheiro = Left$(ficheiro, Len(ficheiro) - 4) & "_ESCALA_1-" & esc & "_imprimir_a_" & (esc * 100) & "pc.pdf"
        doc.BeginCommandGroup "Easy Print escala PDF"
        For i = pIni To pFim
            If EscalarPagina(doc.Pages(i), esc) Then mexeu = True
        Next i
        doc.EndCommandGroup
        LogServico "PDF com mais de 5 m: gravado a escala 1:" & esc & " (" & ficheiro & ")"
    End If
    PubPDF doc, ficheiro
    If mexeu Then doc.Undo
    PubPDFLimite = esc
End Function

' No FIM do servico (depois dos PDFs, da folha de servico e dos cortes): cada plano com mais de 5 m fica REDUZIDO no proprio
' documento do Corel, a mesma escala 1:N do seu PDF, para o ficheiro gravado ser pequeno. O nome da pagina diz a escala.
' (Os PDFs e as contas de m2 ja foram feitos com o tamanho real; aqui so se reduz o desenho que fica no Corel.)
Private Function ReduzirPaginasGrandes() As String
    Dim i As Long, f As Long, und As cdrUnit, n As Long, nm As String, aberto As Boolean
    On Error GoTo Erro
    If Not PDF_LONGO_ESCALA Then Exit Function
    und = ActiveDocument.Unit
    ActiveDocument.Unit = cdrMillimeter
    For i = 2 To ActiveDocument.Pages.Count
        f = FatorPdf(ActiveDocument.Pages(i))
        If Left$(ActiveDocument.Pages(i).Name, 5) = "Corte" Then f = 1     ' paginas de corte (CUT/CNC/LASER, placas): sempre tamanho real
        If f > 1 Then
            If Not aberto Then ActiveDocument.BeginCommandGroup "Easy Print reduzir a escala": aberto = True
            EscalarPagina ActiveDocument.Pages(i), f
            nm = ActiveDocument.Pages(i).Name
            If InStr(1, nm, "ESCALA 1:", vbTextCompare) = 0 Then ActiveDocument.Pages(i).Name = Left$(nm & " - ESCALA 1:" & f & " (imprimir a " & (f * 100) & " pc)", 120)
            LogServico "Corel: pagina " & i & " reduzida a escala 1:" & f
            n = n + 1
        End If
    Next i
    If aberto Then ActiveDocument.EndCommandGroup: aberto = False
    If n > 0 Then
        ActiveDocument.Pages(2).Activate
        ReduzirPaginasGrandes = vbCrLf & vbCrLf & "No Corel: " & n & IIf(n = 1, " plano com mais de 5 m ficou reduzido", " planos com mais de 5 m ficaram reduzidos") & " a escala, como o PDF (o nome da p" & ChrW(225) & "gina diz a escala)."
    End If
    ActiveDocument.Unit = und
    Exit Function
Erro:
    LogServico "reduzir paginas a escala: erro " & Err.Number & " " & Err.Description
    On Error Resume Next
    If aberto Then ActiveDocument.EndCommandGroup
    ActiveDocument.Unit = und
End Function

Private Function EscalarPagina(ByVal pg As Page, ByVal f As Long) As Boolean
    Dim sr As ShapeRange, g As Shape
    Dim x As Double, y As Double, w As Double, h As Double
    Dim x2 As Double, y2 As Double, w2 As Double, h2 As Double
    Dim l0 As Double, t0 As Double, l1 As Double, t1 As Double
    pg.Activate
    Set sr = ConteudoPagina(pg)
    l0 = pg.LeftX: t0 = pg.TopY
    If EscalaNasc(pg) > 1 Then Exit Function      ' ja nasceu a escala: nao se mexe (e quem chama nao faz Undo)
    If sr.Count > 0 Then
        Set g = sr.Group
        g.GetBoundingBox x, y, w, h
    End If
    pg.SetSize pg.SizeWidth / f, pg.SizeHeight / f
    EscalarPagina = True
    l1 = pg.LeftX: t1 = pg.TopY
    If Not g Is Nothing Then
        g.SetSizeEx x + w / 2, y + h / 2, w / f, h / f
        g.GetBoundingBox x2, y2, w2, h2
        g.Move (l1 + (x - l0) / f) - x2, (t1 - (t0 - (y + h)) / f) - (y2 + h2)
    End If
End Function


' Objeto (1..n) a que pertence a pagina de impressao i (2..n): cada plano tem so um objeto
Private Function ObjDaPagina(ByVal i As Long) As Long
    Dim r As Long
    On Error Resume Next
    If Not mPlOk Then Exit Function
    For r = 1 To mPlN
        If mPlPg(r) = i - 1 Then ObjDaPagina = mPlObj(r): Exit Function
    Next r
End Function

' Sufixo do nome do PDF da pagina i: _obj1, _obj2... (e _plano1, _plano2 se um objeto precisar de varias paginas)
Private Function SufixoPagina(ByVal i As Long, ByVal n As Long) As String
    Dim o As Long, j As Long, c As Long, seq As Long
    o = ObjDaPagina(i)
    If o = 0 Then SufixoPagina = "_pag" & i: Exit Function
    For j = 2 To n
        If ObjDaPagina(j) = o Then
            c = c + 1
            If j <= i Then seq = seq + 1
        End If
    Next j
    SufixoPagina = "_obj" & o
    If c > 1 Then SufixoPagina = SufixoPagina & "_plano" & seq
End Function

' Linha do resumo para o PDF da pagina i: quantos planos o RIP tem de imprimir desse objeto
Private Function ResumoPlanosObj(ByVal i As Long) As String
    Dim o As Long
    o = ObjDaPagina(i)
    If o = 0 Then Exit Function
    ResumoPlanosObj = vbCrLf & "   -> Objeto " & o & ": " & PlanosDe(o) & IIf(PlanosDe(o) = 1, " plano", " planos") & " a imprimir no RIP (" & QPlano(o) & " por plano; quantidade pedida " & QtdDe(o) & ")"
End Function

' PDF do print: UM ficheiro para cada tipo de material (os planos desse material ficam todos no mesmo PDF, uma pagina por plano).
' Plano com mais de 5 m (o PDF nao aceita paginas maiores): sai num ficheiro so dele, a escala, para o RIP imprimir ampliado.
Public Function ExportarPDFPartes() As String
    Dim n As Long, i As Long, j As Long, k As Long, ph As Double, g As Long, ng As Long
    Dim desk As String, base As String, ficheiro As String, lista As String, msg As String
    Dim und As cdrUnit, aberto As Boolean, esc As Long, rng As String, nP As Long, grande As Boolean
    Dim suf As String, seq As Long, mexeu As Boolean
    On Error GoTo Erro
    n = ActiveDocument.Pages.Count
    If n < 2 Then Exit Function
    und = ActiveDocument.Unit
    ActiveDocument.Unit = cdrMillimeter
    desk = PastaCliente()
    base = desk & "\" & NomeBase() & "_PRINT"
    ng = mMatN
    For g = 0 To ng                 ' um PDF por material (0 = paginas sem material escolhido)
        rng = "": nP = 0: grande = False
        For i = 2 To n
            If MatDaPagina(i) = g Then
                nP = nP + 1
                If Len(rng) > 0 Then rng = rng & ","
                rng = rng & CStr(i)
                If FatorPdf(ActiveDocument.Pages(i)) > 1 Then grande = True   ' lado MAIOR (altura ou largura) acima de 5 m
            End If
        Next i
        If nP > 0 Then
            suf = ""
            If g > 0 And ng > 1 Then suf = "_" & MatFich(g)
            If Not grande Then
                ficheiro = base & suf & ".pdf"
                QualidadeMaxima
                With ActiveDocument.PDFSettings
                    .PublishRange = pdfPageRange
                    .PageRange = rng
                End With
                PubPDF ActiveDocument, ficheiro
                lista = lista & vbCrLf & ficheiro & ResumoMat(g, nP)
            Else
                seq = 0
                For i = 2 To n
                  If MatDaPagina(i) = g Then
                    seq = seq + 1
                    ph = ActiveDocument.Pages(i).SizeHeight
                    k = FatorPdf(ActiveDocument.Pages(i))
                    If k < 1 Then k = 1
                    esc = 1
                    If PDF_LONGO_ESCALA And k > 1 Then esc = k: k = 1
                    If esc > mEscala Then mEscala = esc
                    For j = 1 To k
                        ficheiro = base & suf
                        If nP > 1 Then ficheiro = ficheiro & "_plano" & seq
                        If k > 1 Then ficheiro = ficheiro & "_parte_" & j & "-de-" & k
                        If esc > 1 Then ficheiro = ficheiro & "_ESCALA_1-" & esc & "_imprimir_a_" & (esc * 100) & "pc"
                        ficheiro = ficheiro & ".pdf"
                        If k > 1 Then
                            ActiveDocument.BeginCommandGroup "Easy Print parte PDF"
                            aberto = True
                            MoverParte ActiveDocument.Pages(i), j, k
                            ActiveDocument.EndCommandGroup
                            aberto = False
                        End If
                        mexeu = False
                        If esc > 1 Then
                            ActiveDocument.BeginCommandGroup "Easy Print escala PDF"
                            aberto = True
                            mexeu = EscalarPagina(ActiveDocument.Pages(i), esc)
                            ActiveDocument.EndCommandGroup
                            aberto = False
                        End If
                        QualidadeMaxima
                        With ActiveDocument.PDFSettings
                            .PublishRange = pdfPageRange
                            .PageRange = CStr(i)
                        End With
                        PubPDF ActiveDocument, ficheiro
                        If k > 1 Or mexeu Then ActiveDocument.Undo
                        lista = lista & vbCrLf & ficheiro & ResumoPlanosObj(i)
                        If esc > 1 Then lista = lista & vbCrLf & "   (escala 1:" & esc & ": no RIP imprimir a " & (esc * 100) & " %)"
                    Next j
                  End If
                Next i
            End If
        End If
    Next g
    ActiveDocument.Unit = und
    ExportarPDFPartes = vbCrLf & vbCrLf & "PDF gravado em:" & lista
    Exit Function
Erro:
    msg = Err.Description
    On Error Resume Next
    If aberto Then ActiveDocument.EndCommandGroup
    ActiveDocument.Unit = und
    ExportarPDFPartes = vbCrLf & vbCrLf & "N" & ChrW(227) & "o consegui gravar o PDF: " & msg & lista
End Function

' Linha do resumo do PDF de um material: quantos planos o RIP tem de imprimir
Private Function ResumoMat(ByVal g As Long, ByVal nP As Long) As String
    If g < 1 Then
        ResumoMat = vbCrLf & "   -> " & nP & IIf(nP = 1, " plano", " planos")
    Else
        ResumoMat = vbCrLf & "   -> " & MatNomeI(g) & ": " & MatPlanosI(g) & IIf(MatPlanosI(g) = 1, " plano", " planos") & _
                    " a imprimir no RIP (" & nP & IIf(nP = 1, " p" & ChrW(225) & "gina", " p" & ChrW(225) & "ginas") & " no PDF)"
    End If
End Function

' Metros quadrados de vinil/laminação, área de impressão e aproveitamento (para o menu e para o resumo)
Private Sub InfoImpressao()
    Dim k As Long, i As Long, wp As Double, hp As Double, tot As Double, areaP As Double
    Dim rolo As Double, lg As Double, x As Double, y As Double, w As Double, h As Double
    Dim und As cdrUnit, o As Long, rp As Long
    On Error Resume Next
    mInfoImp = "": mApr = 0
    und = ActiveDocument.Unit
    ActiveDocument.Unit = cdrMillimeter
    For k = 2 To ActiveDocument.Pages.Count
        wp = ActiveDocument.Pages(k).SizeWidth * EscalaNasc(ActiveDocument.Pages(k)) / 1000: hp = ActiveDocument.Pages(k).SizeHeight * EscalaNasc(ActiveDocument.Pages(k)) / 1000
        ' 04/12 (Pedro: valores errados no resumo): contar TODOS os planos e as vezes que o RIP repete cada um.
        ' Antes: comprimento e rolo so da 1.a pagina, area das pecas so de um plano e cada pagina contada uma vez.
        rp = 1: o = ObjDaPagina(k)
        If o > 0 Then rp = PlanosDe(o)
        If rp < 1 Then rp = 1
        tot = tot + wp * hp * rp
        lg = lg + hp * rp
        If wp > rolo Then rolo = wp
    Next k
    If Not mOrig Is Nothing Then
        For i = 1 To mOrig.Count
            mOrig(i).GetBoundingBox x, y, w, h, False
            areaP = areaP + (w / 1000) * (h / 1000) * QtdDe(i)   ' todas as pecas do servico
        Next i
    End If
    ActiveDocument.Unit = und
    ' 04/12 23:15 (Pedro, ficha 0276: vinil 21,72 m2 mas aproveitamento 87 %): o vinil gasta-se a LARGURA TODA do rolo,
    ' mesmo nos planos mais estreitos. Os m2 e o aproveitamento passam a usar a mesma conta do cartao do material
    ' (largura do rolo x comprimento de cada material), e nao a largura de cada pagina.
    Dim g As Long, totM As Double
    For g = 1 To mMatN
        totM = totM + MatM2I(g)
    Next g
    If totM > 0 Then tot = totM
    If tot <= 0 Then Exit Sub
    mApr = areaP / tot * 100
    mResRolo = rolo: mResLg = lg: mResTot = tot: mResAreaP = areaP
    mInfoImp = "Rolo de " & Format(rolo, "0.00") & " m x " & Format(lg, "0.00") & " m de comprimento" & vbCr & _
               "Vinil: " & Format(tot, "0.00") & " m²        Laminação (se levar): " & Format(tot, "0.00") & " m²" & vbCr & _
               "Área de impressão (peças): " & Format(areaP, "0.00") & " m²        Aproveitamento: " & Format(mApr, "0") & " %"
    mInfoImp = mInfoImp & vbCr & "Planos a imprimir: " & PlanosAImprimir()
    If mEscala > 1 Then mInfoImp = mInfoImp & vbCr & "PDF à escala 1:" & mEscala & "  (no RIP imprimir a " & (mEscala * 100) & " %)"
End Sub

' PDF sem reduzir a resolução das imagens (o que a versão do Corel aceitar)
' PDF da folha de servico: so texto, caixas e miniaturas pequenas. Comprime as imagens (150 dpi, JPEG 75) para o ficheiro
' ficar com poucas centenas de KB em vez de 3-4 MB. O texto continua texto (selecionavel) e com as fontes incluidas.
Private Sub QualidadeFicha()
    Dim o As Object
    On Error Resume Next
    Set o = ActiveDocument.PDFSettings
    CallByName o, "DownsampleColor", VbLet, True
    CallByName o, "DownsampleGray", VbLet, True
    CallByName o, "DownsampleMono", VbLet, True
    CallByName o, "ColorResolution", VbLet, 120   ' 03/12 (Pedro): um pouco menos de resolucao para a folha pesar menos (antes 150)
    CallByName o, "GrayResolution", VbLet, 120
    CallByName o, "MonoResolution", VbLet, 300
    CallByName o, "JPEGQualityFactor", VbLet, 65   ' antes 75
    CallByName o, "SubsetFonts", VbLet, True               ' so as letras usadas (as fontes inteiras pesam centenas de KB)
    CallByName o, "SubsetPct", VbLet, 100
    CallByName o, "TextAsCurves", VbLet, False
    CallByName o, "EmbedFonts", VbLet, True
    ' sem escritas de cor: ver a nota em QualidadeMaxima (estragavam a separacao CutContour do PDF seguinte)
End Sub

Private Sub QualidadeMaxima()
    Dim o As Object, nm As Variant
    On Error Resume Next
    Set o = ActiveDocument.PDFSettings
    ' NAO carregar nenhum estilo aqui: as definicoes da janela "Publish to PDF" do Corel e que mandam.
    ' 25/11/2026: estavam em PDF/X-1a:2001 com "Output color: CMYK" - o PDF/X-1a OBRIGA a CMYK e era isso
    ' que achatava a cor direta CutContour. Passou a Acrobat 9.0 + "Output color: Native" na janela do Corel.
    ' sem marcas de corte/registo/barras: o plano vai inteiro para o rolo
    For Each nm In Array("CropMarks", "RegistrationMarks", "DensitometerScales", "ColorBars", "BleedMarks")
        CallByName o, CStr(nm), VbLet, False
    Next nm
    Err.Clear
    ' 01/12 18:55 (Pedro: ficha a demorar imenso): as imagens vinham a ~1085 dpi e o PDF PRINT levava 4-6 min
    ' (cada copia do plano leva a imagem inteira). Acima de 300 dpi baixa para 300 (chega para o rolo); abaixo nao mexe.
    For Each nm In Array("DownsampleColor", "DownsampleGray", "DownsampleMono")
        CallByName o, CStr(nm), VbLet, True
    Next nm
    CallByName o, "ColorResolution", VbLet, 300
    CallByName o, "GrayResolution", VbLet, 300
    CallByName o, "MonoResolution", VbLet, 1200
    CallByName o, "JPEGQualityFactor", VbLet, 95
    ' PDF editavel: o texto fica texto (nao vira curvas) e as fontes vao incluidas
    CallByName o, "TextAsCurves", VbLet, False
    CallByName o, "EmbedFonts", VbLet, True
    ' NAO escrever NADA da cor aqui (ColorMode / ConvertSpotColors / UseColorProfile).
    ' 25/11/2026: bastava escrever uma dessas propriedades pelo VBA para o Corel voltar a ligar o perfil de cor
    ' e a linha CutContour sair achatada em CMYK (0,0353 0,9412 0 0 K) em vez da separacao "CutContour".
    ' Sem essas escritas, valem as definicoes da janela "Publish to PDF" do Corel, que ficaram assim:
    ' Compatibility = Acrobat 9.0 (o PDF/X-1a obriga a CMYK), Output color = Native, Embed color profile = desligado.
    DiagSpotPDF o
End Sub

' Diagnostico (vai para servico.log): le as opcoes de cor do PDF para descobrir qual mantem o CutContour como cor direta
Private Sub DiagSpotPDF(ByVal o As Object)
    Dim nm As Variant, v As Variant, r As String
    On Error Resume Next
    For Each nm In Array("ConvertSpotColors", "PreserveSpotColors", "SpotColors", "ColorMode", "UseColorProfile", "ColorProfile", "ProofSettings", "UseDocColorSettings", "OutputColor", "PDFVersion", "Overprints", "PreserveOverprint")
        Err.Clear: v = Empty
        v = CallByName(o, CStr(nm), VbGet)
        If Err.Number <> 0 Then
            r = r & nm & "=ERR" & Err.Number & " "
        Else
            r = r & nm & "=" & CStr(v) & " "
        End If
    Next nm
    LogServico "PDFSettings: " & r
End Sub

Private Sub MoverParte(ByVal pg As Page, ByVal j As Long, ByVal k As Long)
    Dim sr As ShapeRange, g As Shape
    Dim l0 As Double, t0 As Double, l1 As Double, t1 As Double, partH As Double
    pg.Activate
    partH = pg.SizeHeight / k
    l0 = pg.LeftX: t0 = pg.TopY
    Set sr = ConteudoPagina(pg)
    If sr.Count > 0 Then Set g = sr.Group
    pg.SetSize pg.SizeWidth, partH
    l1 = pg.LeftX: t1 = pg.TopY
    If Not g Is Nothing Then g.Move l1 - l0, (t1 - t0) + (j - 1) * partH
End Sub


'------------------------------------------------------- Folha de obra ---
' Número sequencial do trabalho: dado pelo servidor EasyPrint (no PRODUÇÃO), igual para todos os PCs.
' gravar=False: só mostra o próximo número (pré-visualização), não gasta nada.
' gravar=True : escolhe o próximo número livre; a ficha só é criada no fim (EnviarParaEasyPrint).
' Sem servidor NÃO inventa número: avisa e devolve "" (quem chama cancela a ficha).
Private Function ProximoNumero(Optional ByVal gravar As Boolean = True) As String
    Dim r As String, n As Long
    If Len(mEditNum) > 0 Then ProximoNumero = Format(Val(mEditNum), "0000"): Exit Function   ' editar ficha antiga: mantem o numero e nao gasta o contador
    If Not gravar Then
        r = HttpGetTxt(UrlEasyPrint() & "/api/numero/proximo")
        n = Val(r)
        If n > 0 Then ProximoNumero = Format(n, "0000") Else ProximoNumero = "----"
        Exit Function
    End If
    ' 01/12 (Pedro): a ficha so e criada no FIM (janela Concluido). Aqui so se escolhe o numero livre; quem cria a ficha
    ' e o envio dos dados (EnviarParaEasyPrint -> /api/fichas/<n>/kv cria a ficha se ainda nao existir).
    Dim k As Long
    Do
        r = HttpGetTxt(UrlEasyPrint() & "/api/numero/proximo")
        n = Val(r)
        If n > 0 Then
            k = 0
            Do While FichaExiste(n) And k < 50      ' numero ja usado (ex.: outro PC): passa ao seguinte
                n = n + 1: k = k + 1
            Loop
            mNumNovo = True
            LogServico "numero escolhido (ficha ainda nao criada): " & n
            ProximoNumero = Format(n, "0000"): Exit Function
        End If
        LogServico "numero: servidor sem resposta (" & UrlEasyPrint() & ")"
        If EditorLayout.EasyMsg("N" & ChrW(227) & "o consegui obter o n" & ChrW(250) & "mero da ficha do servidor EasyPrint." & vbCrLf & _
                  "Endere" & ChrW(231) & "o: " & UrlEasyPrint() & vbCrLf & vbCrLf & _
                  "Confirme que o PC PRODU" & ChrW(199) & ChrW(195) & "O est" & ChrW(225) & " ligado e o Tailscale ativo neste PC." & vbCrLf & _
                  "Tentar de novo?  (Cancelar = n" & ChrW(227) & "o cria a ficha)", vbRetryCancel + vbExclamation, TITULO) = vbCancel Then
            ProximoNumero = "": Exit Function
        End If
        mUrlEP = ""   ' volta a procurar o servidor
    Loop
End Function

' True se a ficha ja existe no servidor EasyPrint (o kv.txt de uma ficha comeca por "numero=")
Private Function FichaExiste(ByVal n As Long) As Boolean
    Dim t As String
    On Error Resume Next
    t = HttpGetTxt(UrlEasyPrint() & "/api/fichas/" & n & "/kv.txt")
    FichaExiste = (InStr(1, Left$(t, 20), "numero=", vbTextCompare) > 0)
End Function

Private Function HttpPostTxt(ByVal url As String, ByVal corpo As String) As String
    Dim http As Object, st As Object, bin As Variant
    On Error GoTo Fim
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open: st.WriteText corpo
    st.Position = 0: st.Type = 1: st.Position = 3: bin = st.Read: st.Close   ' sem BOM
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    http.setTimeouts 2000, 2000, 4000, 8000
    http.Open "POST", url, False
    http.setRequestHeader "Content-Type", "text/plain; charset=utf-8"
    http.setRequestHeader "X-Utilizador", IIf(Len(mResp) > 0, mResp, Environ("USERNAME"))
    If Len(mPinEP) > 0 Then http.setRequestHeader "X-Pin", mPinEP
    http.send bin
    If http.Status <> 200 And http.Status <> 201 Then Exit Function
    HttpPostTxt = http.responseText
    Exit Function
Fim:
    ' o Corel nao chegou ao servidor (ex.: bloqueado na firewall de proposito): tenta por curl.exe, que e outro programa
    LogServico "HttpPostTxt " & url & ": erro " & Err.Number & " - a tentar curl"
    HttpPostTxt = CurlPostBin(url, bin)
End Function

' Imagem da página do rolo (para o menu e para a folha de obra)
Private Function GerarPreviewRolo() As String
    Dim pg As Page, p As String, ef As ExportFilter
    Dim w As Double, h As Double, pw As Long, ph As Long
    On Error Resume Next
    p = Environ("TEMP") & "\mutoh_rolo.jpg"
    Kill p
    Set pg = ActiveDocument.Pages(ActiveDocument.Pages.Count)
    pg.Activate
    w = pg.SizeWidth: h = pg.SizeHeight
    If w <= 0 Or h <= 0 Then Exit Function
    If h >= w Then
        ph = PX_PREV_ROLO: pw = CLng(PX_PREV_ROLO * w / h)
    Else
        pw = PX_PREV_ROLO: ph = CLng(PX_PREV_ROLO * h / w)
    End If
    If pw < 2 Then pw = 2
    If ph < 2 Then ph = 2
    Set ef = ActiveDocument.ExportBitmap(p, cdrJPEG, cdrCurrentPage, cdrRGBColorImage, pw, ph, 96, 96)
    ef.Finish
    If Len(Dir(p)) > 0 Then GerarPreviewRolo = p
End Function

' Caixa de opção desenhada: quadrado cheio com a cor do material quando escolhida, vazio e cinzento quando não
Private Function Sel(ByVal mat As String, ByVal texto As String) As Boolean
    Sel = InStr(1, vbLf & mat & vbLf, vbLf & texto & vbLf) > 0
End Function

Private Sub Opcao(ByVal lyr As Layer, ByVal L As Double, ByVal T As Double, ByVal x As Double, ByVal y As Double, _
                  ByVal marcado As Boolean, ByVal texto As String, ByVal r As Long, ByVal g As Long, ByVal bl As Long, _
                  Optional ByVal tam As Double = 8.5)
    Dim q As Double: q = tam * 0.38
    If marcado Then
        Retang lyr, L, T, x, y + 0.2, q, q, r, g, bl, r, g, bl
        Retang lyr, L, T, x + q * 0.28, y + 0.2 + q * 0.28, q * 0.44, q * 0.44, 255, 255, 255, 255, 255, 255
        TxtC lyr, L, T, x + q + 1.6, y - 0.2, 40, q + 1, texto, tam, True, 25, 35, 60
    Else
        Retang lyr, L, T, x, y + 0.2, q, q, 255, 255, 255, 170, 175, 185
        TxtC lyr, L, T, x + q + 1.6, y - 0.2, 40, q + 1, texto, tam, False, 150, 155, 165
    End If
End Sub

Private Function Marca(ByVal mat As String, ByVal texto As String) As String
    If InStr(1, vbLf & mat & vbLf, vbLf & texto & vbLf) > 0 Then Marca = "[X] " Else Marca = "[  ] "
End Function

Private Function Txt(ByVal lyr As Layer, ByVal L As Double, ByVal T As Double, _
                     ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, _
                     ByVal s As String, ByVal tam As Double, ByVal negrito As Boolean) As Shape
    Dim sh As Shape
    Set sh = lyr.CreateParagraphText(L + x, T - y, L + x + w, T - y - h, s)
    sh.Text.Story.Font = "Arial"
    sh.Text.Story.Size = tam
    sh.Text.Story.Bold = negrito
    Set Txt = sh
End Function

' Imagem do que vai ser impresso (só os objetos da página do rolo)
' Exporta o que está em "sr" como JPG; o lado maior fica com cerca de maxpx pixéis
' (só se indica a resolução, para a imagem nunca ficar deformada)
Private Function ExportarSel(ByVal sr As ShapeRange, ByVal p As String, ByVal maxpx As Long) As String
    Dim x As Double, y As Double, w As Double, h As Double, m As Double, dpi As Double
    Dim ef As ExportFilter, und As cdrUnit
    On Error Resume Next
    Kill p
    und = ActiveDocument.Unit
    ActiveDocument.Unit = cdrMillimeter
    sr.GetBoundingBox x, y, w, h
    ActiveDocument.Unit = und
    If w <= 0 Or h <= 0 Then Exit Function
    If w > h Then m = w Else m = h
    dpi = maxpx / (m / 25.4)
    If dpi < 10 Then dpi = 10
    If dpi > 150 Then dpi = 150
    sr.CreateSelection
    Set ef = ActiveDocument.ExportBitmap(p, cdrJPEG, cdrSelection, cdrRGBColorImage, 0, 0, dpi, dpi)
    ef.Finish
    If Len(Dir(p)) > 0 Then ExportarSel = p
End Function

Private Function GerarPreviewConteudo() As String
    Dim pg As Page, sr As ShapeRange
    On Error Resume Next
    Set pg = ActiveDocument.Pages(ActiveDocument.Pages.Count)
    pg.Activate
    Set sr = ConteudoPagina(pg)
    If sr.Count = 0 Then Exit Function
    ' no preview as linhas de corte vao mais grossas para se verem (largura em mm, seja qual for a unidade do documento)
    Dim ic As Long, undP As cdrUnit
    undP = ActiveDocument.Unit: ActiveDocument.Unit = cdrMillimeter
    For ic = 1 To sr.Count
        If sr(ic).Name = "CutContour" Then sr(ic).Outline.SetProperties 0.4
    Next ic
    ActiveDocument.Unit = undP
    GerarPreviewConteudo = ExportarSel(sr, Environ("TEMP") & "\mutoh_rolo.jpg", PX_PREV_ROLO)
    ActiveDocument.Unit = cdrMillimeter
    For ic = 1 To sr.Count
        If sr(ic).Name = "CutContour" Then sr(ic).Outline.SetProperties LARG_CORTE
    Next ic
    ActiveDocument.Unit = undP
End Function

' Um preview por plano (paginas "Rolo ... plano k"), para a ficha mostrar todos os planos e nao so o ultimo
Private Sub GerarPreviewsPlanos()
    Dim k As Long, sr As ShapeRange, ic As Long, und As cdrUnit, p As String
    On Error Resume Next
    mPrevPagN = 0
    If Not PLANOS_SEPARADOS Or mPlNPag < 2 Then Exit Sub
    ReDim mPrevPag(1 To mPlNPag)
    und = ActiveDocument.Unit: ActiveDocument.Unit = cdrMillimeter
    For k = 1 To mPlNPag
        If Not mPlPagina(k) Is Nothing Then
            mPlPagina(k).Activate
            Set sr = ConteudoPagina(mPlPagina(k))
            If sr.Count > 0 Then
                For ic = 1 To sr.Count
                    If sr(ic).Name = "CutContour" Then sr(ic).Outline.SetProperties 0.4
                Next ic
                p = ExportarSel(sr, Environ("TEMP") & "\mutoh_rolo_" & k & ".jpg", 500)
                For ic = 1 To sr.Count
                    If sr(ic).Name = "CutContour" Then sr(ic).Outline.SetProperties LARG_CORTE
                Next ic
                mPrevPag(k) = p
            End If
        End If
    Next k
    mPrevPagN = mPlNPag
    ActiveDocument.Pages(ActiveDocument.Pages.Count).Activate
    ActiveDocument.Unit = und
End Sub

' Preview da janela da ficha (onde se escreve o cliente): com varios planos, uma imagem com TODOS os planos, um por baixo
' do outro (pedido do Pedro, 29/11). As imagens de cada plano (GerarPreviewsPlanos) juntam-se com o PowerShell
' (System.Drawing), sem mexer no documento do Corel (o Undo dos cortes a seguir aos previews nao pode ser baralhado).
Private Function PreviewJanela() As String
    Dim k As Long, lista As String, outp As String, ps As String, n As Long
    On Error GoTo Fim
    PreviewJanela = mPrev
    If mPrevPagN < 2 Then Exit Function
    For k = 1 To mPrevPagN
        If Len(mPrevPag(k)) > 0 Then
            If Len(Dir(mPrevPag(k))) > 0 Then lista = lista & IIf(Len(lista) > 0, ",", "") & "'" & mPrevPag(k) & "'": n = n + 1
        End If
    Next k
    If n < 2 Then Exit Function
    outp = Environ("TEMP") & "\mutoh_rolo_todos_" & Format(Now, "hhnnss") & ".jpg"
    ps = "Add-Type -AssemblyName System.Drawing; $f=@(" & lista & "); $im=@($f | ForEach-Object { [Drawing.Image]::FromFile($_) }); " & _
         "$g=24; $w=($im | Measure-Object -Property Width -Maximum).Maximum; $h=($im | Measure-Object -Property Height -Sum).Sum + $g*($im.Count-1); " & _
         "$b=New-Object Drawing.Bitmap ([int]$w),([int]$h); $gr=[Drawing.Graphics]::FromImage($b); $gr.Clear([Drawing.Color]::White); $y=0; " & _
         "foreach($i in $im){ $gr.DrawImage($i,[int](($w-$i.Width)/2),[int]$y,$i.Width,$i.Height); $y+=$i.Height+$g }; " & _
         "$b.Save('" & outp & "',[Drawing.Imaging.ImageFormat]::Jpeg); $gr.Dispose(); $b.Dispose(); $im | ForEach-Object { $_.Dispose() }"
    CreateObject("WScript.Shell").Run "powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -Command """ & ps & """", 0, True
    If Len(Dir(outp)) > 0 Then PreviewJanela = outp Else LogServico "preview com todos os planos: nao consegui juntar as imagens"
    Exit Function
Fim:
    PreviewJanela = mPrev
End Function

' Preview da ficha: um plano = a imagem do rolo; varios planos = todos empilhados na caixa (cada um com a sua altura)
Private Sub PreviewFicha(ByVal lyr As Layer, ByVal L As Double, ByVal T As Double)
    Dim k As Long, n As Long, hh As Double
    On Error Resume Next
    n = mPrevPagN
    If n < 2 Then
        Colocar lyr, L, T, mPrev, 140, 163, 53, 109
        Exit Sub
    End If
    hh = 109 / n
    For k = 1 To n
        If Len(mPrevPag(k)) > 0 Then Colocar lyr, L, T, mPrevPag(k), 140, 163 + (k - 1) * hh, 53, hh - 0.6
    Next k
End Sub

' Imagem de um grupo original (página 1), para a folha de obra
Private Function GerarThumb(ByVal i As Long) As String
    Dim sr As New ShapeRange
    On Error Resume Next
    mOrig(i).Page.Activate
    sr.Add mOrig(i)
    GerarThumb = ExportarSel(sr, Environ("TEMP") & "\mutoh_p" & i & ".jpg", PX_THUMB_FICHA)
End Function

' Primeira placa escolhida na janela do bleed (para vir já preenchida nos materiais)
Private Function PrimeiraPlaca() As String
    Dim i As Long
    On Error Resume Next
    For i = 1 To UBound(mPlacas)
        If Len(mPlacas(i)) > 0 Then
            PrimeiraPlaca = mPlacas(i)
            Exit Function
        End If
    Next i
End Function

' Importa a imagem e põe-na centrada numa caixa (x0,y0 = canto sup. esquerdo, em mm
' a partir do canto sup. esquerdo da página), sempre proporcional
Private Sub Colocar(ByVal lyr As Layer, ByVal L As Double, ByVal T As Double, ByVal caminho As String, _
                    ByVal x0 As Double, ByVal y0 As Double, ByVal mw As Double, ByVal mh As Double)
    Dim pic As Shape, x As Double, y As Double, w As Double, h As Double, fz As Double
    If Len(caminho) = 0 Then Exit Sub
    ' a imagem importada e a que ficou NOVA no topo da camada (antes usava ActiveShape, que podia ainda ser a imagem anterior:
    ' a anterior era redimensionada outra vez e a nova ficava enorme por cima da folha)
    Dim n0 As Long, k As Long, tmr As Single, okImp As Boolean
    On Error Resume Next
    n0 = lyr.Shapes.Count
    lyr.Import caminho
    DoEvents
    tmr = Timer
    Do
        If lyr.Shapes.Count > n0 Then
            For k = 1 To lyr.Shapes.Count - n0
                If lyr.Shapes(k).Type = cdrBitmapShape Then Set pic = lyr.Shapes(k): okImp = True: Exit For
            Next k
        End If
        If okImp Then Exit Do
        DoEvents
    Loop While Abs(Timer - tmr) < 6
    On Error GoTo 0
    If Not okImp Then Exit Sub
    pic.GetBoundingBox x, y, w, h
    If w <= 0 Or h <= 0 Then Exit Sub
    fz = mw / w
    If mh / h < fz Then fz = mh / h
    pic.SetSize w * fz, h * fz
    pic.GetBoundingBox x, y, w, h
    pic.Move (L + x0 + (mw - w) / 2) - x, (T - y0) - (y + h)
    mLogoDir = x0 + (mw + w) / 2
End Sub

' Rectângulo com preenchimento (fr,fg,fb) e contorno (cr,cg,cb); x,y = canto sup. esq. em mm
Private Function Retang(ByVal lyr As Layer, ByVal L As Double, ByVal T As Double, _
                        ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, _
                        ByVal fr As Long, ByVal fg As Long, ByVal fb As Long, _
                        ByVal cr As Long, ByVal cg As Long, ByVal cb As Long) As Shape
    Dim sh As Shape, s2 As Shape, r As Double
    If mArredondar And x > 0.5 And w >= 3 And h >= 3 Then
        ' cantos um pouco arredondados e sombra leve nos cartoes grandes
        r = 1.2
        If r > h / 4 Then r = h / 4
        If r > w / 4 Then r = w / 4
        If w >= 15 And h >= 12 Then
            Set s2 = lyr.CreateRectangle2(L + x + 0.7, T - y - h - 0.7, w, h, r, r, r, r)
            s2.Fill.UniformColor.RGBAssign 205, 205, 210
            s2.Outline.SetNoOutline
        End If
        Set sh = lyr.CreateRectangle2(L + x, T - y - h, w, h, r, r, r, r)
    Else
        Set sh = lyr.CreateRectangle(L + x, T - y, L + x + w, T - y - h)
    End If
    sh.Fill.UniformColor.RGBAssign fr, fg, fb
    sh.Outline.Width = 0.3
    sh.Outline.Color.RGBAssign cr, cg, cb
    Set Retang = sh
End Function

' Uma linha do bloco Folha de trabalho: rotulo a branco a esquerda e valor numa faixa branca fina (4,8 mm)
Private Sub LinhaFolha(ByVal lyr As Layer, ByVal L As Double, ByVal T As Double, ByVal y As Double, _
                       ByVal xv As Double, ByVal wv As Double, ByVal rotulo As String, ByVal valor As String, _
                       ByVal tam As Double, ByVal negrito As Boolean)
    TxtMeio lyr, L, T, 17, y, 26, 4, rotulo, 7, True, 255, 255, 255
    Retang lyr, L, T, xv, y, wv, 4, 255, 255, 255, 255, 255, 255
    TxtMeio lyr, L, T, xv, y, wv, 4, valor, tam, negrito, 0, 0, 0, (wv < 40)
End Sub

' Texto numa linha, centrado na altura da caixa (x,y,w,h em mm a partir do canto sup. esq.);
' encolhe se nao couber na largura; centrarX = centrado tambem na largura
Private Sub TxtMeio(ByVal lyr As Layer, ByVal L As Double, ByVal T As Double, _
                    ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, _
                    ByVal s As String, ByVal tam As Double, ByVal negrito As Boolean, _
                    ByVal r As Long, ByVal g As Long, ByVal b As Long, Optional ByVal centrarX As Boolean = False)
    Dim sh As Shape, bx As Double, by As Double, bw As Double, bh As Double, pad As Double
    On Error Resume Next
    If Len(s) = 0 Then Exit Sub
    pad = 1.2
    Set sh = lyr.CreateArtisticText(L + x + pad, T - y - h / 2, s)
    sh.Text.Story.Font = "Arial"
    sh.Text.Story.Size = tam
    sh.Text.Story.Bold = negrito
    sh.Text.Story.Fill.UniformColor.RGBAssign r, g, b
    sh.GetBoundingBox bx, by, bw, bh
    If bw > w - 2 * pad And bw > 0 Then
        sh.SetSize (w - 2 * pad), bh * (w - 2 * pad) / bw
        sh.GetBoundingBox bx, by, bw, bh
    End If
    If centrarX Then
        sh.Move (L + x + (w - bw) / 2) - bx, (T - y - h / 2) - (by + bh / 2)
    Else
        sh.Move (L + x + pad) - bx, (T - y - h / 2) - (by + bh / 2)
    End If
End Sub

' Texto com cor
Private Sub TxtC(ByVal lyr As Layer, ByVal L As Double, ByVal T As Double, _
                 ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, _
                 ByVal s As String, ByVal tam As Double, ByVal negrito As Boolean, _
                 ByVal r As Long, ByVal g As Long, ByVal b As Long)
    Dim sh As Shape
    Set sh = Txt(lyr, L, T, x, y, w, h, s, tam, negrito)
    On Error Resume Next
    sh.Text.Story.Fill.UniformColor.RGBAssign r, g, b
End Sub

' Caixa com faixa de título colorida
Private Sub Caixa(ByVal lyr As Layer, ByVal L As Double, ByVal T As Double, _
                  ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, _
                  ByVal r As Long, ByVal g As Long, ByVal b As Long, ByVal titulo As String)
    Retang lyr, L, T, x, y, w, h, 248, 248, 250, r, g, b
    Retang lyr, L, T, x, y, w, 6.5, r, g, b, r, g, b
    TxtC lyr, L, T, x + 2, y + 0.8, w - 4, 5, titulo, 8.5, True, 255, 255, 255
End Sub

' Escala que o PDF de impressao vai levar (paginas com mais de 5 m saem a 1:N)
Private Function CalcEscala() As Long
    Dim k As Long, kk As Long, und As cdrUnit
    On Error Resume Next
    CalcEscala = 1
    und = ActiveDocument.Unit
    ActiveDocument.Unit = cdrMillimeter
    For k = 2 To ActiveDocument.Pages.Count
        kk = FatorPdf(ActiveDocument.Pages(k))
        If PDF_LONGO_ESCALA And kk > CalcEscala Then CalcEscala = kk
    Next k
    ActiveDocument.Unit = und
End Function

' Mostra a janela Folha de trabalho / Materiais e guarda as respostas
Private Sub PerguntarFolha()
    Dim f As frmMateriais, lb As MSForms.Label
    mVoltarFolha = False: mImprimir = False: mMsgImp = ""
    mFolhaOk = False: mCli = "": mDescT = "": mDEntrega = "": mMatSel = "": mObsSel = "": mResp = ""
    mDFicha = Now
    Set f = New frmMateriais
    LogServico "passo: janela da ficha"
    Dim pvJ As String: pvJ = PreviewJanela()
    LogServico "preview da janela da ficha: " & IIf(Len(pvJ) = 0, "VAZIO", pvJ) & " planos=" & mPrevPagN
    ' 06/12 (Pedro: ficha 0297 ficou com o desenho de outro trabalho): guarda JA uma copia da imagem DESTE trabalho
    mPrevFicha = ""
    If Len(pvJ) > 0 Then
        If Len(Dir(pvJ)) > 0 Then
            On Error Resume Next
            Kill Environ("TEMP") & "\ep_prev_ficha_janela.jpg"
            Err.Clear: FileCopy pvJ, Environ("TEMP") & "\ep_prev_ficha_janela.jpg"
            If Err.Number = 0 Then mPrevFicha = Environ("TEMP") & "\ep_prev_ficha_janela.jpg"
            Err.Clear
            On Error GoTo 0
        End If
    End If
    f.Preparar pvJ, "Servi" & ChrW(231) & "o n.º " & mNumero
    LogServico "passo: janela preparada"
    If Len(mInfoImp) > 0 Then f.DefinirResumo mResRolo, mResLg, mResTot, mResTot, mResAreaP, mApr, CLng(mEscala): f.DefinirPlacasM2 ListaPlacasM2()
    LogServico "passo: resumo na janela"
    If mTemCache Then f.Restaurar mcMat, mcCli, mcDesc, mcEnt, mcResp, mcObs
    If Len(mEditNum) > 0 Then f.BloquearFichaCriada      ' 04/12 (Pedro): ficha ja criada -> so a entrega se muda
    If Not mTemCache And Not mEditar And Len(NovaCli) > 0 Then f.Restaurar NovaMat, NovaCli, NovaDesc, Trim$(NovaEnt & IIf(Len(NovaEnt) > 0 And Len(NovaHora) > 0, " " & NovaHora, "")), NovaResp, NovaObs   ' ja escrito na NOVA FICHA
    f.ImpObjetos = ImpObjetosTxt()       ' a impressao (vinil/laminacao) ja foi escolhida objeto a objeto
    LogServico "passo: a redesenhar o Corel"
    ' 08/12 19:04: sem ActiveWindow.Refresh/DoEvents aqui - era o Corel a pintar as paginas enormes a escala (crash)
    LogServico "passo: a mostrar a janela"
    Do
        f.PedirVer = False
        f.Show
        If f.PedirVer Then
            EditarPreviewCorel True
            mPrev = GerarPreviewConteudo()       ' o desenho mudou: refaz a imagem do preview da ficha
            GerarPreviewsPlanos: CalcularMateriais      ' e os previews de cada plano/material
            f.AtualizarPreview PreviewJanela()
        End If
    Loop While f.PedirVer
    mVoltarFolha = f.Voltar
    If mVoltarFolha Then mcMat = f.Materiais: mcCli = f.Cliente: mcDesc = f.DescTrabalho: mcEnt = f.DataEntrega: mcResp = f.Responsavel: mcObs = f.obs: mTemCache = True
    If Not f.Cancelado Then
        mFolhaOk = True
        mImprimir = f.Imprimir
        mMatSel = JuntarMat(f.Materiais, ImpObjetosTxt()): mObsSel = f.obs
        mCli = f.Cliente: mDescT = f.DescTrabalho: mDFicha = f.DataFicha: mDEntrega = f.DataEntrega: mResp = f.Responsavel
    End If
    Unload f
End Sub

' Nome dos ficheiros: CLIENTE_NUMERO_DESCRICAO (sem caracteres invalidos)
Private Function NomeBase() As String
    Dim c As String, d As String
    c = NomeLimpo(mCli, 40)
    If Len(c) = 0 Then
        c = ActiveDocument.Name
        If InStrRev(c, ".") > 0 Then c = Left$(c, InStrRev(c, ".") - 1)
        c = NomeLimpo(c, 40)
    End If
    NomeBase = c & "_" & mNumero
    d = NomeLimpo(mDescT, 50)
    If Len(d) > 0 Then NomeBase = NomeBase & "_" & d
End Function

Private Function NomeLimpo(ByVal s As String, ByVal maxLen As Long) As String
    Dim i As Long, ch As String, r As String
    s = Trim$(s)
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If InStr("\/:*?""<>|", ch) > 0 Or AscW(ch) < 32 Then
            r = r & "-"
        ElseIf ch = " " Then
            r = r & "_"
        Else
            r = r & ch
        End If
    Next i
    Do While InStr(r, "__") > 0: r = Replace(r, "__", "_"): Loop
    If Len(r) > maxLen Then r = Left$(r, maxLen)
    Do While Right$(r, 1) = "_" Or Right$(r, 1) = "." Or Right$(r, 1) = "-"
        r = Left$(r, Len(r) - 1)
    Loop
    NomeLimpo = r
End Function

' Botao Print da folha final. A impressora vem de impressora.txt (1.a linha), na pasta do plugin:
'   - vazio / sem ficheiro = impressora predefinida do Windows
'   - o nome de uma impressora (como aparece no Windows)
'   - PDF = nao imprime: copia a folha de obra (PDF) para o Ambiente de trabalho (para testar sem impressora)
Private Sub ImprimirFolha(ByVal doc As Document, ByVal pg As Long, ByVal pdf As String)
    Dim nome As String, f As Integer, desk As String, dest As String, i As Long
    On Error GoTo Erro
    mMsgImp = ""
    If Len(Dir(PB() & "\impressora.txt")) > 0 Then
        f = FreeFile
        Open PB() & "\impressora.txt" For Input As #f
        If Not EOF(f) Then Line Input #f, nome
        Close #f
    End If
    nome = Trim$(nome)
    If UCase$(nome) = "PDF" Then
        desk = CreateObject("WScript.Shell").SpecialFolders("Desktop")
        dest = desk & "\" & Mid$(pdf, InStrRev(pdf, "\") + 1)
        FileCopy pdf, dest
        mMsgImp = vbCrLf & "Print: PDF copiado para o Ambiente de trabalho (" & dest & ")"
        Exit Sub
    End If
    If Len(nome) > 0 Then
        For i = 1 To Application.Printers.Count
            If StrComp(Application.Printers(i).Name, nome, vbTextCompare) = 0 Then
                CallByName doc.PrintSettings, "Printer", VbSet, Application.Printers(i)
                Exit For
            End If
        Next i
        If i > Application.Printers.Count Then Err.Raise 5, , "impressora '" & nome & "' n" & ChrW(227) & "o encontrada"
    End If
    With doc.PrintSettings
        .PrintRange = prnPageRange
        .PageRange = CStr(pg)
        .Copies = 1
    End With
    doc.PrintOut
    mMsgImp = vbCrLf & "Print: folha de obra enviada para " & IIf(Len(nome) > 0, nome, "a impressora predefinida")
    Exit Sub
Erro:
    mMsgImp = vbCrLf & "Print: n" & ChrW(227) & "o consegui imprimir (" & Err.Description & ")"
End Sub

' Torna a folha de obra preenchivel (caixas de marcar + data automatica) com o MutohPdfForm.ps1.
' Se o script nao existir ou falhar, a folha fica como foi gravada.
Private Sub CamposPdf(ByVal pdf As String)
    Dim ps As String, cmd As String
    On Error Resume Next
    ps = PB() & "\MutohPdfForm.ps1"
    If Len(Dir(ps)) = 0 Or Len(mSpecPdf) = 0 Then Exit Sub
    cmd = "powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File """ & ps & """ -Pdf """ & pdf & """ -Spec """ & mSpecPdf & """"
    CreateObject("WScript.Shell").Run cmd, 0, True
End Sub
' Cartoes das pecas da ficha. soCncLaser = True: so as pecas que vao para CNC ou LASER (ficha da pasta CNC LASER).
' Devolve as formas desenhadas (para a ficha CNC LASER as apagar e redesenhar so com as pecas dela).
Private Function DesenharPecasFicha(ByVal lyr As Layer, ByVal L As Double, ByVal T As Double, ByVal n As Long, ByVal soCncLaser As Boolean) As Collection
    Dim col As New Collection, antes As Long, depois As Long, j As Long
    Dim idx() As Long, m As Long, i As Long, k As Long, x As Double, y As Double, c As String, pl As String
    Dim pcN As Long, pcCols As Long, pcRows As Long, pcW As Double, pcH As Double, pcCw As Double, pcCh As Double, pcFs As Double
    On Error Resume Next
    antes = lyr.Shapes.Count
    ReDim idx(1 To n + 1)
    For i = 1 To n
        If Not soCncLaser Then
            m = m + 1: idx(m) = i
        ElseIf Entra(i, "CNC") Or Entra(i, "LASER") Then
            m = m + 1: idx(m) = i
        End If
    Next i
    ' as pecas ocupam a janela toda: 1 peca = janela inteira; 2 = uma por cima da outra; 3-4 = 2x2; 5-6 = 2x3
    pcN = m: If pcN > 6 Then pcN = 6
    If pcN <= 1 Then
        pcCols = 1: pcRows = 1
    ElseIf pcN = 2 Then
        pcCols = 1: pcRows = 2
    Else
        pcCols = 2: pcRows = (pcN + 1) \ 2
    End If
    pcW = 114: pcH = 110: If m > 6 Then pcH = 105
    pcCw = (pcW - (pcCols - 1) * 2) / pcCols
    pcCh = (pcH - (pcRows - 1) * 2) / pcRows
    pcFs = 7: If pcN = 1 Then pcFs = 9
    For k = 1 To pcN
        i = idx(k)
        x = 17 + ((k - 1) Mod pcCols) * (pcCw + 2)
        y = 163 + ((k - 1) \ pcCols) * (pcCh + 2)
        ' 09/12 (Pedro): cartao com faixa "OBJETO N" em cima; por baixo da imagem a medida real e, a direita, um quadrado
        ' azul pequeno com os planos, o tamanho do plano e a escala
        Retang lyr, L, T, x, y, pcCw, pcCh, 255, 255, 255, 190, 190, 190
        Retang lyr, L, T, x, y, pcCw, 4.5, 60, 60, 60, 60, 60, 60
        c = "OBJETO " & i
        If Len(mDescs(i)) > 0 Then c = c & "  -  " & mDescs(i)
        TxtMeio lyr, L, T, x, y, pcCw, 4.5, c, 7, True, 255, 255, 255, True
        Colocar lyr, L, T, mFcThumb(i), x + 1, y + 5.5, pcCw - 2, pcCh - 5.5 - 15.5
        If Len(mPlacas(i)) > 0 Then pl = "Placa " & mPlacas(i) Else pl = "sem placa"
        Dim sw As Double, shh As Double, sx2 As Double, sy2 As Double, tw2 As Double, ty2 As Double
        Dim pgW As Double, pgH As Double, pgE As Long, nPl As Long
        sw = 14: shh = 12
        tw2 = pcCw - sw - 3
        ty2 = y + pcCh - 15
        TxtMeio lyr, L, T, x + 0.5, ty2, tw2, 2.2, "Medida real", 5, True, 110, 110, 110
        TxtMeio lyr, L, T, x + 0.5, ty2 + 2, tw2, 3.4, mFcDim(i), 8, True, 30, 30, 30
        TxtMeio lyr, L, T, x + 0.5, ty2 + 5.5, tw2, 2.9, "Qtd: " & QtdDe(i) & "   " & ChrW(183) & "   bleed " & FmtMmF(mLista(i)) & " mm", 6, False, 30, 30, 30
        TxtMeio lyr, L, T, x + 0.5, ty2 + 8.4, tw2, 2.7, pl, 5.6, False, 30, 30, 30
        TxtMeio lyr, L, T, x + 0.5, ty2 + 11.1, tw2, 2.7, mFcMat, 5.6, False, 30, 30, 30
        nPl = PlanosDe(i)
        PlanoRealDeObj i, pgW, pgH, pgE
        sx2 = x + pcCw - 1 - sw
        sy2 = y + pcCh - 1.2 - shh
        Retang lyr, L, T, sx2, sy2, sw, shh, 25, 35, 60, 25, 35, 60
        TxtMeio lyr, L, T, sx2, sy2 + 0.4, sw, 4.4, nPl & IIf(nPl = 1, " plano", " planos"), 6.5, True, 255, 255, 255, True
        If pgW > 0 Then TxtMeio lyr, L, T, sx2, sy2 + 4.6, sw, 3, Format(pgW / 1000, "0.00") & " x " & Format(pgH / 1000, "0.00") & " m", 4.6, True, 255, 255, 255, True
        Retang lyr, L, T, sx2 + 1.5, sy2 + 8.1, sw - 3, 3, 242, 140, 0, 242, 140, 0
        TxtMeio lyr, L, T, sx2 + 1.5, sy2 + 8.1, sw - 3, 3, "1:" & pgE, 5.5, True, 255, 255, 255, True
    Next k
    If m > 6 Then TxtC lyr, L, T, 17, 269, 114, 4, "... e mais " & (m - 6) & " pe" & ChrW(231) & "a(s) (ver PDF de impress" & ChrW(227) & "o)", 7, False, 90, 100, 120
    depois = lyr.Shapes.Count
    For j = 1 To depois - antes          ' as formas novas ficam por cima (indices 1..)
        col.Add lyr.Shapes(j)
    Next j
    Set DesenharPecasFicha = col
End Function

' 09/12: tamanho REAL (mm, ja multiplicado pela escala) do plano onde esta o objeto i e a escala desse plano
Private Sub PlanoRealDeObj(ByVal i As Long, ByRef w As Double, ByRef h As Double, ByRef e As Long)
    Dim rr As Long, k As Long, pg As Page
    On Error Resume Next
    w = 0: h = 0: e = 1
    For rr = 1 To mPlN
        If mPlObj(rr) = i Then k = mPlPg(rr): Exit For
    Next rr
    If k < 1 Then Exit Sub
    Set pg = mPlPagina(k)
    If pg Is Nothing Then Exit Sub
    e = EscalaNasc(pg): If e < 1 Then e = 1
    w = pg.SizeWidth * e: h = pg.SizeHeight * e
End Sub

' largura do rolo (1,00 / 1,37 / 1,58 m) onde cabe uma pagina com esta largura real (mm)
Private Function RoloDe(ByVal wReal As Double) As Double
    RoloDe = ROLO_1
    If wReal > ROLO_1 + 0.5 Then RoloDe = ROLO_2
    If wReal > ROLO_2 + 0.5 Then RoloDe = ROLO_3
End Function

' mm sem casas a mais (0,000001 -> 0; 2,5 -> 2,5; 3 -> 3)
Private Function FmtMmF(ByVal v As Double) As String
    Dim t As String
    t = Format(Round(v, 1), "0.0")
    If Right$(t, 2) = ",0" Or Right$(t, 2) = ".0" Then t = Left$(t, Len(t) - 2)
    FmtMmF = t
End Function

' 09/12 (Pedro): caixa ROLO da ficha - uma linha por plano: "Objeto 1: 1,00 x 5,97 m x 2 planos = 11,94 m2"
Private Function LinhasRoloFicha(ByRef tot As Double) As String
    Dim k As Long, rr As Long, objs As String, o As Long, pg As Page, e As Long, wR As Double, hR As Double
    Dim rep As Long, m2 As Double, t As String, nO As Long, prim As Long
    On Error Resume Next
    tot = 0
    For k = 1 To mPlNPag
        Set pg = Nothing
        Set pg = mPlPagina(k)
        If Not pg Is Nothing Then
            objs = "": nO = 0: prim = 0
            For rr = 1 To mPlN
                If mPlPg(rr) = k Then
                    o = mPlObj(rr)
                    If InStr(objs & ",", "," & o & ",") = 0 Then
                        objs = objs & "," & o: nO = nO + 1
                        If prim = 0 Then prim = o
                    End If
                End If
            Next rr
            If nO > 0 Then
                e = EscalaNasc(pg): If e < 1 Then e = 1
                wR = RoloDe(pg.SizeWidth * e): hR = pg.SizeHeight * e
                rep = 1: If nO = 1 Then rep = PlanosDe(prim)
                m2 = (wR / 1000) * (hR / 1000) * rep
                tot = tot + m2
                If Len(t) > 0 Then t = t & vbCr
                t = t & IIf(nO = 1, "Objeto ", "Objetos ") & Replace(Mid$(objs, 2), ",", ", ") & ":  " & Format(wR / 1000, "0.00") & " x " & Format(hR / 1000, "0.00") & " m" & _
                    IIf(rep > 1, " x " & rep & " planos", "") & " = " & Format(m2, "0.00") & " m" & ChrW(178)
            End If
        End If
    Next k
    LinhasRoloFicha = t
End Function

' 09/12 (Pedro): etiqueta pequena no principio de cada print (letras com ate 6 mm no vinil), na faixa das miras de cima,
' depois da marca preta da Roland: objeto, medida real, tamanho do plano, escala e ficha
Private Sub EtiquetaPlano(ByVal k As Long, ByVal wReal As Double, ByVal hReal As Double)
    Dim pg As Page, e As Long, rr As Long, objs As String, o As Long, nO As Long, prim As Long, t As String
    Dim s As Shape, x As Double, y As Double, w As Double, h As Double, tx As Double, ty As Double, tw As Double, th As Double
    Dim x0 As Double, mxW As Double
    On Error GoTo Falha
    Set pg = mPlPagina(k)
    e = 1: If mPlEsc(k) > 1 Then e = mPlEsc(k)
    For rr = 1 To mPlN
        If mPlPg(rr) = k Then
            o = mPlObj(rr)
            If InStr(objs & ",", "," & o & ",") = 0 Then
                objs = objs & "," & o: nO = nO + 1
                If prim = 0 Then prim = o
            End If
        End If
    Next rr
    If nO = 0 Then Exit Sub
    If nO = 1 Then
        mOrig(prim).GetBoundingBox x, y, w, h, False
        t = "OBJETO " & prim & "  " & ChrW(183) & "  " & Format(w, "0") & " x " & Format(h, "0") & " mm"
    Else
        t = "OBJETOS " & Replace(Mid$(objs, 2), ",", ", ")
    End If
    t = t & "  " & ChrW(183) & "  plano " & Format(wReal / 1000, "0.00") & " x " & Format(hReal / 1000, "0.00") & " m  " & ChrW(183) & _
        "  escala 1:" & e & IIf(e > 1, " (RIP a " & e * 100 & " %)", "")
    If Len(mNumero) > 0 Then t = t & "  " & ChrW(183) & "  ficha " & mNumero
    Set s = pg.ActiveLayer.CreateArtisticText(pg.LeftX, pg.TopY, t)
    s.Text.Story.Font = "Arial"
    s.Text.Story.Size = 20 / e                 ' Arial 20 pt = maiusculas com ~5 mm (nunca mais de 6 mm no vinil)
    s.Text.Story.Fill.UniformColor.CMYKAssign 0, 0, 0, 85
    s.Name = "EASY etiqueta"
    s.GetBoundingBox tx, ty, tw, th, False
    x0 = pg.LeftX + 45 / e                     ' depois da bola e da marca preta da Roland (ate ~36 mm)
    mxW = pg.SizeWidth - 2 * (45 / e)
    If tw > mxW And mxW > 0 Then
        s.SetSize mxW, th * mxW / tw
        s.GetBoundingBox tx, ty, tw, th, False
    End If
    s.Move x0 - tx, (pg.TopY - 6 / e) - (ty + th / 2)   ' a altura do centro das bolas de cima
    LogServico "plano " & k & ": etiqueta " & t
    Exit Sub
Falha:
    LogServico "plano " & k & ": etiqueta FALHOU " & Err.Description
End Sub

' Ficha de obra para a pasta CNC LASER: igual (mesmo numero), so muda a palavra por baixo da data de entrada
Private Sub FichaCncLaser(ByVal orig As Document, ByVal lyr As Layer, ByVal L As Double, ByVal T As Double, ByVal n As Long, _
                          ByVal hdBox As Shape, ByVal hdTx As Shape, ByVal hdX As Double, ByVal hdW As Double, ByVal hdArr As Boolean)
    Dim i As Long, temCL As Boolean, q As String, fic As String, bw As Double, salvaArr As Boolean, grupo As Boolean
    On Error Resume Next
    For i = 1 To UBound(mDests)
        If TemCorte(i) Then
            If Entra(i, "CNC") Or Entra(i, "LASER") Then temCL = True
        End If
    Next i
    If Not temCL Then Exit Sub
    q = PastaCncLaser()
    If Len(q) = 0 Then Exit Sub
    fic = q & "\" & NomeBase() & "_SERVICO.pdf"
    mCncLaserCli = mCli
    orig.BeginCommandGroup "Ficha CNC LASER"
    grupo = True
    hdBox.Delete
    hdTx.Delete
    ' cabecalho verde (em vez do azul) nas fichas de CNC / LASER
    mHdBar.Fill.UniformColor.RGBAssign 22, 128, 72
    mHdBar.Outline.Color.RGBAssign 22, 128, 72
    ' so as pecas que vao para CNC ou LASER
    If Not mPcShp Is Nothing Then
        For i = mPcShp.Count To 1 Step -1
            mPcShp(i).Delete
        Next i
        Set mPcShp = DesenharPecasFicha(lyr, L, T, mFcN, True)
    End If
    bw = Len("CNC LASER") * 2.4 + 9
    salvaArr = mArredondar
    mArredondar = hdArr
    Retang lyr, L, T, hdX + hdW / 2 - bw / 2, 21.4, bw, 6, 255, 255, 255, 255, 255, 255
    TxtMeio lyr, L, T, hdX + hdW / 2 - bw / 2, 21.8, bw, 5.2, "CNC LASER", 10, True, 25, 35, 60, True
    mArredondar = salvaArr
    orig.EndCommandGroup
    With orig.PDFSettings
        .PublishRange = pdfPageRange
        .PageRange = CStr(n)
    End With
    QualidadeFicha
    PubPDF orig, fic
    CamposPdf fic
    If grupo Then orig.Undo
End Sub

' Grava a folha de obra em PDF (com as respostas de PerguntarFolha)
' (usa uma página temporária no próprio documento, que é desfeita no fim)
Private Function FolhaDeObra(ByVal resumo As String) As String
    Dim f As frmMateriais, orig As Document, lyr As Layer, pg As Page, und As cdrUnit
    Dim mat As String, obs As String, msg As String, matTxt As String, m2txt As String, nm As String
    Dim nome As String, ficheiro As String, L As Double, T As Double
    Dim a As String, b As String, c As String, i As Long, k As Long, n As Long, linhas() As String
    Dim x As Double, y As Double, w As Double, h As Double
    Dim wp As Double, hp As Double, tot As Double, areaP As Double, rolTxt As String
    Dim thumbs(1 To 6) As String, dimTxt(1 To 6) As String, pl As String
    Dim aberto As Boolean, rolo1 As Double, pastaProd As String
    On Error GoTo Erro
    ' a janela dos materiais ja foi mostrada antes (PerguntarFolha), para os nomes dos PDFs levarem o cliente
    If Not mFolhaOk Then
        mPecasTxt = ""
        Exit Function
    End If
    mat = mMatSel: obs = mObsSel
    Dim cli As String, descT As String, dFicha As Date, dEntrega As String
    cli = mCli: descT = mDescT: dFicha = mDFicha: dEntrega = mDEntrega

    Set orig = ActiveDocument
    und = orig.Unit
    orig.Unit = cdrMillimeter
    nome = orig.Name
    If InStrRev(nome, ".") > 0 Then nome = Left$(nome, InStrRev(nome, ".") - 1)
    pastaProd = PastaCliente()
    ficheiro = pastaProd & "\" & NomeBase() & "_SERVICO.pdf"

    ' Material escolhido (as placas vêm da janela do bleed, objeto a objeto)
    linhas = Split(mat, vbLf)
    For i = 0 To UBound(linhas)
        If Len(linhas(i)) > 0 And Not (linhas(i) = "Lonas" And InStr(mat, "Lonas ") > 0) Then
            If Len(matTxt) > 0 Then matTxt = matTxt & ", "
            matTxt = matTxt & linhas(i)
        End If
    Next i
    If Len(matTxt) = 0 Then matTxt = "-"

    ' Rolo(s) usado(s) e metros quadrados gastos (largura do rolo x comprimento da página)
    For k = 2 To orig.Pages.Count
        wp = orig.Pages(k).SizeWidth * EscalaNasc(orig.Pages(k)) / 1000: hp = orig.Pages(k).SizeHeight * EscalaNasc(orig.Pages(k)) / 1000
        rolTxt = rolTxt & "Vinil de " & Format(wp, "0.00") & " m de largura: " & Format(hp, "0.00") & _
                 " m de comprimento = " & Format(wp * hp, "0.00") & " m²" & vbCr
        tot = tot + wp * hp
    Next k
    If orig.Pages.Count >= 2 Then rolo1 = orig.Pages(2).SizeWidth * EscalaNasc(orig.Pages(2)) / 1000
    Dim escF As Long, kkF As Long, compTot As Double
    escF = 1
    For k = 2 To orig.Pages.Count
        compTot = compTot + orig.Pages(k).SizeHeight * EscalaNasc(orig.Pages(k)) / 1000
        kkF = FatorPdf(orig.Pages(k))
        If kkF > escF Then escF = kkF
    Next k
    If PDF_LONGO_ESCALA And escF > mEscala Then mEscala = escF
    If orig.Pages.Count > 2 Then rolTxt = rolTxt & "Total gasto: " & Format(tot, "0.00") & " m²" & vbCr

    ' Medida real de cada grupo e imagem de cada um (página 1)
    n = 0
    If Not mOrig Is Nothing Then n = mOrig.Count
    ReDim mFcThumb(0 To n + 1): ReDim mFcDim(0 To n + 1): mFcMat = matTxt: mFcN = n
    For i = 1 To n
        mOrig(i).GetBoundingBox x, y, w, h, False
        areaP = areaP + (w / 1000) * (h / 1000) * QPlano(i)   ' so o plano unico
        mFcDim(i) = Format(w, "0") & " x " & Format(h, "0") & " mm"
        mFcThumb(i) = GerarThumb(i)
    Next i
    If n > 0 Then rolTxt = rolTxt & "Área das peças (medida real): " & Format(areaP, "0.00") & " m²"
    ' Medida real impressa (limites do que está nas páginas do rolo, sem guias): X = maior largura, Y = soma das alturas
    Dim xReal As Double, yReal As Double, pg2 As Page, lyr2 As Layer, sh2 As Shape
    Dim x0 As Double, y0 As Double, x1 As Double, y1 As Double, temSh As Boolean
    For k = 2 To orig.Pages.Count
        Set pg2 = orig.Pages(k)
        temSh = False
        For Each lyr2 In pg2.Layers
            If Not lyr2.IsSpecialLayer Then
                For Each sh2 In lyr2.Shapes
                    sh2.GetBoundingBox x, y, w, h, False
                    If Not temSh Then
                        x0 = x: y0 = y: x1 = x + w: y1 = y + h: temSh = True
                    Else
                        If x < x0 Then x0 = x
                        If y < y0 Then y0 = y
                        If x + w > x1 Then x1 = x + w
                        If y + h > y1 Then y1 = y + h
                    End If
                Next sh2
            End If
        Next lyr2
        If temSh Then
            If (x1 - x0) / 1000 > xReal Then xReal = (x1 - x0) / 1000
            yReal = yReal + (y1 - y0) / 1000
        End If
    Next k
    orig.Pages(orig.Pages.Count).Activate

    orig.BeginCommandGroup "Easy Print folha de obra"
    aberto = True
    Set pg = orig.AddPagesEx(1, 210, 297)
    pg.Activate
    mArredondar = True
    Set lyr = pg.ActiveLayer
    L = pg.LeftX: T = pg.TopY

    ' ---------- Cabeçalho ----------
    Dim logo As String, pastaM As String
    pastaM = PB() & "\Macro MUTOH"
    ' logotipo Point Pear (branco, para fundo escuro): C:\MUTOH\logo.png
    logo = PB() & "\logo.png"
    If Len(Dir(logo)) = 0 Then logo = pastaM & "\logo_pointpear.png"
    mLogoDir = 60
    Set mHdBar = Retang(lyr, L, T, 0, 0, 210, 30, 25, 35, 60, 25, 35, 60)
    If Len(Dir(logo)) > 0 Then
        Colocar lyr, L, T, logo, 10, 3, 50, 24
    Else
        Retang lyr, L, T, 10, 5, 50, 20, 255, 255, 255, 255, 255, 255
        TxtC lyr, L, T, 12, 8, 46, 8, "POINT PEAR", 15, True, 25, 35, 60
        TxtC lyr, L, T, 12, 17, 46, 6, "Gráfica · Amora", 8, False, 90, 100, 120
    End If
    ' titulo so "SERVICO", centrado entre o fim REAL do logotipo e o retangulo do numero (comeca a 164 mm)
    ' (titulo e data um pouco para a esquerda; por baixo, MUTOH numa caixa branca com letras azuis)
    Dim hdW As Double, hdX As Double
    hdW = 164 - mLogoDir - 10: hdX = mLogoDir
    TxtMeio lyr, L, T, hdX, 3.5, hdW, 12, "SERVI" & ChrW(199) & "O", 24, True, 255, 255, 255, True
    TxtMeio lyr, L, T, hdX, 14.6, hdW, 6, "Entrada: " & Format(dFicha, "dd/mm/yyyy"), 10, False, 200, 210, 230, True
    Dim hdTxt As String, hdBw As Double, hdBox As Shape, hdTx As Shape, hdArr As Boolean
    hdTxt = "MUTOH"
    hdBw = Len(hdTxt) * 2.4 + 9      ' a caixa branca ajusta-se ao tamanho da palavra
    hdArr = mArredondar
    Set hdBox = Retang(lyr, L, T, hdX + hdW / 2 - hdBw / 2, 21.4, hdBw, 6, 255, 255, 255, 255, 255, 255)
    TxtMeio lyr, L, T, hdX + hdW / 2 - hdBw / 2, 21.8, hdBw, 5.2, hdTxt, 10, True, 25, 35, 60, True
    Dim hdS As Shape
    On Error Resume Next
    For Each hdS In lyr.Shapes
        If hdS.Type = cdrTextShape Then
            If hdS.Text.Story.Text = hdTxt Then Set hdTx = hdS: Exit For
        End If
    Next hdS
    On Error GoTo Erro
    ' caixa do N.o (mais pequena e discreta, pedido do Pedro 29/11): fundo branco, contorno laranja fino, numero a laranja,
    ' e por baixo a previsao de entrega
    Retang lyr, L, T, 172, 4, 28, 18, 255, 255, 255, 242, 140, 0
    TxtMeio lyr, L, T, 172, 4.6, 28, 3, "N.º", 6, False, 150, 150, 150, True
    TxtMeio lyr, L, T, 172, 7.4, 28, 6, mNumero, 12, True, 210, 110, 0, True
    TxtMeio lyr, L, T, 172, 13.8, 28, 3, "PREVIS" & ChrW(195) & "O DE ENTREGA", 5, False, 150, 150, 150, True
    TxtMeio lyr, L, T, 172, 17, 28, 4, IIf(Len(dEntrega) > 0, dEntrega, "-"), 8, True, 60, 60, 60, True


    ' ---------- Folha de trabalho (caixa preta, rótulos a branco, valores em retângulos brancos) ----------
    ' bloco azul-escuro (como o cabecalho); rotulos a branco e valores em faixas brancas finas, texto centrado na altura
    ' 09/12 (Pedro): a caixa da direita (escala, planos, rolo, medida real) saiu: isso esta agora em cada objeto
    Retang lyr, L, T, 15, 35, 180, 34, 25, 35, 60, 25, 35, 60
    TxtMeio lyr, L, T, 17, 35.6, 176, 5, "FOLHA DE TRABALHO", 9, True, 255, 255, 255, True
    LinhaFolha lyr, L, T, 44, 46, 147, "CLIENTE", IIf(Len(cli) > 0, cli, "-"), 9, True
    LinhaFolha lyr, L, T, 52, 46, 147, "DESCRI" & ChrW(199) & ChrW(195) & "O", IIf(Len(descT) > 0, descT, "-"), 8.5, False
    LinhaFolha lyr, L, T, 60, 46, 147, "RESPONS" & ChrW(193) & "VEL", IIf(Len(mResp) > 0, mResp, "-"), 7.5, False
    ' ---------- Materiais (uma caixa por tipo) ----------
    ' m² de vinil e laminação (caixa Impressão) e de lonas/tecido/roll-ups (caixa ao lado)
    m2txt = "Vinil: " & IIf(InStr(mat, "Vinil") > 0, Format(tot, "0.00") & " m²", "-") & _
            "     Laminação: " & IIf(InStr(mat, "Laminação") > 0, Format(tot, "0.00") & " m²", "-")
    nm = ""
    If InStr(mat, "Lonas") > 0 Then nm = "Lonas"
    If InStr(mat, "Tecido") > 0 Then nm = nm & IIf(Len(nm) > 0, " + ", "") & "Tecido"
    If InStr(mat, "Roll-ups") > 0 Then nm = nm & IIf(Len(nm) > 0, " + ", "") & "Roll-ups"
    If Len(nm) > 0 Then nm = nm & ": " & Format(tot, "0.00") & " m²" Else nm = "-"

    Caixa lyr, L, T, 15, 73, 120, 46, 0, 114, 188, "IMPRESSÃO  (vinil e laminação)"
    Opcao lyr, L, T, 17, 80.8, Sel(mat, "Vinil monomérico"), "Monomérico", 0, 114, 188
    Opcao lyr, L, T, 17, 85.4, Sel(mat, "Vinil polimérico"), "Polimérico", 0, 114, 188
    Opcao lyr, L, T, 17, 90, Sel(mat, "Vinil cast"), "Cast", 0, 114, 188
    Opcao lyr, L, T, 17, 94.6, Sel(mat, "Vinil fosco"), "Fosco", 0, 114, 188
    Opcao lyr, L, T, 17, 99.2, InStr(mat, "Vinil transparente") > 0, "Transparente", 0, 114, 188
    Opcao lyr, L, T, 23, 103.8, InStr(mat, "(espelhado)") > 0, "Espelhado", 0, 114, 188
    TxtC lyr, L, T, 78, 80.8, 55, 4, "LAMINAÇÃO", 8.5, True, 0, 70, 130
    Opcao lyr, L, T, 78, 85.4, Sel(mat, "Laminação brilho"), "Brilho", 0, 114, 188
    Opcao lyr, L, T, 78, 90, Sel(mat, "Laminação mate"), "Mate", 0, 114, 188
    Retang lyr, L, T, 17, 111, 116, 6, 232, 240, 250, 0, 114, 188
    TxtC lyr, L, T, 19, 111.3, 112, 5, m2txt, 8.5, True, 0, 70, 130
    Caixa lyr, L, T, 139, 73, 56, 46, 0, 150, 136, "LONAS / TECIDO / ROLL-UPS"
    Opcao lyr, L, T, 141, 80.8, Sel(mat, "Lonas"), "Lonas", 0, 150, 136, 9
    Opcao lyr, L, T, 148, 86.2, Sel(mat, "Lonas vulcanizada"), "Vulcanizada", 0, 150, 136, 8
    Opcao lyr, L, T, 148, 91.2, Sel(mat, "Lonas com ilhós"), "Com ilhós", 0, 150, 136, 8
    Opcao lyr, L, T, 141, 96.5, Sel(mat, "Tecido"), "Tecido", 0, 150, 136, 9
    Opcao lyr, L, T, 141, 103.5, Sel(mat, "Roll-ups"), "Roll-ups", 0, 150, 136, 9
    Retang lyr, L, T, 141, 111, 52, 6, 230, 245, 242, 0, 150, 136
    TxtC lyr, L, T, 142, 111.3, 50, 5, nm, 7.5, True, 0, 100, 90

    ' ---------- Impressão ----------
    ' metade esquerda: o rolo (com a largura no titulo); metade direita: as placas
    Caixa lyr, L, T, 15, 123, 88, 28, 60, 60, 60, "ROLO  " & Format(rolo1, "0.00") & " m"
    ' 09/12 (Pedro): uma linha por objeto (rolo x comprimento x planos), depois o total e o aproveitamento
    Dim totR As Double, nLin As Long, fsR As Double
    c = LinhasRoloFicha(totR)
    If Len(c) = 0 Then c = Replace(Trim(rolTxt), vbCr & vbCr, vbCr)
    c = c & vbCr & "Total: " & Format(totR, "0.00") & " m" & ChrW(178) & "   " & ChrW(183) & "   " & ChrW(193) & "rea dos objetos: " & Format(areaP, "0.00") & " m" & ChrW(178) & "   " & ChrW(183) & "   Aproveitamento: " & Format(mApr, "0") & " %"
    nLin = UBound(Split(c, vbCr)) + 1
    fsR = 6.5: If nLin > 6 Then fsR = 6.5 * 6 / nLin
    TxtC lyr, L, T, 17, 130.5, 84, 20, c, fsR, False, 30, 30, 30
    Caixa lyr, L, T, 107, 123, 88, 28, 60, 60, 60, "PLACAS"
    TxtC lyr, L, T, 109, 131, 84, 19, TextoPlacas(), 7.5, False, 30, 30, 30

    ' ---------- Peças (medida real, material e placa) ----------
    Caixa lyr, L, T, 15, 155, 118, 119, 60, 60, 60, "OBJETOS  (medida real, sem bleed)"
    ' as pecas ocupam a janela toda: 1 peca = janela inteira; 2 = uma por cima da outra; 3-4 = 2x2; 5-6 = 2x3
    Set mPcShp = DesenharPecasFicha(lyr, L, T, n, False)

    ' ---------- Preview do rolo ----------
    ' 09/12 (Pedro): a caixa das AREAS saiu (as areas estao no EasyPrint); o PREVIEW fica com a altura toda
    Caixa lyr, L, T, 138, 155, 57, 119, 25, 35, 60, "PREVIEW"
    PreviewFicha lyr, L, T
    mSpecPdf = ""
    ' ---------- Observações ----------
    Caixa lyr, L, T, 15, 278, 180, 16, 90, 100, 120, "OBSERVAÇÕES"
    TxtC lyr, L, T, 17, 285, 176, 8.5, obs, 8, False, 30, 30, 30
    mArredondar = False
    orig.EndCommandGroup
    aberto = False

    n = orig.Pages.Count
    With orig.PDFSettings
        .PublishRange = pdfPageRange
        .PageRange = CStr(n)
    End With
    QualidadeFicha
    PubPDF orig, ficheiro
    CamposPdf ficheiro
    EnviarParaEasyPrint orig, mat, obs, ficheiro, areaP, rolo1, compTot
    If mEditar Or Len(mEditNum) > 0 Then mEditOk = True
    If mImprimir Then ImprimirFolha orig, n, ficheiro
    ' trabalho de CNC / Laser: a mesma ficha (mesmo numero) vai para a pasta CNC LASER, com "CNC LASER" em vez de "MUTOH"
    FichaCncLaser orig, lyr, L, T, n, hdBox, hdTx, hdX, hdW, hdArr
    orig.Undo
    orig.Unit = und
    mPecasTxt = ""
    FolhaDeObra = vbCrLf & vbCrLf & "Servi" & ChrW(231) & "o: " & ficheiro & mMsgImp
    Exit Function
Erro:
    msg = Err.Description
    On Error Resume Next
    If aberto Then
        orig.EndCommandGroup
        orig.Undo
    End If
    orig.Unit = und
    mPecasTxt = ""
    mArredondar = False
    FolhaDeObra = vbCrLf & vbCrLf & "Não consegui criar a folha de obra: " & msg
End Function

' ================= EasyPrint: envia a ficha (base de dados na rede) =================
' O endereco do servidor vem da 1.a linha de easyprint.txt (na pasta Claude Point Pear), ex.: http://192.168.1.10:3000
' Sem o ficheiro usa http://localhost:3000. Se o servidor estiver desligado nao acontece nada (o PDF fica gravado na mesma).
Private Function EpResponde(ByVal u As String) As Boolean
    Dim h As Object
    On Error GoTo Nao
    Set h = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    h.setTimeouts 800, 800, 1500, 2500
    h.Open "GET", u & "/api/info", False
    h.send
    EpResponde = (h.Status = 200)
    Exit Function
Nao:
    EpResponde = EpRespondeCurl(u)
End Function

' Plano B do EpResponde: o mesmo pedido por curl.exe (o Corel pode estar bloqueado na firewall de proposito)
Private Function EpRespondeCurl(ByVal u As String) As Boolean
    If CurlRun("""" & u & "/api/info""", Environ("TEMP") & "\ep_curl_info.txt") Then
        LogServico "EpResponde " & u & ": ligou por curl (o Corel esta bloqueado)"
        EpRespondeCurl = True
    End If
End Function

' Endereco do servidor EasyPrint: 1) easyprint.txt (linha 1 = endereco, linha 2 = PIN); 2) tenta localhost, o IP e o nome do PC do servidor
Private Function UrlEasyPrint() As String
    Dim p As String, s As String, ff As Integer, c As Variant, ok As Boolean
    On Error Resume Next
    If Len(mUrlEP) > 0 Then UrlEasyPrint = mUrlEP: Exit Function
    s = ""
    p = PB() & "\easyprint.txt"
    If Len(Dir(p)) > 0 Then
        ff = FreeFile
        Open p For Input As #ff
        Line Input #ff, s
        If Not EOF(ff) Then Line Input #ff, mPinEP
        Close #ff
        mPinEP = Trim$(mPinEP)
        s = Trim$(s)
        If Right$(s, 1) = "/" Then s = Left$(s, Len(s) - 1)
    End If
    If Len(s) > 0 Then
        If EpResponde(s) Then mUrlEP = s: UrlEasyPrint = s: Exit Function
    End If
    ' o servidor verdadeiro (PRODUCAO, SERVIDOR_EP) primeiro; GRAPHICPRODUCER serve de ponte para o HP em casa; o localhost so serve no proprio GRAPHICPRODUCER e nunca fica guardado (um PC com um EasyPrint de exemplo nao o apanha por engano)
    For Each c In Array(SERVIDOR_EP, SERVIDOR_TS, "http://192.168.1.5:3000", "http://GRAPHICPRODUCER:3000", "http://localhost:3000")
        If EpResponde(CStr(c)) Then
            UrlEasyPrint = CStr(c)
            If InStr(1, CStr(c), "localhost", vbTextCompare) = 0 Then mUrlEP = CStr(c)
            Exit Function
        End If
    Next c
    UrlEasyPrint = IIf(Len(s) > 0, s, "http://localhost:3000")
End Function

Private Function KvV(ByVal s As String) As String
    s = Replace(s, "\", "\\")
    s = Replace(s, vbCrLf, "\n")
    s = Replace(s, vbCr, "\n")
    s = Replace(s, vbLf, "\n")
    KvV = s
End Function

Private Function KvN(ByVal v As Double) As String
    KvN = Replace(Format(v, "0.###"), ",", ".")
    If Right$(KvN, 1) = "." Then KvN = Left$(KvN, Len(KvN) - 1)
End Function

Private Sub EnviarParaEasyPrint(ByVal orig As Document, ByVal mat As String, ByVal obs As String, ByVal pdf As String, _
                                ByVal areaP As Double, ByVal rolo1 As Double, ByVal compTot As Double)
    Dim kv As String, i As Long, n As Long, x As Double, y As Double, w As Double, h As Double
    Dim num As String, d As String, p As String, pr As String, o As String, http As Object, st As Object, bin As Variant, ok As String
    On Error Resume Next
    num = CStr(CLng(Val(mNumero)))
    If num = "0" Or Len(num) = 0 Then Exit Sub
    If mNumNovo And Not (mEditar Or Len(mEditNum) > 0) Then
        ' a ficha e criada agora (fim do servico). Se entretanto outro PC usou este numero, nao se estraga a ficha dele:
        ' reserva um numero novo para a ficha e avisa (os ficheiros ja gravados ficam com o numero antigo).
        If FichaExiste(CLng(num)) Then
            ok = CStr(Val(HttpPostTxt(UrlEasyPrint() & "/api/numero/reservar", "cliente=" & KvV(mCli) & vbLf & "descricao=" & KvV(mDescT) & vbLf & "pc=" & Environ("COMPUTERNAME") & vbLf)))
            LogServico "numero " & num & " ja usado por outro PC: ficha criada com o numero " & ok
            If Val(ok) > 0 Then
                mMsgImp = mMsgImp & vbCrLf & "ATEN" & ChrW(199) & ChrW(195) & "O: o n" & ChrW(250) & "mero " & Format(Val(num), "0000") & " foi usado noutro PC entretanto. A ficha ficou com o n" & ChrW(250) & "mero " & Format(Val(ok), "0000") & " (os ficheiros t" & ChrW(234) & "m o " & Format(Val(num), "0000") & ")."
                num = CStr(CLng(Val(ok)))
            End If
            ok = ""
        End If
        mNumNovo = False
        LogServico "ficha " & num & " criada no fim do servico"
    End If
    kv = "numero=" & num & vbLf & "area=PRINT" & vbLf      ' area do menu (o servidor guarda-a se tiver o campo "area")
    kv = kv & "cliente=" & KvV(mCli) & vbLf & "descricao=" & KvV(mDescT) & vbLf & "responsavel=" & KvV(mResp) & vbLf
    d = ""
    d = Format(CDate(mDEntrega), "yyyy-mm-dd")
    If Len(d) > 0 Then kv = kv & "prazo=" & d & vbLf
    If InStr(mDEntrega, " ") > 0 Then kv = kv & "horaEntrega=" & Trim$(Mid$(mDEntrega, InStr(mDEntrega, " ") + 1)) & vbLf   ' 04/12: hora de entrega (alerta no Painel)
    If InStr(mat, "Vinil monom") > 0 Then kv = kv & "vinil=Monom" & ChrW(233) & "rico" & vbLf
    If InStr(mat, "Vinil polim") > 0 Then kv = kv & "vinil=Polim" & ChrW(233) & "rico" & vbLf
    If InStr(mat, "Vinil cast") > 0 Then kv = kv & "vinil=Cast" & vbLf
    If InStr(mat, "Vinil fosco") > 0 Then kv = kv & "vinil=Fosco" & vbLf
    If InStr(mat, "Vinil transparente") > 0 Then kv = kv & "vinil=Transparente" & vbLf
    If InStr(mat, "Vinil microperfurado") > 0 Then kv = kv & "vinil=Microperfurado" & vbLf
    If InStr(mat, "(espelhado)") > 0 Then kv = kv & "vinil_espelhado=Sim" & vbLf
    If InStr(mat, "Lonas") > 0 Then kv = kv & "lonas=Sim" & vbLf
    If InStr(mat, "Lonas vulcanizada") > 0 Then kv = kv & "lonas_vulc=Sim" & vbLf
    If InStr(mat, "Lonas com ilh") > 0 Then kv = kv & "lonas_ilhos=Sim" & vbLf
    If InStr(mat, "Tecido") > 0 Then kv = kv & "tecido=Sim" & vbLf
    If InStr(mat, "Roll-ups") > 0 Then kv = kv & "rollup=Sim" & vbLf
    If InStr(mat, "Lamina" & ChrW(231) & ChrW(227) & "o brilho") > 0 Then kv = kv & "laminacao=Brilho" & vbLf
    If InStr(mat, "Lamina" & ChrW(231) & ChrW(227) & "o mate") > 0 Then kv = kv & "laminacao=Mate" & vbLf
    kv = kv & "observacoes=" & KvV(obs) & vbLf
    kv = kv & "planos=" & PlanosAImprimir() & vbLf
    If rolo1 > 0 Then kv = kv & "rolo_m=" & KvN(rolo1) & vbLf
    If compTot > 0 Then kv = kv & "comprimento_m=" & KvN(compTot) & vbLf
    If areaP > 0 Then kv = kv & "area_m2=" & KvN(areaP) & vbLf
    If mApr > 0 Then kv = kv & "aproveitamento=" & KvN(mApr) & vbLf
    kv = kv & "ficheiro_pdf=" & KvV(pdf) & vbLf
    If Len(mCorelNovo) > 0 Then
        kv = kv & "ficheiro_corel=" & KvV(mCorelNovo) & vbLf
    Else
        kv = kv & "ficheiro_corel=" & KvV(orig.FullFileName) & vbLf
    End If
    If Not mOrig Is Nothing Then n = mOrig.Count
    For i = 1 To n
        mOrig(i).GetBoundingBox x, y, w, h, False
        o = "obj" & i & "."
        kv = kv & o & "largura_mm=" & KvN(w) & vbLf & o & "altura_mm=" & KvN(h) & vbLf & o & "quantidade=" & QtdDe(i) & vbLf
        If Abs(mLista(i) - SANGRIA_NORMAL) < 0.01 Then
            kv = kv & o & "bleed=Normal (3 mm)" & vbLf
        ElseIf Abs(mLista(i) - SANGRIA_DOBRAR) < 0.01 Then
            kv = kv & o & "bleed=Dobrar para dentro (25 mm)" & vbLf
        Else
            kv = kv & o & "bleed=Personalizado" & vbLf & o & "bleed_mm=" & KvN(mLista(i)) & vbLf
        End If
        If CantoDe(i) Then kv = kv & o & "bleed_canto=Esquerda e baixo" & vbLf
        If mSemM(i) Then kv = kv & o & "sem_miras=Sim" & vbLf
        kv = kv & o & "afast_x=" & KvN(AfastX()) & vbLf & o & "afast_y=" & KvN(AfastY()) & vbLf
        p = mPlacas(i)
        If Len(p) > 0 Then
            pr = p
            If Left$(p, 8) = "Alveolar" Then pr = "Alveolar": kv = kv & o & "placa_mm=" & Val(Mid$(p, 9)) & vbLf
            If Left$(p, 3) = "ACR" Then pr = "Acr" & ChrW(237) & "lico": kv = kv & o & "placa_mm=" & Val(Mid$(p, 8)) & vbLf
            If Left$(p, 7) = "MADEIRA" Then pr = "Madeira": kv = kv & o & "placa_mm=" & Val(Mid$(p, 8)) & vbLf
            kv = kv & o & "placa=" & pr & vbLf
            If Len(mCores(i)) > 0 Then kv = kv & o & "cor_placa=" & KvV(mCores(i)) & vbLf
        End If
        If TemCorte(i) Then
            If CorteDe(i) = "C" Then kv = kv & o & "corte=Contorno" & vbLf Else kv = kv & o & "corte=Ret" & ChrW(226) & "ngulo" & vbLf
            If Entra(i, "LASER") Then
                kv = kv & o & "maquina=Laser" & vbLf
            ElseIf Entra(i, "PLOT") Then
                kv = kv & o & "maquina=Cut" & vbLf
            ElseIf Entra(i, "GRAPH") Then
                kv = kv & o & "maquina=GraphTech" & vbLf
            Else
                kv = kv & o & "maquina=CNC" & vbLf
            End If
        End If
        If mCortes(i) = "C" Then kv = kv & o & "lead=" & KvN(mLeads(i)) & vbLf
        If mContP(i) Then kv = kv & o & "contorno_plano=Sim" & vbLf & o & "dist_contorno=" & KvN(mContD(i)) & vbLf
        If Len(mDescs(i)) > 0 Then kv = kv & o & "desc_obj=" & KvV(mDescs(i)) & vbLf
        If Len(VinDe(i)) > 0 Then kv = kv & o & "vinil=" & KvV(VinDe(i)) & vbLf
        If Len(LamDe(i)) > 0 Then kv = kv & o & "laminacao=" & KvV(LamDe(i)) & vbLf
    Next i
    ' UTF-8 sem BOM
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.WriteText kv
    st.Position = 0: st.Type = 1: st.Position = 3
    bin = st.Read
    st.Close
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    http.setTimeouts 1500, 1500, 4000, 6000
    http.Open "POST", UrlEasyPrint() & "/api/fichas/" & num & "/kv", False
    http.setRequestHeader "Content-Type", "text/plain; charset=utf-8"
    http.setRequestHeader "X-Utilizador", mResp
    If Len(mPinEP) > 0 Then http.setRequestHeader "X-Pin", mPinEP
    http.send bin
    If Err.Number <> 0 Then     ' o Corel nao chegou ao servidor (firewall?): envia por curl.exe
        Err.Clear
        If CurlPostOk(UrlEasyPrint() & "/api/fichas/" & num & "/kv", bin) Then
            mMsgImp = mMsgImp & vbCrLf & "EasyPrint: ficha " & num & " enviada para a base de dados (via curl)"
            EnviarPreviews orig, num
        Else
            mMsgImp = mMsgImp & vbCrLf & "EasyPrint: n" & ChrW(227) & "o consegui enviar a ficha (servidor desligado?)"
        End If
        Exit Sub
    End If
    If Err.Number <> 0 Or http.Status >= 300 Then
        mMsgImp = mMsgImp & vbCrLf & "EasyPrint: n" & ChrW(227) & "o consegui enviar a ficha (servidor desligado?)"
    Else
        mMsgImp = mMsgImp & vbCrLf & "EasyPrint: ficha " & num & " enviada para a base de dados"
        EnviarPreviews orig, num
    End If
End Sub

' Envia para a ficha da EasyPrint as imagens de pre-visualizacao: conjunto, cada objeto (a cores), print (rolos) e corte
Private Sub PostPreview(ByVal ficheiro As String, ByVal nome As String, ByVal num As String, ByVal limpar As Boolean)
    Dim st As Object, http As Object
    On Error Resume Next
    If Len(Dir(ficheiro)) = 0 Then Exit Sub
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1: st.Open: st.LoadFromFile ficheiro
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    http.setTimeouts 1500, 1500, 5000, 30000
    Dim url As String, ok As Boolean
    url = UrlEasyPrint() & "/api/anexo?ficha=" & num & "&tipo=Preview&nome=" & Replace(nome, " ", "%20") & IIf(limpar, "&limpar=1", "")
    http.Open "POST", url, False
    http.setRequestHeader "Content-Type", "application/octet-stream"
    http.setRequestHeader "X-Utilizador", "Corel"
    If Len(mPinEP) > 0 Then http.setRequestHeader "X-Pin", mPinEP
    Err.Clear
    http.send st.Read
    ok = (Err.Number = 0)
    If ok Then ok = (http.Status < 300)
    st.Close
    ' 05/12 (Pedro: sem preview no EDITAR nem no Painel): com a firewall do Corel ligada o envio falhava sempre em
    ' silencio e nenhuma imagem chegava ao servidor. Agora, como a ficha, vai pelo curl.exe.
    If Not ok Then
        Err.Clear
        ok = CurlRun("-X POST " & CurlHdr() & " -H ""Content-Type: application/octet-stream"" --data-binary ""@" & ficheiro & """ """ & url & """", Environ("TEMP") & "\ep_curl_anexo.txt")
    End If
    LogServico "preview enviado para a ficha " & num & ": " & nome & IIf(ok, " (ok)", " (FALHOU)")
    Kill ficheiro
End Sub

Private Sub EnviarPreviews(ByVal orig As Document, ByVal num As String)
    Dim sr As ShapeRange, p As String, i As Long, n As Long, pg As Page, nom As String, kP As Long, kC As Long, primeiro As Boolean, und As cdrUnit
    On Error Resume Next
    primeiro = True
    p = Environ("TEMP") & "\ep_prev.jpg"
    ' 05/12 (Pedro: fichas 0280/0281 sem preview no EDITAR): as exportacoes abaixo nao davam nenhuma imagem. Primeiro
    ' envia SEMPRE a imagem que a janela SERVICOS ja mostrou (todos os planos), feita durante o servico.
    Dim pj As String, ex As String, tMax As Date, pc As String
    LogServico "previews da ficha " & num & ": a enviar"
    ' 06/12 (Pedro: a ficha 0297 ficou com o desenho de um teste antigo): antes ia buscar a imagem mais recente do TEMP
    ' (ate 2 h), que podia ser de OUTRO trabalho. Agora so a copia feita na janela SERVICOS deste trabalho.
    pj = mPrevFicha: mPrevFicha = ""
    If Len(pj) > 0 Then If Len(Dir(pj)) = 0 Then pj = ""
    If Len(pj) > 0 Then
        pc = Environ("TEMP") & "\ep_prev_ficha.jpg"
        Err.Clear: FileCopy pj, pc
        If Err.Number = 0 Then PostPreview pc, "Ficha.jpg", num, True: primeiro = False
        Err.Clear: Kill pj: Err.Clear
    Else
        LogServico "previews da ficha " & num & ": nao ha imagem da janela SERVICOS deste trabalho (nao envio nenhuma antiga)"
    End If
    ' conjunto: todos os objetos originais
    If Not mOrig Is Nothing Then
        Set sr = New ShapeRange
        For i = 1 To mOrig.Count
            sr.Add mOrig(i)
        Next i
        If mOrig.Count > 1 Then
            If ExportarSel(sr, p, 700) <> "" Then PostPreview p, "Conjunto.jpg", num, primeiro: primeiro = False
        End If
        ' cada objeto em separado, uma unidade (a cores)
        If mOrig.Count > 0 Then
            For i = 1 To mOrig.Count
                Set sr = New ShapeRange
                sr.Add mOrig(i)
                If ExportarSel(sr, p, 500) <> "" Then PostPreview p, "Objeto " & i & ".jpg", num, primeiro: primeiro = False
            Next i
        End If
    End If
    ' paginas de print (rolos) e de corte, sem a folha de servico (ultima pagina)
    n = orig.Pages.Count
    For i = 2 To n - 1
        Set pg = orig.Pages(i)
        nom = LCase$(pg.Name)
        pg.Activate
        Set sr = ConteudoPagina(pg)
        If Not sr Is Nothing Then
            If sr.Count > 0 Then
                If InStr(nom, "corte") > 0 Then
                    kC = kC + 1
                    If ExportarSel(sr, p, 700) <> "" Then PostPreview p, "Corte " & kC & ".jpg", num, primeiro: primeiro = False
                ElseIf InStr(nom, "rolo") > 0 Then
                    kP = kP + 1
                    If ExportarSel(sr, p, 700) <> "" Then PostPreview p, "Print " & kP & ".jpg", num, primeiro: primeiro = False
                End If
            End If
        End If
    Next i
    orig.Pages(n).Activate
End Sub

' ================= Plano B por curl.exe (fora do Corel) =================
' O Corel pode estar bloqueado na firewall de proposito (em todos os PCs). O curl.exe do Windows e outro programa,
' por isso chega ao servidor EasyPrint. Cada funcao tem o seu proprio tratamento de erros: nunca rebenta quem chama.
Private Function CurlRun(ByVal args As String, ByVal saida As String) As Boolean
    Dim sh As Object, cmd As String
    On Error Resume Next
    Kill saida
    Kill saida & ".err"
    On Error GoTo Nao
    cmd = "cmd /c curl.exe -s -S -f --connect-timeout 3 -m 25 " & args & " -o """ & saida & """ 2>""" & saida & ".err"""
    Set sh = CreateObject("WScript.Shell")
    sh.Run cmd, 0, True
    CurlRun = (Len(Dir(saida)) > 0)
    If Not CurlRun Then LogServico "curl falhou: " & args
    Exit Function
Nao:
    LogServico "curl erro " & Err.Number & " " & Err.Description
    CurlRun = False
End Function

Private Function CurlHdr() As String
    CurlHdr = "-H ""X-Utilizador: " & IIf(Len(mResp) > 0, mResp, Environ("USERNAME")) & """"
    If Len(mPinEP) > 0 Then CurlHdr = CurlHdr & " -H ""X-Pin: " & mPinEP & """"
End Function

Private Function LerUtf8(ByVal ficheiro As String) As String
    Dim st As Object
    On Error GoTo Fim
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1: st.Open: st.LoadFromFile ficheiro: st.Position = 0
    st.Type = 2: st.Charset = "utf-8"
    LerUtf8 = st.ReadText
    st.Close
Fim:
End Function

Private Function CurlGetTxt(ByVal url As String) As String
    Dim o As String
    On Error Resume Next
    o = Environ("TEMP") & "\ep_curl_get.txt"
    If CurlRun(CurlHdr() & " """ & url & """", o) Then CurlGetTxt = LerUtf8(o)
End Function

' POST de um corpo binario (texto UTF-8 ja convertido): devolve True se o servidor respondeu 2xx; resp = resposta
Private Function CurlPostOk(ByVal url As String, ByVal bin As Variant, Optional ByRef resp As String) As Boolean
    Dim o As String, arq As String
    On Error GoTo Fim
    arq = Environ("TEMP") & "\ep_curl_body.txt"
    o = Environ("TEMP") & "\ep_curl_post.txt"
    If Not GravaBin(arq, bin) Then Exit Function
    If CurlRun("-X POST " & CurlHdr() & " -H ""Content-Type: text/plain; charset=utf-8"" --data-binary ""@" & arq & """ """ & url & """", o) Then
        resp = LerUtf8(o): CurlPostOk = True
    End If
Fim:
End Function

Private Function CurlPostBin(ByVal url As String, ByVal bin As Variant) As String
    Dim r As String
    On Error Resume Next
    If CurlPostOk(url, bin, r) Then CurlPostBin = r
End Function

Private Function GravaBin(ByVal arq As String, ByVal bin As Variant) As Boolean
    Dim st As Object
    On Error GoTo Fim
    If IsEmpty(bin) Then Exit Function
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1: st.Open: st.Write bin: st.SaveToFile arq, 2: st.Close
    GravaBin = True
Fim:
End Function
' ================= EDITAR FICHA ANTIGA (a partir da base de dados do EasyPrint) =================
Private Function HttpGetTxt(ByVal url As String) As String
    Dim http As Object, st As Object
    On Error GoTo Fim
    UrlEasyPrint
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    http.setTimeouts 1500, 1500, 4000, 8000
    http.Open "GET", url, False
    If Len(mPinEP) > 0 Then http.setRequestHeader "X-Pin", mPinEP
    http.send
    If http.Status <> 200 Then Exit Function
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1: st.Open: st.Write http.responseBody: st.Position = 0
    st.Type = 2: st.Charset = "utf-8"
    HttpGetTxt = st.ReadText
    st.Close
    Exit Function
Fim:
    LogServico "HttpGetTxt " & url & ": erro " & Err.Number & " - a tentar curl"
    HttpGetTxt = CurlGetTxt(url)
End Function

' Previews (anexos tipo Preview) de uma ficha no servidor EasyPrint: lista Array(id, nome) e descarga de uma imagem para a pasta temporaria
Public Function ListaPreviews(ByVal num As String) As Collection
    Dim c As Collection, txt As String, re As Object, ms As Object, m As Object, b As String, id As String, nm As String
    Set c = New Collection
    On Error Resume Next
    txt = HttpGetTxt(UrlEasyPrint() & "/api/ficheiros?ficha=" & num)
    ' cada anexo e um {...}: fica o que tiver tipo Preview, seja qual for a ordem dos campos (01/12 17:45)
    Set re = CreateObject("VBScript.RegExp")
    re.Global = True
    re.Pattern = "\{[^{}]*\}"
    Set ms = re.Execute(txt)
    For Each m In ms
        b = m.Value
        If ValJson(b, "tipo") = "Preview" Then
            id = ValJson(b, "id"): nm = ValJson(b, "nome")
            If Len(id) > 0 Then c.Add Array(id, nm)
        End If
    Next m
    If c.Count = 0 Then LogServico "previews da ficha " & num & ": nenhum (" & Len(txt) & " caracteres do servidor)"
    Set ListaPreviews = c
End Function

Public Function BaixarPreview(ByVal num As String, ByVal id As String) As String
    Dim http As Object, st As Object, p As String
    On Error GoTo Fim
    p = Environ("TEMP") & "\ep_pv_" & num & "_" & id & ".jpg"
    If Len(Dir(p)) > 0 Then
        If FileLen(p) > 0 Then BaixarPreview = p: Exit Function
    End If
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    http.setTimeouts 1500, 1500, 4000, 15000
    http.Open "GET", UrlEasyPrint() & "/api/anexo?ficha=" & num & "&id=" & id, False
    If Len(mPinEP) > 0 Then http.setRequestHeader "X-Pin", mPinEP
    http.send
    If http.Status <> 200 Then Exit Function
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1: st.Open: st.Write http.responseBody
    st.SaveToFile p, 2
    st.Close
    BaixarPreview = p
    Exit Function
Fim:
    ' o Corel esta bloqueado na firewall (de proposito): descarrega a imagem pelo curl.exe, como o resto do EasyPrint
    On Error Resume Next
    If CurlRun(CurlHdr() & " """ & UrlEasyPrint() & "/api/anexo?ficha=" & num & "&id=" & id & """", p) Then
        If FileLen(p) > 0 Then BaixarPreview = p Else Kill p
    End If
End Function

' valor de um campo de texto num objeto JSON simples: "chave":"valor" (com ou sem espacos)
Private Function ValJson(ByVal b As String, ByVal chave As String) As String
    Dim re As Object, ms As Object
    On Error Resume Next
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = """" & chave & """\s*:\s*""((?:[^""\\]|\\.)*)"""
    Set ms = re.Execute(b)
    If ms.Count > 0 Then ValJson = ms(0).SubMatches(0)
End Function

Private Function KvU(ByVal s As String) As String
    Dim i As Long, r As String, c As String
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If c = "\" And i < Len(s) Then
            i = i + 1: c = Mid$(s, i, 1)
            If c = "n" Then r = r & vbLf Else r = r & c
        Else
            r = r & c
        End If
    Next i
    KvU = r
End Function

Private Function KvParse(ByVal kv As String) As Object
    Dim d As Object, ln As Variant, i As Long
    Set d = CreateObject("Scripting.Dictionary")
    For Each ln In Split(Replace(kv, vbCr, ""), vbLf)
        i = InStr(ln, "=")
        If i > 1 Then d(Trim$(Left$(ln, i - 1))) = KvU(Mid$(ln, i + 1))
    Next ln
    Set KvParse = d
End Function

Private Function DV(ByVal d As Object, ByVal k As String) As String
    If d.Exists(k) Then DV = d(k)
End Function

' Depois de editar uma ficha: apaga os PDF antigos dessa ficha que NAO foram refeitos agora (nome diferente ou paginas a menos),
' para que as alteracoes substituam as antigas. Os refeitos (mesmo nome) ja foram substituidos pelo Corel.
Private Sub LimparPdfsAntigos(ByVal pdfAnt As String, ByVal tIni As Date)
    Dim fso As Object, pasta As String, base As String, f As Object, pre As String
    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FileExists(pdfAnt) Then Exit Sub
    pasta = fso.GetParentFolderName(pdfAnt)
    base = fso.GetFileName(pdfAnt)
    If UCase$(Right$(base, 12)) <> "_SERVICO.PDF" Then Exit Sub
    pre = LCase$(Left$(base, Len(base) - 12))
    For Each f In fso.GetFolder(pasta).Files
        If LCase$(Right$(f.Name, 4)) = ".pdf" Then
            If Left$(LCase$(f.Name), Len(pre) + 1) = pre & "_" Then
                If f.DateLastModified < tIni Then f.Delete True
            End If
        End If
    Next f
End Sub

' Tabela para escolher a ficha (frmObra em modo "fichas"). Devolve o numero, "" se cancelou, "#ERRO#" se a janela falhou.
Private Function EscolherFichaTabela(ByVal lista As String) As String
    Dim f As frmObra
    On Error GoTo Falha
    ConcluidoModo = False
    FichasModo = True: FichasTxt = lista
    Set f = New frmObra
    f.Show
    EscolherFichaTabela = f.Escolha
    Unload f
    FichasModo = False: FichasTxt = ""
    Exit Function
Falha:
    LogServico "tabela de fichas falhou: " & Err.Description
    On Error Resume Next
    Unload f
    FichasModo = False: FichasTxt = ""
    EscolherFichaTabela = "#ERRO#"
End Function

Public Sub EditarFichaAntiga()
    Dim lista As String, ln As Variant, p() As String, txt As String, k As Long, sel As String, num As String
    Dim kv As String, d As Object, corel As String, ed As String, doc As Document
    Dim alvos As Collection, s As Shape, n As Long, nk As Long, i As Long, o As String, b As String, pl As String, mm As String, m As String, v As String
    Dim tIni As Date, retomar As Boolean, lstR As Collection, usdR() As Boolean, achR As Boolean, nAchR As Long, jr As Long, wR As Double, hR As Double, wsR As Double, hsR As Double, srS As ShapeRange
    On Error GoTo Erro
    If Not mPendD Is Nothing Then
        If Application.Documents.Count > 0 Then
            If ActiveDocument.Name = mPendDoc Then
                If EditorLayout.EasyMsg("Continuar a edi" & ChrW(231) & ChrW(227) & "o da ficha " & mPendNum & "?" & vbCrLf & vbCrLf & "Sim = abrir as janelas com as suas altera" & ChrW(231) & ChrW(245) & "es ao desenho" & vbCrLf & "N" & ChrW(227) & "o = escolher outra ficha", vbYesNo + vbQuestion, TITULO) = vbYes Then retomar = True
            End If
        End If
        If Not retomar Then Set mPendD = Nothing
    End If
    If retomar Then
        Set d = mPendD: num = mPendNum: mPdfAnt = mPendPdf: mEditOk = False: tIni = Now
        ActiveDocument.Unit = cdrMillimeter
        nk = 0
        Do While d.Exists("obj" & (nk + 1) & ".largura_mm")
            nk = nk + 1
        Loop
        Set lstR = New Collection
        For Each s In ActiveDocument.ActivePage.Shapes
            lstR.Add s
        Next s
        Set alvos = New Collection
        If nk > 0 And lstR.Count > 0 Then
            ReDim usdR(1 To lstR.Count)
            For i = 1 To nk
                wR = Val(DV(d, "obj" & i & ".largura_mm")): hR = Val(DV(d, "obj" & i & ".altura_mm")): achR = False
                For jr = 1 To lstR.Count
                    If Not usdR(jr) Then
                        wsR = lstR(jr).SizeWidth: hsR = lstR(jr).SizeHeight
                        If (Abs(wsR - wR) < 1.5 And Abs(hsR - hR) < 1.5) Or (Abs(wsR - hR) < 1.5 And Abs(hsR - wR) < 1.5) Then usdR(jr) = True: achR = True: nAchR = nAchR + 1: alvos.Add lstR(jr): Exit For
                    End If
                Next jr
                If Not achR Then Exit For
            Next i
        End If
        If nAchR <> nk Or nk = 0 Then
            Set alvos = New Collection
            For Each s In lstR
                alvos.Add s
            Next s
        End If
        n = alvos.Count
        GoTo PosAlvos
    End If
    lista = HttpGetTxt(UrlEasyPrint() & "/api/fichas.txt")
    LogServico "EDITAR: servidor " & UrlEasyPrint() & " (" & Len(lista) & " caracteres)"
    If Len(lista) = 0 Then EditorLayout.EasyMsg "N" & ChrW(227) & "o consegui ligar ao EasyPrint (servidor desligado ou endere" & ChrW(231) & "o errado)." & vbCrLf & "Endere" & ChrW(231) & "o usado: " & UrlEasyPrint(), vbExclamation, TITULO: Exit Sub
    For Each ln In Split(Replace(lista, vbCr, ""), vbLf)
        p = Split(ln, "|")
        If UBound(p) >= 4 Then
            If Len(Trim$(p(4))) > 0 Then
                k = k + 1
                If k <= 25 Then txt = txt & p(0) & "   " & p(1) & "  -  " & p(2) & vbCrLf
            End If
        End If
    Next ln
    If k = 0 Then EditorLayout.EasyMsg "Ainda n" & ChrW(227) & "o h" & ChrW(225) & " fichas com o desenho Corel ligado." & vbCrLf & "(Grave o desenho .cdr antes de carregar em Finalizar.)", vbInformation, TITULO: Exit Sub
    sel = EscolherFichaTabela(lista)
    If sel = "#ERRO#" Then sel = InputBox("Fichas com desenho Corel (mais recentes):" & vbCrLf & vbCrLf & txt & vbCrLf & "Escreva o n" & ChrW(250) & "mero da ficha a editar:", TITULO)
    num = Trim$(sel)
    If Len(num) = 0 Or Val(num) <= 0 Then Exit Sub
    num = CStr(CLng(Val(num)))
    kv = HttpGetTxt(UrlEasyPrint() & "/api/fichas/" & num & "/kv.txt")
    If Len(kv) = 0 Then EditorLayout.EasyMsg "Ficha " & num & " n" & ChrW(227) & "o encontrada no EasyPrint.", vbExclamation, TITULO: Exit Sub
    Set d = KvParse(kv)
    corel = DV(d, "ficheiro_corel")
    mPdfAnt = DV(d, "ficheiro_pdf"): mEditOk = False
    tIni = Now
    If Len(corel) = 0 Then EditorLayout.EasyMsg "Esta ficha n" & ChrW(227) & "o tem o desenho Corel ligado.", vbExclamation, TITULO: Exit Sub
    Dim tLoc As String
    If Len(Dir(corel)) = 0 Then
        tLoc = LocalizarDesenho(corel)
        If Len(tLoc) = 0 Then EditorLayout.EasyMsg "N" & ChrW(227) & "o encontro o desenho:" & vbCrLf & corel & vbCrLf & vbCrLf & "(procurei tamb" & ChrW(233) & "m no Ambiente de Trabalho e nos Documentos deste PC)", vbExclamation, TITULO: Exit Sub
        corel = tLoc
    End If
    ' --- se o ficheiro aberto esta em branco: copia para la so as pecas da ficha (nao abre o desenho todo) ---
    Dim dest As Document, src As Document, srcAberto As Boolean, dX0 As Document, lst0 As Collection, usd0() As Boolean, achou0 As Boolean, nAch0 As Long, jj As Long, w0 As Double, h0 As Double, ws0 As Double, hs0 As Double, escolh As Collection, ns As Shape, blanco As Boolean
    Set dest = Nothing
    If Application.Documents.Count > 0 Then
        If ActiveDocument.Pages.Count = 1 Then
            If ActiveDocument.Pages(1).Shapes.Count = 0 Then Set dest = ActiveDocument
        End If
    End If
    If Not dest Is Nothing Then
        nk = 0
        Do While d.Exists("obj" & (nk + 1) & ".largura_mm")
            nk = nk + 1
        Loop
        If nk > 0 Then
            For Each dX0 In Application.Documents
                If LCase$(dX0.FullFileName) = LCase$(corel) Then Set src = dX0: srcAberto = True: Exit For
            Next dX0
            If Not srcAberto Then Set src = Application.OpenDocument(corel)
            src.Unit = cdrMillimeter
            Set lst0 = New Collection
            For Each s In src.Pages(1).Shapes
                lst0.Add s
            Next s
            If lst0.Count > 0 Then
                ReDim usd0(1 To lst0.Count)
                Set escolh = New Collection
                For i = 1 To nk
                    w0 = Val(DV(d, "obj" & i & ".largura_mm")): h0 = Val(DV(d, "obj" & i & ".altura_mm")): achou0 = False
                    For jj = 1 To lst0.Count
                        If Not usd0(jj) Then
                            ws0 = lst0(jj).SizeWidth: hs0 = lst0(jj).SizeHeight
                            If (Abs(ws0 - w0) < 1.5 And Abs(hs0 - h0) < 1.5) Or (Abs(ws0 - h0) < 1.5 And Abs(hs0 - w0) < 1.5) Then
                                usd0(jj) = True: achou0 = True: nAch0 = nAch0 + 1: escolh.Add lst0(jj): Exit For
                            End If
                        End If
                    Next jj
                    If Not achou0 Then Exit For
                Next i
            End If
            If nAch0 = nk Then
                Set alvos = New Collection
                For i = 1 To escolh.Count
                    escolh(i).Copy
                    dest.Activate
                    Set ns = dest.ActiveLayer.Paste
                    alvos.Add ns
                Next i
                blanco = True
            End If
            If Not srcAberto Then src.Dirty = False: src.Close
            dest.Activate
        End If
        nk = 0
    End If
    If blanco Then
        nk = 0
        Do While d.Exists("obj" & (nk + 1) & ".largura_mm")
            nk = nk + 1
        Loop
        Set mPendD = d: mPendNum = num: mPendPdf = DV(d, "ficheiro_pdf"): mPendDoc = ActiveDocument.Name
        Set srS = New ShapeRange
        For i = 1 To alvos.Count
            srS.Add alvos(i)
        Next i
        srS.CreateSelection
        EditorLayout.EasyMsg "As pe" & ChrW(231) & "as da ficha " & num & " j" & ChrW(225) & " est" & ChrW(227) & "o no desenho." & vbCrLf & vbCrLf & "1) Fa" & ChrW(231) & "a agora as altera" & ChrW(231) & ChrW(245) & "es (cores, tamanhos, imagem...)." & vbCrLf & "2) Depois carregue em EASY " & ChrW(8594) & " EDITAR para continuar: as janelas abrem j" & ChrW(225) & " preenchidas e o n" & ChrW(250) & "mero da ficha mant" & ChrW(233) & "m-se.", vbInformation, TITULO
        Exit Sub
    End If
    ' trabalha numa copia: o desenho original nao e tocado
    ed = Left$(corel, InStrRev(corel, ".") - 1)
    ed = Environ("TEMP") & Mid$(ed, InStrRev(ed, "\"))      ' copia de trabalho na pasta temporaria: nao enche a pasta CLIENTES da rede
    If Right$(ed, 7) <> "_edicao" Then ed = ed & "_edicao"
    ed = ed & ".cdr"
    If LCase$(ed) <> LCase$(corel) Then
        Dim dX As Document
        For Each dX In Application.Documents      ' se a copia de edicao ja esta aberta, fecha-a (sem gravar)
            If LCase$(dX.FullFileName) = LCase$(ed) Then dX.Dirty = False: dX.Close: Exit For
        Next dX
        On Error Resume Next
        If Len(Dir(ed)) > 0 Then Kill ed
        Err.Clear
        FileCopy corel, ed
        If Err.Number <> 0 Then
            Err.Clear
            ed = Left$(ed, Len(ed) - 4) & Format(Now, "_hhmmss") & ".cdr"
            FileCopy corel, ed
        End If
        On Error GoTo Erro
    End If
    Set doc = Application.OpenDocument(ed)
    doc.Activate
    Do While doc.Pages.Count > 1      ' tira as paginas geradas (rolo, cortes): ficam so os objetos originais da pagina 1
        doc.Pages(doc.Pages.Count).Delete
    Loop
    doc.Pages(1).Activate
    doc.ClearSelection
    Do While d.Exists("obj" & (nk + 1) & ".largura_mm")
        nk = nk + 1
    Loop
    Set alvos = New Collection
    ' 1) escolhe as pecas do desenho cujas medidas coincidem com as guardadas na ficha (ignora capturas, setas, logos, etc.)
    Dim usado() As Boolean, achou As Boolean, wF As Double, hF As Double, wS As Double, hS As Double, nAch As Long, lst As Collection
    doc.Unit = cdrMillimeter
    Set lst = New Collection
    For Each s In doc.ActivePage.Shapes
        lst.Add s
    Next s
    If nk > 0 And lst.Count > 0 Then
        ReDim usado(1 To lst.Count)
        For i = 1 To nk
            wF = Val(DV(d, "obj" & i & ".largura_mm")): hF = Val(DV(d, "obj" & i & ".altura_mm")): achou = False
            For k = 1 To lst.Count
                If Not usado(k) Then
                    wS = lst(k).SizeWidth: hS = lst(k).SizeHeight
                    If (Abs(wS - wF) < 1.5 And Abs(hS - hF) < 1.5) Or (Abs(wS - hF) < 1.5 And Abs(hS - wF) < 1.5) Then
                        usado(k) = True: achou = True: nAch = nAch + 1: alvos.Add lst(k): Exit For
                    End If
                End If
            Next k
            If Not achou Then Exit For
        Next i
    End If
    ' 2) se nao encontrou todas, usa todos os objetos da pagina 1
    If nAch <> nk Or nk = 0 Then
        Set alvos = New Collection
        For Each s In lst
            alvos.Add s
        Next s
    End If
    n = alvos.Count
PosAlvos:
    If n = 0 Then EditorLayout.EasyMsg "N" & ChrW(227) & "o encontrei objetos na p" & ChrW(225) & "gina 1 do desenho.", vbExclamation, TITULO: Exit Sub
    If nk <> n Then EditorLayout.EasyMsg "A ficha tinha " & nk & " pe" & ChrW(231) & "a(s), mas n" & ChrW(227) & "o consegui identific" & ChrW(225) & "-las pelas medidas no desenho." & vbCrLf & "Vou abrir os " & n & " objetos da p" & ChrW(225) & "gina 1; confirme nas janelas.", vbInformation, TITULO
    ReDim mLista(1 To n): ReDim mPlacas(1 To n): ReDim mDescs(1 To n): ReDim mQtd(1 To n): ReDim mCortes(1 To n): ReDim mLeads(1 To n): ReDim mDests(1 To n): ReDim mCores(1 To n): ReDim mSemM(1 To n): ReDim mContP(1 To n): ReDim mContD(1 To n): ReDim mTraceT(1 To n): ReDim mManShp(1 To n): ReDim mManDx(1 To n): ReDim mManDy(1 To n): ReDim mRots(1 To n): ReDim mCapO(1 To n): ReDim mPrevObj(1 To n): ReDim mVin(1 To n): ReDim mLam(1 To n): ReDim mBlAp(1 To n): ReDim mCanto(1 To n): ReDim mPnl(1 To n)
    For i = 1 To n
        If i <= nk Then
            o = "obj" & i & "."
            b = DV(d, o & "bleed")
            If Left$(b, 6) = "Normal" Then
                mLista(i) = SANGRIA_NORMAL
            ElseIf Left$(b, 6) = "Dobrar" Then
                mLista(i) = SANGRIA_DOBRAR
            ElseIf Val(DV(d, o & "bleed_mm")) > 0 Then
                mLista(i) = Val(DV(d, o & "bleed_mm"))
            Else
                mLista(i) = SANGRIA_NORMAL
            End If
            mCanto(i) = (Len(DV(d, o & "bleed_canto")) > 0)
            mQtd(i) = CLng(Val(DV(d, o & "quantidade"))): If mQtd(i) < 1 Then mQtd(i) = 1
            pl = DV(d, o & "placa"): mm = Replace(DV(d, o & "placa_mm"), ".", ",")
            If pl = "Alveolar" Then
                mPlacas(i) = "Alveolar " & mm & " mm"
            ElseIf Left$(pl, 3) = "Acr" Then
                mPlacas(i) = "ACR" & ChrW(205) & "LICO " & mm & " mm"
            ElseIf pl = "Madeira" Then
                mPlacas(i) = "MADEIRA " & mm & " mm"
            Else
                mPlacas(i) = pl
            End If
            mCores(i) = DV(d, o & "cor_placa")
            If DV(d, o & "corte") = "Contorno" Then mCortes(i) = "C" Else mCortes(i) = "R"
            Select Case DV(d, o & "maquina")
                Case "Laser": mDests(i) = "LASER"
                Case "Cut": mDests(i) = "PLOT"
                Case "GraphTech": mDests(i) = "GRAPH"
                Case "CNC": mDests(i) = "CNC"
            End Select
            mLeads(i) = Val(DV(d, o & "lead"))
            mSemM(i) = (DV(d, o & "sem_miras") = "Sim")
            mContP(i) = (DV(d, o & "contorno_plano") = "Sim"): mContD(i) = Val(DV(d, o & "dist_contorno"))
            mDescs(i) = DV(d, o & "desc_obj")
            mVin(i) = DV(d, o & "vinil"): mLam(i) = DV(d, o & "laminacao")
        End If
    Next i
    If Val(DV(d, "obj1.afast_x")) > 0 Then mAfX = Val(DV(d, "obj1.afast_x")): mAfY = Val(DV(d, "obj1.afast_y")): mAfSet = True
    ' janela SERVICOS: material, cliente, descricao, entrega, responsavel, observacoes
    v = DV(d, "vinil")
    If v Like "Monom*" Then m = m & "Vinil monom" & ChrW(233) & "rico" & vbLf
    If v Like "Polim*" Then m = m & "Vinil polim" & ChrW(233) & "rico" & vbLf
    If v Like "Cast*" Then m = m & "Vinil cast" & vbLf
    If v Like "Fosco*" Then m = m & "Vinil fosco" & vbLf
    If v Like "Transp*" Then m = m & "Vinil transparente" & IIf(DV(d, "vinil_espelhado") = "Sim", " (espelhado)", "") & vbLf
    If Len(DV(d, "lonas")) > 0 Or Len(DV(d, "lonas_vulc")) > 0 Or Len(DV(d, "lonas_ilhos")) > 0 Then m = m & "Lonas" & vbLf
    If Len(DV(d, "lonas_vulc")) > 0 Then m = m & "Lonas vulcanizada" & vbLf
    If Len(DV(d, "lonas_ilhos")) > 0 Then m = m & "Lonas com ilh" & ChrW(243) & "s" & vbLf
    If Len(DV(d, "tecido")) > 0 Then m = m & "Tecido" & vbLf
    If Len(DV(d, "rollup")) > 0 Then m = m & "Roll-ups" & vbLf
    If DV(d, "laminacao") = "Brilho" Then m = m & "Lamina" & ChrW(231) & ChrW(227) & "o brilho" & vbLf
    If DV(d, "laminacao") = "Mate" Then m = m & "Lamina" & ChrW(231) & ChrW(227) & "o mate" & vbLf
    If Len(m) > 0 Then m = Left$(m, Len(m) - 1)
    Dim temImpObj As Boolean, vj As String, lj As String
    For i = 1 To n
        If Len(mVin(i)) > 0 Or Len(mLam(i)) > 0 Then temImpObj = True
    Next i
    If Not temImpObj Then
        vj = "": lj = ""
        If InStr(m, "Vinil ") > 0 Then vj = Mid$(m, InStr(m, "Vinil ") + 6): If InStr(vj, vbLf) > 0 Then vj = Left$(vj, InStr(vj, vbLf) - 1)
        If InStr(m, "Lamina" & ChrW(231) & ChrW(227) & "o ") > 0 Then lj = Mid$(m, InStr(m, "Lamina" & ChrW(231) & ChrW(227) & "o ") + 10): If InStr(lj, vbLf) > 0 Then lj = Left$(lj, InStr(lj, vbLf) - 1)
        For i = 1 To n
            mVin(i) = vj: mLam(i) = lj
        Next i
    End If
    mcMat = m: mcCli = DV(d, "cliente"): mcDesc = DV(d, "descricao"): mcResp = DV(d, "responsavel"): mcObs = DV(d, "observacoes")
    v = DV(d, "prazo")
    If Len(v) = 10 Then mcEnt = Mid$(v, 9, 2) & "/" & Mid$(v, 6, 2) & "/" & Left$(v, 4) Else mcEnt = ""
    v = DV(d, "horaEntrega")
    If Len(mcEnt) > 0 And Len(v) = 5 Then mcEnt = mcEnt & " " & v
    mTemCache = True
    Set mAlvosAnt = alvos
    mEditar = True: mEditNum = num: mRetomar = False: mManterSang = False
    SangriaMirasEPlanificar
    If mEditOk And Len(mPdfAnt) > 0 Then LimparPdfsAntigos mPdfAnt, tIni
    If mEditOk Then Set mPendD = Nothing
    mEditar = False: mEditNum = "": mTemCache = False: mEditOk = False
    Exit Sub
Erro:
    mEditar = False: mEditNum = ""
    EditorLayout.EasyMsg "Editar ficha: " & Err.Description, vbCritical, TITULO
End Sub

' Resumo das placas para a folha de obra: por tipo (PVC 3/5/8 mm, DBOND, Alveolar), pecas e m2 (medida real, sem bleed)
' "tipo|m2;tipo|m2" (para os cartoes de material da folha de servicos)
Private Function ListaPlacasM2() As String
    Dim tipos(1 To 40) As String, m2(1 To 40) As Double, nt As Long
    Dim i As Long, j As Long, x As Double, y As Double, w As Double, h As Double, s As String, und As cdrUnit
    On Error Resume Next
    If mOrig Is Nothing Then Exit Function
    und = ActiveDocument.Unit
    ActiveDocument.Unit = cdrMillimeter
    For i = 1 To mOrig.Count
        If Len(mPlacas(i)) > 0 Then
            mOrig(i).GetBoundingBox x, y, w, h, False
            For j = 1 To nt
                If tipos(j) = mPlacas(i) Then Exit For
            Next j
            If j > nt And nt < 40 Then nt = nt + 1: j = nt: tipos(j) = mPlacas(i)
            m2(j) = m2(j) + (w / 1000) * (h / 1000) * QtdDe(i)
        End If
    Next i
    ActiveDocument.Unit = und
    For j = 1 To nt
        s = s & IIf(j > 1, ";", "") & Replace(tipos(j), "|", "/") & "|" & Replace(Format(m2(j), "0.000"), ",", ".")
    Next j
    ListaPlacasM2 = s
End Function

Private Function TextoPlacas() As String
    Dim tipos() As String, qtd() As Long, m2() As Double, nt As Long
    Dim i As Long, j As Long, q As Long, x As Double, y As Double, w As Double, h As Double
    Dim s As String, totQ As Long, totM As Double, und As cdrUnit
    On Error Resume Next
    If mOrig Is Nothing Then TextoPlacas = "Sem placas": Exit Function
    und = ActiveDocument.Unit
    ActiveDocument.Unit = cdrMillimeter
    ReDim tipos(1 To mOrig.Count): ReDim qtd(1 To mOrig.Count): ReDim m2(1 To mOrig.Count)
    For i = 1 To mOrig.Count
        If Len(mPlacas(i)) > 0 Then
            mOrig(i).GetBoundingBox x, y, w, h, False
            q = QtdDe(i)
            For j = 1 To nt
                If tipos(j) = mPlacas(i) Then Exit For
            Next j
            If j > nt Then nt = nt + 1: j = nt: tipos(j) = mPlacas(i)
            qtd(j) = qtd(j) + q
            m2(j) = m2(j) + (w / 1000) * (h / 1000) * q
        End If
    Next i
    ActiveDocument.Unit = und
    If nt = 0 Then TextoPlacas = "Sem placas": Exit Function
    For j = 1 To nt
        s = s & tipos(j) & ": " & qtd(j) & " peça(s) = " & Format(m2(j), "0.00") & " m²" & vbCr
        totQ = totQ + qtd(j): totM = totM + m2(j)
    Next j
    If nt > 1 Then s = s & "Total placas: " & totQ & " peça(s) = " & Format(totM, "0.00") & " m²"
    TextoPlacas = s
End Function

' ---------- Corte da CNC: cor CutContour (norma Roland VersaWorks) e contorno pela forma ----------
' Cor spot "CutContour" (100 %, magenta) a partir da paleta C:\MUTOH\MUTOH_CutContour.xml; se falhar usa magenta CMYK.
' (objetos sem tipo para que um metodo que falte nunca impeca o plugin de compilar)
' Cor da linha de corte. TEM de ser uma cor DIRETA (spot) chamada "CutContour": e o nome da separacao
' que o RIP procura para nao imprimir a linha. Antes copiava-se a cor da paleta com CopyAssign e saia so
' o CMYK (no PDF nao havia separacao nenhuma, so "0.0353 0.9412 0 0 K"), por isso o RIP imprimia a linha rosa.
Private Function CorCutContour() As Object
    Static c As Object
    Dim pal As Object, i As Long
    On Error Resume Next
    If Not c Is Nothing Then Set CorCutContour = c: Exit Function

    ' a paleta tem de estar carregada para a cor direta existir pelo nome.
    ' Tudo o que e novo na API vai por uma variavel Object (ligacao tardia): se o metodo nao existir
    ' nesta versao do Corel da erro em execucao (apanhado aqui) e NAO um erro de compilacao do modulo.
    Dim ap As Object
    Set ap = Application
    Set pal = Nothing
    Set pal = ap.PaletteManager.GetPalette(PALETA_CUT)
    Err.Clear
    If pal Is Nothing Then Set pal = Palettes.Open(PB() & "\MUTOH_CutContour.xml"): Err.Clear

    ' 1) cor direta pelo nome (CreateSpotColorByName: paleta + nome da cor)
    Set c = Nothing
    Set c = ap.CreateSpotColorByName(PALETA_CUT, "CutContour", 100): Err.Clear
    If c Is Nothing Then Set c = ap.CreateSpotColorByName("MUTOH_CutContour", "CutContour", 100): Err.Clear
    If c Is Nothing Then Set c = ap.CreateSpotColorByName(GUID_CUT, "CutContour", 100): Err.Clear

    ' 2) cor da paleta (pode vir so como CMYK)
    If c Is Nothing And Not pal Is Nothing Then
        For i = 1 To pal.ColorCount
            If StrComp(pal.Color(i).Name, "CutContour", vbTextCompare) = 0 Then Set c = pal.Color(i): Exit For
        Next i
    End If
    ' fecha a paleta: senao fica aberta e o Corel grava-a no espaco de trabalho (aparecia sempre ao abrir)
    If Not pal Is Nothing Then pal.Close: Err.Clear

    ' 3) ultimo recurso: magenta de processo (ve-se onde corta, mas o RIP imprime a linha)
    If c Is Nothing Then Set c = CreateCMYKColor(0, 100, 0, 0)
    LogServico "cor CutContour: tipo=" & c.Type & " nome=" & c.Name
    Set CorCutContour = c
End Function

' Teste rapido (sem fazer um servico): cria um documento com um retangulo na cor CutContour,
' grava teste_spot.pdf na pasta do EASY Print e escreve no log o que a cor e.
Public Sub TesteSpotPDF()
    Dim d As Document, s As Shape, p As String, c As Object
    On Error Resume Next
    Set d = CreateDocument()
    d.Unit = cdrMillimeter
    Set s = d.ActiveLayer.CreateRectangle2(10, 10, 80, 50)
    LinhaCorte s
    Set c = s.Outline.Color
    LogServico "TESTE spot: contorno tipo=" & c.Type
    LogServico "TESTE spot: contorno nome=" & c.Name
    LogServico "TESTE spot: contorno largura=" & s.Outline.Width
    p = PB() & "\teste_spot.pdf"
    QualidadeMaxima
    With d.PDFSettings
        .PublishRange = pdfPageRange
        .PageRange = "1"
    End With
    PubPDF d, p
    LogServico "TESTE spot: PDF gravado em " & p
    d.Dirty = False
    d.Close
End Sub

' Linha de corte: sem enchimento, traco fino (hairline), cor CutContour, sem sobreimpressao
Private Sub LinhaCorte(ByVal sh As Shape)
    On Error Resume Next
    sh.Fill.ApplyNoFill
    ' a cor vai no proprio SetProperties: com CopyAssign a cor direta podia ficar so com os valores CMYK
    Dim cc As Object
    Set cc = CorCutContour()
    Err.Clear
    sh.Outline.SetProperties LARG_CORTE, Color:=cc
    If Err.Number <> 0 Then
        Err.Clear
        sh.Outline.SetProperties LARG_CORTE
        sh.Outline.Color.CopyAssign cc
    End If
    sh.OverprintOutline = False
    sh.Name = "CutContour"
End Sub

' ---------- CNC / LASER: PRODUCAO\CNC LASER\CLIENTE com a ficha de obra e o PDF de corte ----------

Private Function PastaCncLaser() As String
    Dim p As String, i As Long, q As String, c As String
    On Error Resume Next
    p = PastaCliente()
    i = InStrRev(p, "\" & PASTA_AREA)
    If i = 0 Then Exit Function
    q = Left$(p, i - 1) & "\CNC LASER"
    If Len(Dir(q, vbDirectory)) = 0 Then MkDir q
    c = NomePasta(mCli)
    If Len(c) > 0 Then
        q = q & "\" & c
        If Len(Dir(q, vbDirectory)) = 0 Then MkDir q
    End If
    If Len(mNumero) > 0 And Len(Dir(q, vbDirectory)) > 0 Then   ' CNC LASER\CLIENTE\NUMERO
        q = q & "\" & NomePasta(mNumero)
        If Len(Dir(q, vbDirectory)) = 0 Then MkDir q
    End If
    If Len(Dir(q, vbDirectory)) > 0 Then PastaCncLaser = q
End Function

' CNC / LASER: o PDF de corte vai so para PRODUCAO\CNC LASER\CLIENTE (nao fica na MUTOH)
Private Function DestinoCorte(ByVal pastaMutoh As String, ByVal fic As String) As String
    Dim q As String
    On Error Resume Next
    q = PastaCncLaser()
    mCncLaserCli = mCli
    If Len(q) > 0 Then DestinoCorte = q & "\" & Mid$(fic, InStrRev(fic, "\") + 1) Else DestinoCorte = fic
End Function

' copia o ficheiro para a pasta CNC LASER do cliente (e, se pedido, tambem a ficha de obra ja criada)
Private Sub CopiarCncLaser(ByVal fic As String, ByVal comFicha As Boolean)
    Dim q As String, fh As String
    On Error Resume Next
    q = PastaCncLaser()
    If Len(q) = 0 Then Exit Sub
    mCncLaserCli = mCli
    If Len(Dir(fic)) > 0 Then FileCopy fic, q & "\" & Mid$(fic, InStrRev(fic, "\") + 1)
End Sub

' ---------- Pasta de saida: raiz\PRODUCAO\CLIENTE ----------
' Raiz = 1.a linha de C:\MUTOH\pasta_cloud.txt (ex.: C:\Users\...\OneDrive\Cloud Point Pear): um so sitio para mudar.
' Sem ficheiro, ou pasta que nao existe: Ambiente de trabalho\PRODUCAO\CLIENTE (disco local).
' True so se a pasta existir mesmo e estiver acessivel (um erro conta como "nao": o Dir() com On Error Resume Next dava "sim" quando a rede falhava)
' 02/12 (PRINT): o PC PRODUCAO mudou de IP (192.168.1.8 -> 192.168.1.5) e os PCs da empresa deixaram de encontrar a
' pasta partilhada (os PDFs ficavam no ambiente de trabalho). Procura pelo nome do PC e pelos IPs conhecidos; a pasta
' encontrada fica guardada ate fechar o Corel. Sem nenhuma (ex.: PCs de casa) so volta a procurar ao fim de 5 min.
Private Function PASTA_REDE() As String
    Dim c As Variant
    On Error Resume Next
    If Len(mPastaRede) > 0 Then PASTA_REDE = mPastaRede: Exit Function
    PASTA_REDE = "\\PRODUCAO\PRODUCAO"
    If mPastaRedeFalhou > 0 And Abs(Timer - mPastaRedeFalhou) < 300 Then Exit Function
    For Each c In Array("\\PRODUCAO\PRODUCAO", "\\192.168.1.5\PRODUCAO", "\\192.168.1.8\PRODUCAO")
        If PastaAcessivel(CStr(c)) Then mPastaRede = CStr(c): PASTA_REDE = mPastaRede: Exit Function
    Next
    mPastaRedeFalhou = Timer
End Function

Private Function PastaAcessivel(ByVal p As String) As Boolean
    On Error GoTo Nao
    PastaAcessivel = ((GetAttr(p) And vbDirectory) <> 0)
    Exit Function
Nao:
    PastaAcessivel = False
End Function

' ---------- Desenho Corel: PRODUCAO\CLIENTES\A..Z\CLIENTE\ficheiro.cdr (assim qualquer PC consegue editar a ficha) ----------
Private Function LetraCliente(ByVal cli As String) As String
    Dim c As String, n As Long
    c = Left$(NomePasta(cli), 1)
    If Len(c) = 0 Then LetraCliente = "#": Exit Function
    n = AscW(c)
    Select Case n
        Case 65 To 90: LetraCliente = c
        Case 192 To 197: LetraCliente = "A"
        Case 199: LetraCliente = "C"
        Case 200 To 203: LetraCliente = "E"
        Case 204 To 207: LetraCliente = "I"
        Case 209: LetraCliente = "N"
        Case 210 To 214: LetraCliente = "O"
        Case 217 To 220: LetraCliente = "U"
        Case 48 To 57: LetraCliente = "0-9"
        Case Else: LetraCliente = "#"
    End Select
End Function

Private Sub GuardarCorelCliente(ByVal orig As Document)
    Dim raiz As String, p As String, src As String, dst As String, c As String
    On Error GoTo Falhou
    mCorelNovo = ""
    src = orig.FullFileName
    ' 01/12 (Pedro): desenho sem nome (nunca gravado, ex.: editar ficha num documento novo) -> a ficha ficava sem .cdr
    ' e o EDITAR nao o encontrava. Agora grava na mesma um .cdr so com os objetos do servico.
    If Len(src) = 0 Then LogServico "desenho Corel sem nome: gravo so os objetos do servico em CLIENTES"
    If PastaAcessivel(PASTA_REDE) Then
        raiz = PASTA_REDE
    ElseIf PastaAcessivel(PASTA_TS) Then
        raiz = PASTA_TS
    Else
        LogServico "pasta da PRODUCAO inacessivel: desenho Corel nao copiado para CLIENTES": Exit Sub
    End If
    p = raiz & "\CLIENTES"
    If Not PastaAcessivel(p) Then MkDir p
    p = p & "\" & LetraCliente(mCli)
    If Not PastaAcessivel(p) Then MkDir p
    c = NomePasta(mCli)                      ' mais uma pasta com o nome do cliente: CLIENTES\LETRA\CLIENTE\ficheiro.cdr
    If Len(c) > 0 Then
        p = p & "\" & c
        If Not PastaAcessivel(p) Then MkDir p
    End If
    ' ja existe (na pasta do cliente ou numa das pastas de encomenda) um desenho igual (mesmo tamanho e data de gravacao)? entao nao cria outra copia
    If Not (mEditar Or Len(mEditNum) > 0) And Len(src) > 0 Then
        Dim ex As String, tS As Long, dS As Date, subs As New Collection, sd As Variant, k As Long
        On Error Resume Next
        tS = FileLen(src): dS = FileDateTime(src)
        subs.Add p
        ex = Dir(p & "\*", vbDirectory)
        Do While Len(ex) > 0
            If ex <> "." And ex <> ".." Then
                If (GetAttr(p & "\" & ex) And vbDirectory) <> 0 Then subs.Add p & "\" & ex
            End If
            ex = Dir()
        Loop
        For Each sd In subs
            ex = Dir(CStr(sd) & "\*.cdr")
            Do While Len(ex) > 0
                If FileLen(CStr(sd) & "\" & ex) = tS Then
                    If Abs(DateDiff("s", FileDateTime(CStr(sd) & "\" & ex), dS)) <= 2 Then
                        mCorelNovo = CStr(sd) & "\" & ex
                        LogServico "desenho Corel igual ja existe, nao criei outro: " & mCorelNovo
                        Exit Sub
                    End If
                End If
                ex = Dir()
            Loop
        Next sd
        On Error GoTo Falhou
    End If
    If Len(mNumero) > 0 Then                 ' CLIENTES\LETRA\CLIENTE\NUMERO - DATA\ficheiro.cdr
        p = PastaNumeroData(p)
    End If
    dst = p & "\" & NomeBase() & ".cdr"
    If (mEditar Or Len(mEditNum) > 0) And Len(src) > 0 Then orig.Save      ' edicao: grava a copia de trabalho antes de substituir o desenho da pasta CLIENTES
    ' o .cdr do cliente leva SO os objetos do servico (nao o desenho todo); se nao der, copia o desenho inteiro
    If Not GravarSoObjetos(dst) Then
        If Len(src) = 0 Then LogServico "desenho Corel sem nome e nao consegui gravar os objetos: nao foi para CLIENTES": Exit Sub
        If LCase$(src) <> LCase$(dst) Then FileCopy src, dst
    End If
    mCorelNovo = dst
    LogServico "desenho Corel gravado: " & dst
    Exit Sub
Falhou:
    LogServico "nao consegui gravar o desenho Corel em CLIENTES: " & Err.Description
End Sub

Private Function PastaCliente() As String
    Dim raiz As String, f As Integer, ln As String, p As String, c As String, desk As String
    On Error Resume Next
    desk = CreateObject("WScript.Shell").SpecialFolders("Desktop") & "\PRODUCAO"
    ' 1.o: pasta partilhada no PC PRODUCAO (todos os trabalhos no mesmo sitio): \\PRODUCAO\PRODUCAO\MUTOH\CLIENTE
    raiz = ""
    If PastaAcessivel(PASTA_REDE) Then
        raiz = PASTA_REDE
    ElseIf PastaAcessivel(PASTA_TS) Then
        raiz = PASTA_TS
    End If
    Err.Clear
    If Len(raiz) = 0 Then LogServico "pasta da PRODUCAO inacessivel (rede e Tailscale): vou gravar no ambiente de trabalho"
    If Len(raiz) > 0 Then
        p = raiz & "\" & PASTA_AREA
        If Not PastaAcessivel(p) Then MkDir p
        c = NomePasta(mCli)
        If Len(c) > 0 Then
            p = p & "\" & c
            If Not PastaAcessivel(p) Then MkDir p
        End If
        If PastaAcessivel(p) Then PastaCliente = PastaEncomenda(p): Exit Function
        LogServico "nao consegui criar a pasta " & p
        p = ""
        raiz = ""
    End If
    Err.Clear
    If Len(Dir(PB() & "\pasta_cloud.txt")) > 0 Then
        f = FreeFile
        Open PB() & "\pasta_cloud.txt" For Input As #f
        Line Input #f, ln
        Close #f
        raiz = Trim$(ln)
        Do While Right$(raiz, 1) = "\": raiz = Left$(raiz, Len(raiz) - 1): Loop
    End If
    Err.Clear
    If Len(raiz) > 0 Then
        If Len(Dir(raiz, vbDirectory)) > 0 Then
            p = raiz & "\PRODU" & ChrW(199) & ChrW(195) & "O"
            If Len(Dir(p, vbDirectory)) = 0 Then MkDir p
            p = p & "\" & PASTA_AREA              ' PRODUCAO\MUTOH\CLIENTE
            If Len(Dir(p, vbDirectory)) = 0 Then MkDir p
            c = NomePasta(mCli)
            If Len(c) > 0 Then
                p = p & "\" & c
                If Len(Dir(p, vbDirectory)) = 0 Then MkDir p
            End If
            If Len(Dir(p, vbDirectory)) = 0 Then p = ""
        End If
    End If
    If Len(p) = 0 Then
        p = desk
        If Len(Dir(p, vbDirectory)) = 0 Then MkDir p
        p = p & "\" & PASTA_AREA
        If Len(Dir(p, vbDirectory)) = 0 Then MkDir p
        c = NomePasta(mCli)
        If Len(c) > 0 Then
            p = p & "\" & c
            If Len(Dir(p, vbDirectory)) = 0 Then MkDir p
        End If
    End If
    PastaCliente = PastaEncomenda(p)
End Function

' Dentro da pasta do cliente, uma pasta com o numero da encomenda (ex.: ...\CLIENTE\0185): e ai que ficam todos os ficheiros do trabalho
' Pasta da encomenda dentro da pasta do CLIENTE: "0185 - 25-11-2026" (numero do servico + data da ultima alteracao).
' Se ja existir uma pasta deste numero com outra data, muda-lhe o nome - nunca cria uma segunda pasta do mesmo servico.
Private Function PastaNumeroData(ByVal base As String) As String
    Dim alvo As String, ex As String, atual As String, n As String
    On Error Resume Next
    PastaNumeroData = base
    n = NomePasta(mNumero)
    If Len(n) = 0 Then Exit Function
    alvo = base & "\" & n & " - " & Format(Now, "dd-mm-yyyy")
    ' procura a pasta deste servico (com ou sem data)
    ex = Dir(base & "\*", vbDirectory)
    Do While Len(ex) > 0
        If ex <> "." And ex <> ".." Then
            If (GetAttr(base & "\" & ex) And vbDirectory) <> 0 Then
                If ex = n Or Left$(ex, Len(n) + 3) = n & " - " Then atual = base & "\" & ex: Exit Do
            End If
        End If
        ex = Dir()
    Loop
    If Len(atual) > 0 Then
        If LCase$(atual) <> LCase$(alvo) Then
            Err.Clear
            Name atual As alvo
            If Err.Number <> 0 Then Err.Clear: alvo = atual     ' nao deu para mudar o nome (ficheiro aberto?): fica a que existe
        End If
    Else
        MkDir alvo
    End If
    If PastaAcessivel(alvo) Then PastaNumeroData = alvo
End Function

' Grava um .cdr novo so com os objetos do servico (os grupos que o utilizador escolheu), em vez de
' copiar o desenho todo. Devolve False se nao conseguir - nesse caso o chamador copia o desenho inteiro.
Private Function GravarSoObjetos(ByVal dst As String) As Boolean
    Dim sr As ShapeRange, i As Long, n As Long, d As Document, dAnt As Document, metodo As String
    Dim sr2 As ShapeRange, x As Double, y As Double, w As Double, h As Double, und As cdrUnit
    On Error GoTo Falhou
    If mOrig Is Nothing Then Exit Function
    If mOrig.Count = 0 Then Exit Function
    Set dAnt = ActiveDocument
    und = dAnt.Unit
    Set sr = New ShapeRange
    For i = 1 To mOrig.Count
        sr.Add mOrig(i)
    Next i
    n = sr.Count
    If n = 0 Then Exit Function
    ' copia os objetos do servico para um documento novo. 02/12 (Pedro: "no ficheiro dos CLIENTES aparecem todos os
    ' objetos da folha"): cada maneira de copiar so conta se o documento novo ficar com EXACTAMENTE os objetos escolhidos.
    ' Antes, se o CopyToLayer falhasse e o "Copiar" tambem, colava-se o que estivesse na area de transferencia (muitas
    ' vezes a folha toda) e o registo dizia na mesma "so os N objetos".
    Set d = CreateDocument()
    On Error Resume Next
    Err.Clear
    sr.CopyToLayer d.ActiveLayer
    If Err.Number = 0 And d.ActivePage.Shapes.Count = n Then metodo = "CopyToLayer"
    If Len(metodo) = 0 Then
        d.ActivePage.Shapes.All.Delete
        Err.Clear
        For i = 1 To n
            sr(i).CopyToLayer d.ActiveLayer
        Next i
        If Err.Number = 0 And d.ActivePage.Shapes.Count = n Then metodo = "CopyToLayer um a um"
    End If
    If Len(metodo) = 0 Then
        d.ActivePage.Shapes.All.Delete
        Err.Clear
        dAnt.Activate
        sr(1).Page.Activate
        sr.CreateSelection
        sr.Copy
        If Err.Number = 0 Then
            d.Activate
            d.ActiveLayer.Paste
            If Err.Number = 0 And d.ActivePage.Shapes.Count = n Then metodo = "copiar/colar"
        End If
    End If
    On Error GoTo Falhou
    If Len(metodo) = 0 Then Err.Raise vbObjectError + 1, , "a copia nao ficou so com os " & n & " objeto(s) escolhidos (ficou com " & d.ActivePage.Shapes.Count & ")"
    ' pagina do tamanho dos objetos (nao fica nada fora da pagina)
    On Error Resume Next
    d.Unit = cdrMillimeter
    Set sr2 = d.ActivePage.Shapes.All
    If sr2.Count > 0 Then
        sr2.GetBoundingBox x, y, w, h, False
        If w > 0 And h > 0 Then
            d.ActivePage.SetSize w + 20, h + 20
            sr2.SetPosition d.ActivePage.LeftX + 10, d.ActivePage.BottomY + 10
        End If
    End If
    Err.Clear
    On Error GoTo Falhou
    If Len(Dir(dst)) > 0 Then Kill dst
    d.SaveAs dst
    d.Dirty = False
    d.Close
    dAnt.Activate
    dAnt.Unit = und
    GravarSoObjetos = True
    LogServico "desenho Corel do cliente: so os " & n & " objeto(s) do servico (" & metodo & ")"
    Exit Function
Falhou:
    LogServico "nao consegui gravar so os objetos (" & Err.Description & "): fica o desenho todo"
    On Error Resume Next
    If Not d Is Nothing Then d.Dirty = False: d.Close
    If Not dAnt Is Nothing Then dAnt.Activate: dAnt.Unit = und
    GravarSoObjetos = False
End Function

Private Function PastaEncomenda(ByVal pCli As String) As String
    Dim q As String
    PastaEncomenda = pCli
    If Len(mNumero) = 0 Then Exit Function
    On Error Resume Next
    q = pCli & "\" & NomePasta(mNumero)
    If Len(Dir(q, vbDirectory)) = 0 Then MkDir q
    If PastaAcessivel(q) Then PastaEncomenda = q
End Function

' Nome de pasta do cliente: MAIUSCULAS, sem caracteres invalidos (mantem os espacos)
Private Function NomePasta(ByVal s As String) As String
    Dim i As Long, ch As String, r As String
    s = UCase$(Trim$(s))
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If InStr("\/:*?""<>|", ch) > 0 Or AscW(ch) < 32 Then ch = "-"
        r = r & ch
    Next i
    If Len(r) > 60 Then r = Left$(r, 60)
    Do While Right$(r, 1) = " " Or Right$(r, 1) = "."
        r = Left$(r, Len(r) - 1)
    Loop
    NomePasta = r
End Function

' Destino do corte do objeto i: "PLOT" ou "CNC" (por defeito)
' Este objeto tem corte? Com placa, com contorno, ou quando se escolheu um destino (CNC / Cut / Laser) mesmo sem placa
Private Function TemCorte(ByVal i As Long) As Boolean
    Dim d As String
    On Error Resume Next
    d = mDests(i)
    TemCorte = (Len(mPlacas(i)) > 0 Or CorteDe(i) = "C" Or Len(d) > 0)
End Function

Private Function DestinoDe(ByVal i As Long) As String
    On Error Resume Next
    DestinoDe = "CNC"
    DestinoDe = mDests(i)
    If DestinoDe <> "PLOT" And DestinoDe <> "LASER" Then DestinoDe = "CNC"
End Function

' O objeto i vai para o ficheiro dest? PLOT = contorno marcado como Plot; CNC = placas (exceto as do Plot)
Private Function Entra(ByVal i As Long, ByVal dest As String) As Boolean
    Dim d As String, hp As Boolean, hl As Boolean, hg As Boolean
    On Error Resume Next
    d = mDests(i)
    hp = (InStr(d, "PLOT") > 0): hl = (InStr(d, "LASER") > 0): hg = (InStr(d, "GRAPH") > 0)
    If dest = "PLOT" Then
        Entra = (TemCorte(i) And hp)
    ElseIf dest = "LASER" Then
        Entra = (TemCorte(i) And hl)
    ElseIf dest = "GRAPH" Then
        Entra = (TemCorte(i) And hg)
    Else      ' CNC: marcado CNC, ou sem destino escolhido (por defeito)
        Entra = (TemCorte(i) And ((InStr(d, "CNC") > 0) Or (Not hp And Not hl And Not hg)))
    End If
End Function

' 06/12 (Pedro: "porque deixaste de fazer o PDF do CUT?"): o PDF CUT (pagina a parte, PDF a parte) leva ROLAND, GRAPHTECH e as pecas
' que vao para a Roland pelas miras (contorno "C" maior que 50 cm que nao seja GraphTech), a mesma regra das miras Roland
' nos CortesNoRolo. Antes so entravam as que tinham ROLAND marcado: o print saia com miras Roland e sem ficheiro CUT (ficha 0296).
' So usado nos PDFs de corte (ExportarPDFPlacas / ExportarPDFPlacasPlan); o Entra fica igual (nao mexe nos planos de 500 mm).
Private Function EntraCorte(ByVal i As Long, ByVal dest As String) As Boolean
    Dim gx As Double, gy As Double, gw As Double, gh As Double, und As cdrUnit
    On Error Resume Next
    EntraCorte = Entra(i, dest)
    If EntraCorte Or dest <> "PLOT" Then Exit Function
    ' 06/12 03:45 (Pedro: "queria que saisse na Roland e na Graphtec"): GRAPHTECH marcado tambem entra no PDF CUT
    If Entra(i, "GRAPH") Then EntraCorte = True: Exit Function
    If mCortes(i) <> "C" Then Exit Function
    und = ActiveDocument.Unit: ActiveDocument.Unit = cdrMillimeter
    mOrig(i).GetBoundingBox gx, gy, gw, gh, False
    ActiveDocument.Unit = und
    If gw > 500 Or gh > 500 Then EntraCorte = True
End Function
' Corte escolhido para o objeto i ("R" se nao houver escolha)
Private Function CorteDe(ByVal i As Long) As String
    On Error Resume Next
    CorteDe = "R"
    CorteDe = mCortes(i)
    If CorteDe <> "C" Then CorteDe = "R"
End Function

Private Function LeadDe(ByVal i As Long) As Double
    On Error Resume Next
    LeadDe = mLeads(i)
End Function

' Contorno de corte pela forma do objeto (vetores, letras e imagens com fundo transparente).
' lead em mm: 0 = no limite, positivo = para fora, negativo = para dentro. Devolve Nothing se nao conseguir.
' --- Trace (imagens sem vetores): tolerancia por objeto, escolhida na janela Trace ---
Private Function TraceTolDe(ByVal i As Long) As Double
    On Error Resume Next
    TraceTolDe = mTraceT(i)
End Function
Private Sub GuardarTrace(ByVal i As Long, ByVal v As Double)
    On Error Resume Next
    mTraceT(i) = v
End Sub
' o objeto da janela aberta e so imagem (sem vetores)? Ativa o botao Trace.
Public Function ObjetoSoImagem() As Boolean
    On Error Resume Next
    If mPrevAlvos Is Nothing Then Exit Function
    ObjetoSoImagem = TraceContorno.SoImagem(mPrevAlvos(mPrevIdx))
End Function
' botao Trace da janela: abre o preview no Corel; tol devolve a tolerancia escolhida
Public Function TraceAjustar(ByRef tol As Double, ByVal lead As Double) As Boolean
    Dim s As Shape, ld As Double
    On Error GoTo Fim
    If mPrevAlvos Is Nothing Then Exit Function
    Set s = mPrevAlvos(mPrevIdx)
    If tol <= 0 Then tol = TraceContorno.TRACE_TOL_PADRAO
    ld = lead
    TraceAjustar = TraceContorno.Configurar(s, ld, tol, False)
Fim:
End Function
' aplica a linha de corte (cor CutContour, sem enchimento) a uma curva (botao CutContour da barra)
Public Sub AplicarLinhaCorte(ByVal sh As Shape)
    LinhaCorte sh
End Sub
' fatores com que a imagem cresceu com o bleed (1 se nao e so imagem ou se nao ha dados)
Private Function FatorX(ByVal i As Long) As Double
    On Error Resume Next
    FatorX = 1: FatorX = mFsx(i)
    If FatorX < 0.1 Then FatorX = 1
End Function
Private Function FatorY(ByVal i As Long) As Double
    On Error Resume Next
    FatorY = 1: FatorY = mFsy(i)
    If FatorY < 0.1 Then FatorY = 1
End Function
Private Function FatorMed(ByVal i As Long) As Double
    FatorMed = (FatorX(i) + FatorY(i)) / 2
End Function
' O contorno e calculado sobre a imagem original; no print a imagem cresceu (bleed) sx x sy. Aqui o contorno cresce igual
' (em torno do centro da imagem) e guarda o deslocamento do seu centro em relacao ao centro da imagem: a imagem pode ter
' margem transparente assimetrica, e o corte tem de ficar no sitio certo em relacao a imagem.
Private Sub OfsContorno(ByVal c As Shape, ByVal src As Shape, ByRef dx As Double, ByRef dy As Double, _
                        Optional ByVal sx As Double = 1, Optional ByVal sy As Double = 1)
    Dim x1 As Double, y1 As Double, w1 As Double, h1 As Double, x2 As Double, y2 As Double, w2 As Double, h2 As Double
    Dim ox As Double, oy As Double, tx As Double, ty As Double
    On Error Resume Next
    dx = 0: dy = 0
    c.GetBoundingBox x1, y1, w1, h1, False
    src.GetBoundingBox x2, y2, w2, h2, False
    ox = x2 + w2 / 2: oy = y2 + h2 / 2                       ' centro da imagem
    dx = ((x1 + w1 / 2) - ox) * sx: dy = ((y1 + h1 / 2) - oy) * sy
    If Abs(sx - 1) > 0.0001 Or Abs(sy - 1) > 0.0001 Then
        c.SetSize w1 * sx, h1 * sy
        c.GetBoundingBox x1, y1, w1, h1, False
        c.Move (ox + dx) - (x1 + w1 / 2), (oy + dy) - (y1 + h1 / 2)
        LinhaCorte c
    End If
End Sub
' ---- contorno editado a mao no Trace (Editar nos a mao) ----
Private Sub GuardarManualObj(ByVal i As Long)
    Dim sh As Shape, dx As Double, dy As Double
    On Error Resume Next
    LimparManualObj i
    If Not TraceContorno.TraceManual Then Exit Sub
    Set sh = TraceContorno.TomarManual(dx, dy)
    If sh Is Nothing Then Exit Sub
    Set mManShp(i) = sh: mManDx(i) = dx: mManDy(i) = dy
End Sub

Private Sub LimparManualObj(ByVal i As Long)
    On Error Resume Next
    mManShp(i).Delete
    Set mManShp(i) = Nothing
End Sub

Private Function ManualObj(ByVal i As Long) As Boolean
    Dim t As Long
    On Error Resume Next
    t = mManShp(i).Type
    ManualObj = (Err.Number = 0)
End Function

' 08/12 18:38: calcula o contorno de corte de cada objeto com corte por contorno ANTES de criar as paginas a escala
' (numa camada escondida e nao imprimivel da pagina dos originais). O CortesNoRolo usa estas curvas.
Private Sub PreCalcContornos()
    Dim i As Long, n As Long, nOk As Long
    On Error Resume Next
    LimparContPre
    If mOrig Is Nothing Then Exit Sub
    n = mOrig.Count
    If n < 1 Then Exit Sub
    ReDim mContPre(1 To n): mContPreN = n
    For i = 1 To n
        If CorteDe(i) = "C" And Not TemLinhaCorte(mOrig(i)) Then
            If Entra(i, "CNC") Or Entra(i, "PLOT") Or Entra(i, "LASER") Or Entra(i, "GRAPH") Then
                If mLyrPre Is Nothing Then
                    Set mLyrPre = mOrig(i).Page.CreateLayer("EASY contornos (temp)")
                End If
                If Not mLyrPre Is Nothing Then
                    Set mContPre(i) = ContornoReal(i, mOrig(i), LeadDe(i), mLyrPre, TraceTolDe(i))
                    If Not mContPre(i) Is Nothing Then nOk = nOk + 1
                End If
            End If
        End If
    Next i
    If Not mLyrPre Is Nothing Then mLyrPre.Printable = False: mLyrPre.Visible = False
    mContPreOk = True
    LogServico "contornos calculados antes das paginas a escala: " & nOk
End Sub

Private Sub LimparContPre()
    Dim i As Long
    On Error Resume Next
    mContPreOk = False
    If Not mLyrPre Is Nothing Then mLyrPre.Delete
    Set mLyrPre = Nothing
    If mContPreN > 0 Then
        For i = 1 To mContPreN
            Set mContPre(i) = Nothing
        Next i
        Erase mContPre
    End If
    mContPreN = 0
End Sub

Private Sub ApagarManuais()
    Dim i As Long
    On Error Resume Next
    LimparContPre
    For i = LBound(mManShp) To UBound(mManShp)
        Set mManShp(i) = Nothing
    Next i
    TraceContorno.ApagarCamadaManual
End Sub

' contorno de corte do objeto i: a curva editada a mao (se houver), senao o calculado (ContornoDe)
' 06/12 (Pedro): contorno de corte da IMAGEM REAL: se a imagem ja tem bleed aplicado no desenho (editar no Corel),
' o corte e calculado numa copia com a medida real (antes do bleed); o bleed nunca mexe no corte.
Private Function ContornoReal(ByVal i As Long, ByVal src As Shape, ByVal lead As Double, ByVal lyr As Layer, Optional ByVal tolMm As Double = 0) As Shape
    Dim rc As Shape
    On Error Resume Next
    TraceContorno.CorteBleedMm = BleedDoCorte(i, src)
    Set rc = TraceContorno.CopiaReal(src, BlApDe(i), CantoDe(i), SANGRIA_NORMAL)
    On Error GoTo 0
    If rc Is Nothing Then
        Set ContornoReal = ContornoObj(i, src, lead, lyr, tolMm)
    Else
        Set ContornoReal = ContornoObj(i, rc, lead, lyr, tolMm)
        On Error Resume Next
        rc.Delete
    End If
    TraceContorno.CorteBleedMm = 0
End Function

' 06/12 22:55 (Pedro): imagem com bleed = a imagem INTEIRA esticada; o corte segue a forma real mas nunca sai da
' imagem esticada (o helper recebe -StretchMm). Canto, proporcional e vetores: 0 (corte normal).
Private Function BleedDoCorte(ByVal i As Long, ByVal src As Shape) As Double
    Dim bl As Double, fm As Double
    On Error Resume Next
    BleedDoCorte = 0
    If CantoDe(i) Then Exit Function
    If mPrevModo = MODO_PROPORCIONAL Then Exit Function
    If Not TraceContorno.SoImagem(src) Then Exit Function
    If mCorteBlPrevOn Then
        bl = mCorteBlPrev
    Else
        bl = mLista(i)
        fm = FatorMed(i): If fm > 0 Then bl = bl / fm
    End If
    If bl > 0 Then BleedDoCorte = bl
End Function

Private Function ContornoObj(ByVal i As Long, ByVal src As Shape, ByVal lead As Double, ByVal lyr As Layer, Optional ByVal tolMm As Double = 0) As Shape
    Dim c As Shape, x1 As Double, y1 As Double, w1 As Double, h1 As Double, x2 As Double, y2 As Double, w2 As Double, h2 As Double
    If ManualObj(i) Then
        On Error GoTo Auto
        Set c = mManShp(i).Duplicate(0, 0)
        c.MoveToLayer lyr
        src.GetBoundingBox x2, y2, w2, h2, False
        c.GetBoundingBox x1, y1, w1, h1, False
        c.Move (x2 + w2 / 2 + mManDx(i)) - (x1 + w1 / 2), (y2 + h2 / 2 + mManDy(i)) - (y1 + h1 / 2)
        LinhaCorte c
        Set ContornoObj = c
        Exit Function
    End If
Auto:
    On Error Resume Next
    If Not c Is Nothing Then c.Delete
    On Error GoTo 0
    Set ContornoObj = ContornoDe(src, lead, lyr, tolMm)
End Function

' Objeto so de vetores/texto: o corte e a SOLDADURA dos contornos. Segue mesmo as curvas, faz o
' "L" quando as caixas tem larguras diferentes, nao corta por dentro, e sai na hora.
' CreateBoundary e CreateContour sao chamados por ligacao tardia (Object): a assinatura muda de
' versao para versao do Corel e, em ligacao normal, uma diferenca rebenta logo na COMPILACAO do
' modulo inteiro. Assim, se nao existirem, falha so aqui e o corte volta ao trace de sempre.
Private Function ContornoVetor(ByVal src As Shape, ByVal lead As Double, ByVal lyr As Layer) As Shape
    Dim lst As Collection, sr As ShapeRange, i As Long, dup As Shape, b As Shape, uni As Shape
    Dim oSR As Object, oB As Object, oU As Object, ef As Object, sep As Object
    Dim k As Long, best As Shape, area As Double, soldou As Boolean
    Dim xx As Double, yy As Double, ww As Double, hh As Double
    On Error GoTo Erro
    Set lst = New Collection
    RecolherCheias src, lst
    If lst.Count = 0 Then Exit Function
    Set sr = New ShapeRange
    For i = 1 To lst.Count
        Set dup = lst(i).Duplicate(0, 0)
        dup.MoveToLayer lyr
        dup.Outline.SetNoOutline
        sr.Add dup
    Next i
    ' 1a hipotese: contorno exterior de todas de uma vez
    Set oSR = sr
    Set b = Nothing
    On Error Resume Next
    Set b = oSR.CreateBoundary(True)
    If Err.Number <> 0 Then Err.Clear: Set b = Nothing
    On Error GoTo Erro
    If Not b Is Nothing Then
        sr.Delete                   ' as copias ja nao fazem falta
    Else
        ' 2a hipotese: soldar as copias umas as outras
        Set uni = sr(1)
        For i = 2 To sr.Count
            On Error Resume Next
            Set oU = uni
            Set uni = oU.Weld(sr(i))
            If Err.Number <> 0 Then Err.Clear: Set uni = oU
            On Error GoTo Erro
        Next i
        Set b = uni
        soldou = True
    End If
    If b Is Nothing Then Exit Function
    b.MoveToLayer lyr
    b.Fill.ApplyNoFill
    If lead > 0 Then
        Set oB = b
        Set ef = Nothing
        On Error Resume Next
        Set ef = oB.CreateContour(2, lead, 1)      ' 2 = contorno para fora
        If Err.Number <> 0 Then Err.Clear: Set ef = Nothing
        If Not ef Is Nothing Then
            Set sep = Nothing
            Set sep = ef.Separate
            If Err.Number <> 0 Then Err.Clear: Set sep = Nothing
            If Not sep Is Nothing Then
                area = -1
                For k = 1 To sep.Count
                    sep(k).GetBoundingBox xx, yy, ww, hh, False
                    If ww * hh > area Then area = ww * hh: Set best = sep(k)
                Next k
                For k = sep.Count To 1 Step -1
                    If Not sep(k) Is best Then sep(k).Delete
                Next k
                If Not best Is Nothing Then Set b = best
            End If
        End If
        On Error GoTo Erro
    End If
    b.Fill.ApplyNoFill
    EmCurvas b                  ' 01/12: forma simples (retangulo, elipse...) sozinha vinha sem curva -> o preview dava erro
    LogServico "corte por soldadura de vetores: " & lst.Count & " formas, lead " & Format(lead, "0.#") & _
               " mm" & IIf(soldou, " (weld)", " (boundary)")
    Set ContornoVetor = b
    Exit Function
Erro:
    LogServico "soldadura de vetores: erro " & Err.Number & " " & Err.Description
    Set ContornoVetor = Nothing
End Function

Private Function ContornoDe(ByVal src As Shape, ByVal lead As Double, ByVal lyr As Layer, Optional ByVal tolMm As Double = 0) As Shape
    ' O contorno de corte e SEMPRE o do CutContour CNC (CutContourHelper, via TraceContorno), para imagens, vetores e texto.
    ' Ja nao ha contorno normal do Corel (CreateBoundary/PowerTRACE). So se o CNC nao conseguir (ex.: peca sem transparencia,
    ' que e um retangulo cheio) o corte fica no retangulo da peca; o motivo fica em TraceContorno.UltimoErro / LogServico.
    Dim d As Shape, b As Shape, x As Double, y As Double, w As Double, h As Double
    On Error GoTo Erro
    ' So vetores/texto: a soldadura dos contornos e exata e imediata; o trace do CNC so e preciso
    ' quando ha imagens (e era ele que estava a demorar ao mexer nas setas do lead).
    If Not TraceContorno.TemImagem(src) Then
        Set b = ContornoVetor(src, lead, lyr)
        If Not b Is Nothing Then
            LinhaCorte b
            Set ContornoDe = b
            Exit Function
        End If
        LogServico "soldadura de vetores nao deu: vai pelo trace"
        Set b = Nothing
    End If
    Set d = src.Duplicate
    d.MoveToLayer lyr
    LimparBleed d          ' o corte e SEMPRE o do desenho: tira os fundos de bleed da copia,
                           ' senao o trace seguia o contorno do bleed e o corte saia colado a cor
    Set b = TraceContorno.TraceCurva(d, lead, tolMm, lyr)
    TraceContorno.LimparCache
    If Not b Is Nothing Then
        d.Delete
        LinhaCorte b
        Set ContornoDe = b
        Exit Function
    End If
    LogServico "corte CNC nao calculado (" & TraceContorno.UltimoErro & "): retangulo da peca"
    d.GetBoundingBox x, y, w, h, False
    Set b = lyr.CreateRectangle(x - lead, y + h + lead, x + w + lead, y - lead)
    d.Delete
    b.ConvertToCurves
    LinhaCorte b
    Set ContornoDe = b
    Exit Function
Erro:
    Set ContornoDe = Nothing
End Function
' Diagnostico (nao mexe nos documentos do utilizador): cria um documento temporario, faz contornos
' com 0, +3 e -1 mm e um PDF de teste em %TEMP%, e fecha sem gravar.
Public Function TesteCorte() As String
    Dim d As Document, g As Shape, sr As New ShapeRange, c As Shape, o As String, v As Variant
    Dim x As Double, y As Double, w As Double, h As Double, fic As String
    On Error GoTo Erro
    Set d = CreateDocument
    d.Unit = cdrMillimeter
    sr.Add d.ActiveLayer.CreateEllipse2(60, 60, 30, 20)
    sr.Add d.ActiveLayer.CreateArtisticText(20, 120, "MUTOH")
    sr(2).Text.Story.Size = 60
    Set g = sr.Group
    g.GetBoundingBox x, y, w, h
    o = "objeto " & Format(w, "0.0") & "x" & Format(h, "0.0") & "; "
    For Each v In Array(0, 3, -1)
        Set c = ContornoDe(g, CDbl(v), d.ActiveLayer)
        If c Is Nothing Then
            o = o & "lead " & v & ": FALHOU; "
        Else
            c.GetBoundingBox x, y, w, h
            o = o & "lead " & v & ": " & Format(w, "0.0") & "x" & Format(h, "0.0") & " cor=" & c.Outline.Color.Name & "; "
        End If
    Next v
    g.Delete
    fic = Environ("TEMP") & "\mutoh_teste_corte.pdf"
    PubPDF d, fic
    d.Dirty = False
    d.Close
    TesteCorte = o & "pdf=" & fic
    Exit Function
Erro:
    o = o & "ERRO: " & Err.Description
    On Error Resume Next
    d.Dirty = False
    d.Close
    TesteCorte = o
End Function

' PDF a escala real (1:1) so com as pecas que levam placa: um retangulo pelos limites
' (medida real, sem bleed) por cada peca, com a placa e a medida. Usa uma pagina temporaria.
' Quantas pecas do objeto i vao para o ficheiro de corte dest: CNC e LASER so UMA (Pedro 01/12 17:45: nao repetir
' as quantidades; objetos diferentes vao todos juntos num so plano). CUT: a quantidade toda.
Private Function QtdCorte(ByVal i As Long, ByVal dest As String) As Long
    If dest = "CNC" Or dest = "LASER" Then QtdCorte = 1 Else QtdCorte = QtdDe(i)
    If QtdCorte < 1 Then QtdCorte = 1
End Function

Private Function ExportarPDFPlacas(Optional ByVal dest As String = "CNC") As String
    Const MARG As Double = 20, GAP As Double = 20, LARGMAX As Double = 4500, TOPO As Double = 16
    Dim orig As Document, lyr As Layer, pg As Page, und As cdrUnit, sh As Shape
    Dim i As Long, q As Long, k As Long, n As Long, tot As Long, nPag As Long
    Dim x As Double, y As Double, w As Double, h As Double
    Dim cx As Double, cy As Double, linhaH As Double, maxX As Double, pw As Double, ph As Double
    Dim L As Double, T As Double, nome As String, desk As String, ficheiro As String
    Dim aberto As Boolean, msg As String, rotulo As String
    If mOrig Is Nothing Then Exit Function
    ' 01/12 17:45 (Pedro): CNC e LASER nao seguem a planificacao do print: um so plano com UMA unidade de cada objeto
    If mPlOk And dest <> "CNC" And dest <> "LASER" Then ExportarPDFPlacas = ExportarPDFPlacasPlan(dest): Exit Function   ' mesma planificacao do print
    n = mOrig.Count
    For i = 1 To n
        If EntraCorte(i, dest) Then tot = tot + QtdCorte(i, dest)
    Next i
    If tot = 0 Then Exit Function
    On Error GoTo Erro
    Set orig = ActiveDocument
    und = orig.Unit: orig.Unit = cdrMillimeter
    Dim iw() As Double, ih() As Double, ix() As Double, iy() As Double, ii() As Long, iq() As Long
    Dim cont() As Shape, usado() As Boolean, nCont As Long
    ReDim iw(1 To tot): ReDim ih(1 To tot): ReDim ix(1 To tot): ReDim iy(1 To tot): ReDim ii(1 To tot): ReDim iq(1 To tot)
    ReDim cont(1 To n): ReDim usado(1 To n)

    orig.Pages(orig.Pages.Count).Activate
    orig.BeginCommandGroup "Easy Print placas"
    aberto = True
    Set pg = orig.AddPagesEx(1, 1000, 1000)
    pg.Activate
    Set lyr = pg.ActiveLayer
    ' contornos pela forma (os que tem "Contorno" escolhido)
    For i = 1 To n
        If EntraCorte(i, dest) And CorteDe(i) = "C" Then
            Set cont(i) = ContornoReal(i, mOrig(i), LeadDe(i), lyr, TraceTolDe(i))
            If Not cont(i) Is Nothing Then nCont = nCont + 1
        End If
    Next i

    cx = MARG: cy = TOPO
    For i = 1 To n
        If EntraCorte(i, dest) Then
            If cont(i) Is Nothing Then
                mOrig(i).GetBoundingBox x, y, w, h, False
            Else
                cont(i).GetBoundingBox x, y, w, h, False
            End If
            For q = 1 To QtdCorte(i, dest)
                If cx > MARG And cx + w > LARGMAX Then cx = MARG: cy = cy + linhaH + GAP: linhaH = 0
                k = k + 1
                iw(k) = w: ih(k) = h: ix(k) = cx: iy(k) = cy: ii(k) = i: iq(k) = q
                cx = cx + w + GAP
                If h > linhaH Then linhaH = h
                If cx - GAP > maxX Then maxX = cx - GAP
            Next q
        End If
    Next i
    pw = maxX + MARG: If pw < 170 Then pw = 170
    ph = cy + linhaH + MARG

    nome = orig.Name
    If InStrRev(nome, ".") > 0 Then nome = Left$(nome, InStrRev(nome, ".") - 1)
    desk = PastaCliente()
    ficheiro = desk & "\" & NomeBase() & "_" & IIf(dest = "PLOT", "CUT", dest) & ".pdf"
    If dest = "CNC" Or dest = "LASER" Then ficheiro = DestinoCorte(desk, ficheiro)

    pg.SetSize pw, ph
    L = pg.LeftX: T = pg.TopY
    ' ficheiro de corte (CNC / CUT / LASER): so linhas, sem texto nem descricoes
    For k = 1 To tot
        If cont(ii(k)) Is Nothing Then
            Set sh = lyr.CreateRectangle(L + ix(k), T - iy(k), L + ix(k) + iw(k), T - iy(k) - ih(k))
        Else
            ' a primeira copia usa o contorno feito; as outras sao duplicados
            If usado(ii(k)) Then Set sh = cont(ii(k)).Duplicate Else Set sh = cont(ii(k)): usado(ii(k)) = True
            sh.GetBoundingBox x, y, w, h, False
            sh.Move (L + ix(k)) - x, (T - iy(k)) - (y + h)
        End If
        LinhaCorte sh
    Next k
    orig.EndCommandGroup
    aberto = False

    nPag = orig.Pages.Count
    With orig.PDFSettings
        .PublishRange = pdfPageRange
        .PageRange = CStr(nPag)
    End With
    QualidadeMaxima
    Dim escP As Long
    ' Pedro 01/12 19:48: o ficheiro de corte (CUT / CNC / LASER, placas) fica SEMPRE no tamanho real - so a imagem (print) leva escala
    PubPDF orig, ficheiro: escP = 1
    On Error Resume Next
    pg.Name = "Corte " & IIf(dest = "PLOT", "CUT", dest)
    On Error GoTo Erro
    orig.Unit = und
    ExportarPDFPlacas = vbCrLf & vbCrLf & IIf(dest = "CNC", "CNC (placas, " & TxtEscala(escP) & "): ", IIf(dest = "PLOT", "CUT", dest) & " (corte por contorno, " & TxtEscala(escP) & "): ") & ficheiro
    Exit Function
Erro:
    msg = Err.Description
    On Error Resume Next
    If aberto Then
        orig.EndCommandGroup
        orig.Undo
    End If
    orig.Unit = und
    ExportarPDFPlacas = vbCrLf & vbCrLf & "Não consegui criar o PDF das placas: " & msg
End Function

' Ficheiro de corte com a MESMA planificacao do print: paginas do tamanho dos rolos e cada linha de corte
' no sitio da peca impressa (centrada na peca, a 100 % do tamanho real, sem bleed), rodada como no print.
Private Function ExportarPDFPlacasPlan(ByVal dest As String) As String
    Dim orig As Document, und As cdrUnit, pg As Page, lyr0 As Layer, lyr As Layer, sh As Shape, lcO As Shape
    Dim i As Long, r As Long, k As Long, n As Long, tot As Long, nNovas As Long, nPag As Long, k0 As Long
    Dim x As Double, y As Double, w As Double, h As Double, cx As Double, cy As Double, t As Double
    Dim cont() As Shape, usado() As Boolean, pgs() As Page
    Dim ofx() As Double, ofy() As Double, ddx As Double, ddy As Double
    Dim ficheiro As String, msg As String, aberto As Boolean, tem As Boolean
    Dim objFeito() As Boolean, novo As Boolean
    If mOrig Is Nothing Then Exit Function
    n = mOrig.Count
    For i = 1 To n
        If EntraCorte(i, dest) Then tot = tot + QtdDe(i)
    Next i
    If tot = 0 Then Exit Function
    On Error GoTo Erro
    Set orig = ActiveDocument
    und = orig.Unit: orig.Unit = cdrMillimeter
    ReDim cont(1 To n): ReDim usado(1 To n): ReDim pgs(1 To mPlNPag + 1): ReDim ofx(1 To n): ReDim ofy(1 To n): ReDim objFeito(1 To n)
    orig.Pages(orig.Pages.Count).Activate
    orig.BeginCommandGroup "Easy Print placas"
    aberto = True
    ' uma pagina por plano (mesmo tamanho do print, tamanho real) que tenha pecas para este ficheiro.
    ' 01/12 21:50 (Pedro: "havia 2 com cut e so apareceu um"): desde as 17:03 cada objeto tem o SEU plano, por isso o
    ' ficheiro de corte leva o primeiro plano de CADA objeto (os planos repetidos do mesmo objeto o RIP/Graphtec repete).
    For k = 1 To mPlNPag
        If mPlPgW(k) > 0 Then
            novo = False
            For r = 1 To mPlN
                If mPlPg(r) = k Then
                    If EntraCorte(mPlObj(r), dest) Then
                        If Not objFeito(mPlObj(r)) Then novo = True
                    End If
                End If
            Next r
            If novo Then
                For r = 1 To mPlN
                    If mPlPg(r) = k Then
                        If EntraCorte(mPlObj(r), dest) Then objFeito(mPlObj(r)) = True
                    End If
                Next r
                Set pgs(k) = orig.AddPagesEx(1, mPlPgW(k), mPlPgH(k))
                nNovas = nNovas + 1
                If k0 = 0 Then k0 = k
            End If
        End If
    Next k
    If k0 = 0 Then GoTo Fim
    pgs(k0).Activate
    Set lyr0 = pgs(k0).ActiveLayer
    ' contornos pela forma (os que tem "Contorno" escolhido), ao tamanho real
    For i = 1 To n
        If EntraCorte(i, dest) And CorteDe(i) = "C" And Not TemLinhaCorte(mOrig(i)) Then   ' ficheiro com corte proprio: usa-o, nao calcula outro
            Set cont(i) = ContornoObj(i, mOrig(i), LeadDe(i) / FatorMed(i), lyr0, TraceTolDe(i))
            If Not cont(i) Is Nothing Then OfsContorno cont(i), mOrig(i), ofx(i), ofy(i), FatorX(i), FatorY(i)
        End If
    Next i
    ' cada linha de corte no centro da peca impressa
    For r = 1 To mPlN
        i = mPlObj(r)
        tem = False
        If EntraCorte(i, dest) Then tem = Not (pgs(mPlPg(r)) Is Nothing)
        If tem Then
            Set pg = pgs(mPlPg(r))
            pg.Activate
            Set lyr = pg.ActiveLayer
            cx = pg.LeftX + mPlCx(r): cy = pg.TopY - mPlCy(r)
            If cont(i) Is Nothing Then
                ' se o ficheiro ja tem a sua linha de corte, o retangulo tem a medida DESSA linha (e nao a da imagem, que e maior)
                Set lcO = Nothing
                Set lcO = MaiorLinhaCorte(mOrig(i))
                If lcO Is Nothing Then mOrig(i).GetBoundingBox x, y, w, h, False Else lcO.GetBoundingBox x, y, w, h, False
                If mPlRot(r) Then t = w: w = h: h = t
                Set sh = lyr.CreateRectangle(cx - w / 2, cy + h / 2, cx + w / 2, cy - h / 2)
            Else
                If usado(i) Then Set sh = cont(i).Duplicate Else Set sh = cont(i): usado(i) = True
                sh.MoveToLayer lyr
                If mPlRot(r) Then sh.Rotate 90
                sh.GetBoundingBox x, y, w, h, False
                ddx = ofx(i): ddy = ofy(i)
                If mPlRot(r) Then t = ddx: ddx = -ddy: ddy = t
                sh.Move cx + ddx - (x + w / 2), cy + ddy - (y + h / 2)
            End If
            LinhaCorte sh
        End If
    Next r
Fim:
    orig.EndCommandGroup
    aberto = False
    If k0 = 0 Then orig.Unit = und: Exit Function
    nPag = orig.Pages.Count
    ficheiro = PastaCliente() & "\" & NomeBase() & "_" & IIf(dest = "PLOT", "CUT", dest) & ".pdf"
    If dest = "CNC" Or dest = "LASER" Then ficheiro = DestinoCorte(PastaCliente(), ficheiro)
    With orig.PDFSettings
        .PublishRange = pdfPageRange
        .PageRange = IIf(nNovas > 1, CStr(nPag - nNovas + 1) & "-" & CStr(nPag), CStr(nPag))
    End With
    QualidadeMaxima
    Dim escC As Long
    ' Pedro 01/12 19:48: o ficheiro de corte (CUT / CNC / LASER, placas) fica SEMPRE no tamanho real - so a imagem (print) leva escala
    PubPDF orig, ficheiro: escC = 1
    ' as paginas de corte ficam no documento, a seguir ao(s) rolo(s) do print
    For k = 1 To mPlNPag
        If Not pgs(k) Is Nothing Then
            On Error Resume Next
            pgs(k).Name = "Corte " & IIf(dest = "PLOT", "CUT", dest) & IIf(nNovas > 1, " - plano " & k, "")
            On Error GoTo Erro
        End If
    Next k
    orig.Unit = und
    ExportarPDFPlacasPlan = vbCrLf & vbCrLf & IIf(dest = "CNC", "CNC (placas, " & TxtEscala(escC) & ", mesma planificação do print): ", IIf(dest = "PLOT", "CUT", dest) & " (corte por contorno, " & TxtEscala(escC) & ", mesma planificação do print): ") & ficheiro
    Exit Function
Erro:
    msg = Err.Description
    On Error Resume Next
    If aberto Then
        orig.EndCommandGroup
        orig.Undo
    End If
    orig.Unit = und
    ExportarPDFPlacasPlan = vbCrLf & vbCrLf & "Não consegui criar o PDF das placas: " & msg
End Function

' Barra de titulo azul com letras brancas (Windows 11). Noutras versoes nao faz nada.
Public Sub BarraAzul(ByVal titulo As String)
    Dim h As LongPtr, cor As Long, txt As Long
    On Error Resume Next
    h = FindWindowA(vbNullString, titulo)
    BarraLog "BarraAzul h=" & h & " titulo=" & Len(titulo)
    If h = 0 Then Exit Sub
    cor = &HC7FF&: txt = &H0&             ' amarelo do logo Easy Print; texto do titulo a preto
    DwmSetWindowAttribute h, 35, cor, 4      ' DWMWA_CAPTION_COLOR
    DwmSetWindowAttribute h, 34, &HFFFFFFFE, 4      ' DWMWA_BORDER_COLOR = nenhuma
    DwmSetWindowAttribute h, 36, txt, 4      ' DWMWA_TEXT_COLOR
End Sub

' ---------------------------------------------------------------------------
' Barra de titulo PROPRIA (todas as janelas): azul, titulo em negrito e branco ao meio, cruz branca.
' A barra do Windows fica escondida (recortada) e esta faixa fica no sitio dela.
' BarraCriar: cria a faixa (e, se deslocar=True, desce o conteudo da janela para lhe dar espaco).
Public Function BarraH() As Single
    BarraH = 34
End Function

' altura da barra azul em unidades da janela: o Bleed e os Servicos estao mais reduzidos que o menu, por isso a barra e maior para parecer igual
Public Function BarraHF(ByVal frm As Object) As Single
    If frm.Name = "frmObra" Then
        If EditarModo Then BarraHF = 20 Else BarraHF = 34      ' quadrado de editar: faixa amarela bem mais pequena
    Else
        BarraHF = 46
    End If
End Function

Public Sub BarraCriar(ByVal frm As Object, ByVal titulo As String, ByVal deslocar As Boolean, ByVal zoomBase As Double)
    Dim c As Object, lf As Object, lb As Object, lx As Object, j As Object, w As Single, k As Double
    On Error GoTo Fim
    On Error Resume Next
    Set j = frm.Controls("tit_barra")
    On Error GoTo Fim
    If Not j Is Nothing Then Exit Sub                      ' ja criada nesta janela
    If frm.Zoom < 1 Then Exit Sub
    w = frm.InsideWidth
    BarraLog "BarraCriar " & frm.Name & " W=" & frm.Width & " IW=" & frm.InsideWidth & " Z=" & frm.Zoom & " H=" & frm.Height & " IH=" & frm.InsideHeight
    If w < 100 Then Exit Sub
    k = 1
    If zoomBase > 0 Then k = frm.Zoom / zoomBase
    If deslocar Then
        For Each c In frm.Controls
            If c.Parent.Name = frm.Name Then c.Top = c.Top + BarraHF(frm)
        Next
    End If
    Set lf = frm.Controls.Add("Forms.Label.1", "tit_fundo", True)
    With lf
        .Left = -6: .Top = -6: .Width = w * 2 + 40: .Height = BarraHF(frm) + 6   ' passa um pouco para fora: nunca fica uma tira branca em cima/a direita (01/12)
        .BackStyle = 1: .BackColor = &HC7FF&: .BorderStyle = 0: .SpecialEffect = 0
        .Caption = ""
    End With
    lf.ZOrder 0
    Set lb = frm.Controls.Add("Forms.Label.1", "tit_barra", True)
    With lb
        .Left = 0: .Top = 7 * BarraHF(frm) / 34: .Width = w: .Height = 22 * BarraHF(frm) / 34
        .BackStyle = 0: .ForeColor = &H0&: .Caption = titulo
        .Font.Name = "Segoe UI Black": .Font.Size = 13 * BarraHF(frm) / 34: .Font.Bold = True
        .TextAlign = 2: .WordWrap = False
    End With
    lb.ZOrder 0
    Set lx = frm.Controls.Add("Forms.Label.1", "tit_x", True)
    With lx
        .Left = w - 36 * BarraHF(frm) / 34: .Top = 6 * BarraHF(frm) / 34: .Width = 32 * BarraHF(frm) / 34: .Height = 24 * BarraHF(frm) / 34
        .BackStyle = 0: .ForeColor = &H0&: .Caption = ChrW(&H2715)
        .Font.Name = "Segoe UI Symbol": .Font.Size = 14 * BarraHF(frm) / 34: .Font.Bold = True
        .TextAlign = 2
        .ControlTipText = "Fechar"
    End With
    lx.ZOrder 0
Fim:
End Sub

Public Function NumeroServico() As String
    NumeroServico = mNumero
End Function

' Numero do servico na barra amarela, a esquerda da cruz (um pouco afastado dela)
Public Sub BarraNumero(ByVal frm As Object, ByVal txt As String)
    Dim lb As Object, lx As Object, f As Single
    On Error Resume Next
    If Len(txt) = 0 Then Exit Sub
    Set lx = frm.Controls("tit_x")
    If lx Is Nothing Then Exit Sub
    Set lb = frm.Controls("tit_num")
    If Not lb Is Nothing Then lb.Caption = txt: Exit Sub
    f = BarraHF(frm) / 34
    Set lb = frm.Controls.Add("Forms.Label.1", "tit_num", True)
    lb.Width = 110 * f: lb.Height = 22 * f
    lb.Left = lx.Left - 18 * f - lb.Width: lb.Top = 7 * f
    lb.BackStyle = 0: lb.ForeColor = &H0&: lb.Caption = txt
    lb.Font.Name = "Segoe UI Black": lb.Font.Size = 12 * f: lb.Font.Bold = True
    lb.TextAlign = 3: lb.WordWrap = False
    lb.ZOrder 0
End Sub

' BarraCortar: esconde a barra do Windows (recorta a janela) -- chamar no fim, depois de acertar o tamanho
Public Sub BarraCortar(ByVal frm As Object)
    Dim h As LongPtr, rw As RECT, rc As RECT, pt As PT_BP, rg As LongPtr
    Dim bx As Long, ty As Long, bb As Long, ww As Long, hh As Long, j As Object
    On Error GoTo Fim
    On Error Resume Next
    Set j = frm.Controls("tit_barra")
    On Error GoTo Fim
    If j Is Nothing Then Exit Sub
    h = FindWindowA(vbNullString, frm.Caption)
    If h = 0 Then Exit Sub
    GetWindowRect h, rw
    GetClientRect h, rc
    pt.X = 0: pt.Y = 0
    ClientToScreen h, pt
    bx = pt.X - rw.Left: ty = pt.Y - rw.Top
    ww = rw.Right - rw.Left: hh = rw.Bottom - rw.Top
    bb = hh - (ty + rc.Bottom)
    BarraLog frm.Name & " rw=" & rw.Left & "," & rw.Top & "," & rw.Right & "," & rw.Bottom & " rc=" & rc.Left & "," & rc.Top & "," & rc.Right & "," & rc.Bottom & " pt=" & pt.X & "," & pt.Y & " bx=" & bx & " ty=" & ty & " bb=" & bb & " W=" & frm.Width & " H=" & frm.Height & " IW=" & frm.InsideWidth & " IH=" & frm.InsideHeight & " Z=" & frm.Zoom
    If ty < 4 Then Exit Sub                                ' nao ha barra do Windows para esconder
    Dim rr As Long, st As LongPtr
    st = GetWindowLongPtrA(h, -16)
    st = st And Not &HC40000                               ' tira WS_CAPTION e moldura de redimensionar
    SetWindowLongPtrA h, -16, st
    st = GetWindowLongPtrA(h, -20)                         ' estilo estendido: tira a moldura clara a volta (DLGMODALFRAME, WINDOWEDGE,
    SetWindowLongPtrA h, -20, st And Not &H20301           ' CLIENTEDGE, STATICEDGE) - era a tira branca a volta das janelas (01/12)
    SetWindowPos h, 0, rw.Left + bx, rw.Top + ty, rc.Right, rc.Bottom, &H24 Or &H20     ' NOZORDER|NOACTIVATE|FRAMECHANGED
    CantosEasy h, rc.Right, rc.Bottom
    BarraLog "  rg=" & rg & " ret=" & rr & " err=" & Err.LastDllError & " h=" & h
Fim:
End Sub

Private Sub BarraLog(ByVal s As String)
    ' (diagnostico desligado)
End Sub

' 08/12 15:01 (crash 0xC0000409 outra vez, mesmo sem DoEvents no Trace): o dump 7940 mostra o VBA a deixar o Windows
' tratar mensagens e o Corel a PINTAR as janelas (CRLFRMWK WindowPainter) com as paginas enormes a escala. Agora, enquanto
' faz os planos e os cortes, a janela do Corel fica CONGELADA (WM_SETREDRAW = 0): o Windows nao pinta nada nela nem nas
' janelas de dentro (dockers, paginas). No fim volta a desenhar tudo uma vez.
Private Sub SemPintarTudo(ByVal parar As Boolean)
    Dim h As LongPtr
    On Error Resume Next
    TraceContorno.SemPintar = parar
    h = Application.AppWindow.Handle
    If h = 0 Then Exit Sub
    If parar Then
        If mEcraParado Then Exit Sub
        SendMessageA h, &HB, 0, 0                 ' WM_SETREDRAW FALSE
        mEcraParado = True
        LogServico "ecra do Corel congelado (planos e cortes)"
    Else
        If Not mEcraParado Then Exit Sub
        SendMessageA h, &HB, 1, 0                 ' WM_SETREDRAW TRUE
        RedrawWindowJ h, 0, 0, &H485              ' RDW_INVALIDATE + RDW_ERASE + RDW_ALLCHILDREN + RDW_FRAME
        mEcraParado = False
        LogServico "ecra do Corel descongelado"
    End If
End Sub

' Poe o Corel a frente (e com o teclado): sem isto o SendKeys ia para a janela da macro e as teclas do Corel (F10, etc.) nao funcionavam
Public Sub FocoCorel()
    Dim h As LongPtr
    On Error Resume Next
    h = Application.AppWindow.Handle
    If h = 0 Then Exit Sub
    SetForegroundWindowJ h
    DoEvents
End Sub

Public Sub BarraArrastar(ByVal frm As Object)
    Dim h As LongPtr
    On Error Resume Next
    h = FindWindowA(vbNullString, frm.Caption)
    If h = 0 Then Exit Sub
    ReleaseCapture
    SendMessageA h, &HA1, 2, 0                             ' WM_NCLBUTTONDOWN, HTCAPTION: arrasta a janela
End Sub

Public Sub BarraFechar(ByVal frm As Object)
    Dim h As LongPtr
    On Error Resume Next
    h = FindWindowA(vbNullString, frm.Caption)
    If h = 0 Then Exit Sub
    PostMessageA h, &H10, 0, 0                             ' WM_CLOSE (igual a carregar na cruz)
End Sub

' Procura neste PC o desenho (.cdr) de uma ficha. A ficha pode ter sido criada noutro PC, onde o Ambiente de Trabalho
' tem outro nome (Ambiente de Trabalho / Desktop) ou o utilizador e outro. Devolve o caminho que existe, ou "" se nao encontrar.
Private Function LocalizarDesenho(ByVal ficheiro As String) As String
    Dim nome As String, u As String, i As Long, j As Long, k As Long, t As String, par As Variant, cand As Collection, c As Variant
    Dim bases As Variant, b As Variant, subs As Collection, s1 As String, sf As Variant, trocas As Variant
    On Error Resume Next
    If Len(Dir(ficheiro)) > 0 Then LocalizarDesenho = ficheiro: Exit Function
    nome = Mid$(ficheiro, InStrRev(ficheiro, "\") + 1)
    If Len(nome) = 0 Then Exit Function
    u = Environ("USERPROFILE")
    ' 1) o mesmo caminho a partir do utilizador deste PC, e com os nomes das pastas trocados (PT <-> EN)
    Set cand = New Collection
    cand.Add ficheiro
    i = InStr(1, ficheiro, "\OneDrive\", vbTextCompare)
    If i > 0 Then cand.Add u & Mid$(ficheiro, i)
    j = InStr(1, ficheiro, "\Users\", vbTextCompare)
    If j > 0 Then
        k = InStr(j + 7, ficheiro, "\")
        If k > 0 Then cand.Add u & Mid$(ficheiro, k)
    End If
    trocas = Array(Array("\Ambiente de Trabalho\", "\Desktop\"), Array("\Desktop\", "\Ambiente de Trabalho\"), Array("\Documentos\", "\Documents\"), Array("\Documents\", "\Documentos\"), Array("\Transfer" & ChrW(234) & "ncias\", "\Downloads\"), Array("\Downloads\", "\Transfer" & ChrW(234) & "ncias\"))
    For Each c In cand
        If Len(Dir(CStr(c))) > 0 Then LocalizarDesenho = CStr(c): Exit Function
        For Each par In trocas
            If InStr(1, CStr(c), par(0), vbTextCompare) > 0 Then
                t = Replace(CStr(c), par(0), par(1), 1, -1, vbTextCompare)
                If Len(Dir(t)) > 0 Then LocalizarDesenho = t: Exit Function
            End If
        Next par
    Next c
    ' 2) pelo nome do ficheiro, nas pastas habituais deste PC (e um nivel de subpastas)
    bases = Array(u & "\OneDrive\Desktop\", u & "\OneDrive\Ambiente de Trabalho\", u & "\Desktop\", u & "\Ambiente de Trabalho\", u & "\OneDrive\Documents\", u & "\OneDrive\Documentos\", u & "\Documents\", u & "\Documentos\")
    For Each b In bases
        If Len(Dir(CStr(b) & nome)) > 0 Then LocalizarDesenho = CStr(b) & nome: Exit Function
    Next b
    For Each b In bases
        Set subs = New Collection
        s1 = Dir(CStr(b), vbDirectory)
        Do While Len(s1) > 0
            If s1 <> "." And s1 <> ".." Then
                If (GetAttr(CStr(b) & s1) And vbDirectory) = vbDirectory Then subs.Add s1
            End If
            s1 = Dir()
        Loop
        For Each sf In subs
            If Len(Dir(CStr(b) & CStr(sf) & "\" & nome)) > 0 Then LocalizarDesenho = CStr(b) & CStr(sf) & "\" & nome: Exit Function
        Next sf
    Next b
End Function

' Pasta de dados e instalacao do plugin: OneDrive\Claude Point Pear (igual em todos os PCs); nunca usa C:\MUTOH
Private Function PB() As String
    If Len(Dir("C:\EASY\Dados\", vbDirectory)) > 0 Then PB = "C:\EASY\Dados": Exit Function   ' arrumacao C:\EASY (PCs de desenvolvimento e PRODUCAO)
    Dim p As String
    Dim pbU As String, pbO As String, pbD As String, pbN As New Collection, pbK As Variant
    pbU = Environ("USERPROFILE")
    p = pbU & "\OneDrive\Claude Point Pear"
    On Error Resume Next
    ' se o OneDrive deste PC tiver outro nome (ex.: "OneDrive - Empresa"), procura la a pasta Claude Point Pear
    If Len(Dir(p, vbDirectory)) = 0 Then
        pbO = Environ("OneDrive")
        If Len(pbO) > 0 Then
            If Len(Dir(pbO & "\Claude Point Pear", vbDirectory)) > 0 Then p = pbO & "\Claude Point Pear"
        End If
    End If
    If Len(Dir(p, vbDirectory)) = 0 Then
        pbD = Dir(pbU & "\OneDrive*", vbDirectory)
        Do While Len(pbD) > 0
            pbN.Add pbD
            pbD = Dir()
        Loop
        For Each pbK In pbN
            If Len(Dir(pbU & "\" & pbK & "\Claude Point Pear", vbDirectory)) > 0 Then p = pbU & "\" & pbK & "\Claude Point Pear": Exit For
        Next
    End If
    On Error GoTo 0
    PB = p
End Function
' versao 2026-11-21 editor partilhado
' Easy Print: corte alinhado com a imagem (offset do contorno)

' atualizacao forcada 22:30 (instalar frmBoasVindas)
' verde sempre 23:40
' pdf local+copia 23:55
' previews na lista de fichas 00:10
' pasta acessivel 00:25

' ---------- Impressao por objeto (janela Objeto) ----------
Private Sub PorImp(ByVal i As Long, ByVal vin As String, ByVal lam As String)
    On Error Resume Next
    mVin(i) = vin: mLam(i) = lam
End Sub
Private Function VinDe(ByVal i As Long) As String
    On Error Resume Next
    VinDe = mVin(i)
End Function
Private Function LamDe(ByVal i As Long) As String
    On Error Resume Next
    LamDe = mLam(i)
End Function

' ---------- Materiais do trabalho (um plano e um PDF para cada tipo de material) ----------
' Chave do material do objeto: vinil + laminacao. Objetos com a mesma chave vao nos mesmos planos.
Private Function MatChave(ByVal o As Long) As String
    On Error Resume Next
    MatChave = LCase$(Trim$(VinDe(o))) & "|" & LCase$(Trim$(LamDe(o)))
End Function

' Nome do material para mostrar: "VINIL POLIMERICO + LAM. MATE", "LONA (VULCANIZADA)", "TECIDO"...
Private Function MatNome(ByVal o As Long) As String
    Dim v As String, l As String, t As String
    On Error Resume Next
    v = Trim$(VinDe(o)): l = Trim$(LamDe(o))
    If Len(v) = 0 Then
        t = "SEM MATERIAL"
    ElseIf LCase$(v) Like "lona*" Or LCase$(v) = "tecido" Or LCase$(v) Like "roll*" Then
        t = UCase$(v)
    Else
        t = "VINIL " & UCase$(v)
    End If
    If Len(l) > 0 Then t = t & " + LAM. " & UCase$(l)
    MatNome = t
End Function

' Indice do material do objeto (1, 2, 3...): materiais iguais tem o mesmo indice.
' A lista faz-se pela ordem em que os materiais aparecem (mMatN volta a 0 no inicio de cada trabalho).
Private Function MatIdx(ByVal o As Long) As Long
    Dim i As Long, ch As String
    On Error Resume Next
    MatIdx = 1
    If o < 1 Then Exit Function
    ch = MatChave(o)
    For i = 1 To mMatN
        If mMatK(i) = ch Then MatIdx = i: Exit Function
    Next i
    If mMatN >= 24 Then MatIdx = 1: Exit Function
    If mMatN = 0 Then ReDim mMatK(1 To 24): ReDim mMatNm(1 To 24)
    mMatN = mMatN + 1
    mMatK(mMatN) = ch: mMatNm(mMatN) = MatNome(o)
    MatIdx = mMatN
End Function

' Material da pagina do Corel (a pagina 2 e o primeiro plano): pelo objeto que esta na pagina
Private Function MatDaPagina(ByVal i As Long) As Long
    Dim o As Long
    On Error Resume Next
    o = ObjDaPagina(i)
    If o > 0 Then MatDaPagina = MatIdx(o)
End Function

' Preview do plano da pagina i (com varios planos, cada um tem o seu)
Private Function PrevDaPagina(ByVal i As Long) As String
    On Error Resume Next
    If i >= 2 Then If mPrevPagN >= i - 1 Then PrevDaPagina = mPrevPag(i - 1)
    If Len(PrevDaPagina) = 0 Then PrevDaPagina = mPrev
End Function

' Depois de planificar: planos, comprimento, largura e preview de CADA material
' (a janela SERVICOS mostra um bloco por material)
Private Sub CalcularMateriais()
    Dim i As Long, g As Long, o As Long, und As cdrUnit, rp As Long, hp As Double, wp As Double
    Dim lst() As String, nImg() As Long, pv As String, r As Long, pj As String
    On Error Resume Next
    mPgN = 0
    If mMatN < 1 Then Exit Sub
    ReDim mPgObj(1 To ActiveDocument.Pages.Count): ReDim mPgRep(1 To ActiveDocument.Pages.Count): ReDim mPgW(1 To ActiveDocument.Pages.Count)
    ReDim mPgH(1 To ActiveDocument.Pages.Count): ReDim mPgPrev(1 To ActiveDocument.Pages.Count): ReDim mPgMat(1 To ActiveDocument.Pages.Count): ReDim mPgPl(1 To ActiveDocument.Pages.Count)
    ReDim mMatPl(1 To mMatN): ReDim mMatComp(1 To mMatN): ReDim mMatLarg(1 To mMatN): ReDim mMatPrev(1 To mMatN)
    ReDim lst(1 To mMatN): ReDim nImg(1 To mMatN)
    und = ActiveDocument.Unit: ActiveDocument.Unit = cdrMillimeter
    For i = 2 To ActiveDocument.Pages.Count
        o = ObjDaPagina(i)
        If o > 0 Then
            g = MatIdx(o)
            rp = PlanosDe(o): If rp < 1 Then rp = 1
            wp = ActiveDocument.Pages(i).SizeWidth * EscalaNasc(ActiveDocument.Pages(i)) / 1000
            hp = ActiveDocument.Pages(i).SizeHeight * EscalaNasc(ActiveDocument.Pages(i)) / 1000
            mMatPl(g) = mMatPl(g) + rp
            mMatComp(g) = mMatComp(g) + hp * rp
            If wp > mMatLarg(g) Then mMatLarg(g) = wp
            If Len(mMatPrev(g)) = 0 Then mMatPrev(g) = PrevDaPagina(i)
            mPgN = mPgN + 1
            mPgObj(mPgN) = o: mPgRep(mPgN) = rp: mPgW(mPgN) = wp: mPgH(mPgN) = hp: mPgMat(mPgN) = mMatNm(g)
            mPgPrev(mPgN) = PrevDaPagina(i)
            mPgPl(mPgN) = PlacaDoPlano(mPgN)      ' calculado ja aqui (nunca com a janela aberta)
            If hp > 2 * wp Then mPgPrev(mPgN) = ImagemDeitada(mPgPrev(mPgN), "mutoh_pl" & mPgN)   ' plano comprido: preview deitado (largo)
            ' 01/12 (Pedro): o preview do material mostra cada plano diferente UMA vez, um por baixo do outro
            ' (uma imagem por pagina, sem repetir pelas copias; no maximo 30 imagens)
            pv = PrevDaPagina(i)
            If Len(pv) > 0 Then
                If Len(Dir(pv)) > 0 Then
                    If nImg(g) < 30 Then lst(g) = lst(g) & IIf(Len(lst(g)) > 0, ",", "") & "'" & pv & "'": nImg(g) = nImg(g) + 1
                End If
            End If
        End If
    Next i
    ActiveDocument.Unit = und
    For g = 1 To mMatN
        If nImg(g) >= 2 Then
            pj = JuntarImagens(lst(g), "mutoh_mat" & g)
            If Len(pj) > 0 Then mMatPrev(g) = pj
            LogServico "preview do material " & g & ": " & nImg(g) & " planos diferentes juntos" & IIf(Len(pj) = 0, " (FALHOU, fica so o 1.o)", "")
        End If
    Next g
End Sub

' Junta varias imagens (lista "'a.jpg','b.jpg'") numa so, umas por baixo das outras. Devolve "" se falhar.
Private Function JuntarImagens(ByVal lista As String, ByVal nome As String) As String
    Dim outp As String, ps As String
    On Error GoTo Fim
    outp = Environ("TEMP") & "\" & nome & "_" & Format(Now, "hhnnss") & ".jpg"
    ps = "Add-Type -AssemblyName System.Drawing; $f=@(" & lista & "); $im=@($f | ForEach-Object { [Drawing.Image]::FromFile($_) }); " & _
         "$g=24; $w=($im | Measure-Object -Property Width -Maximum).Maximum; $h=($im | Measure-Object -Property Height -Sum).Sum + $g*($im.Count-1); " & _
         "$b=New-Object Drawing.Bitmap ([int]$w),([int]$h); $gr=[Drawing.Graphics]::FromImage($b); $gr.Clear([Drawing.Color]::White); $y=0; " & _
         "foreach($i in $im){ $gr.DrawImage($i,[int](($w-$i.Width)/2),[int]$y,$i.Width,$i.Height); $y+=$i.Height+$g }; " & _
         "$b.Save('" & outp & "',[Drawing.Imaging.ImageFormat]::Jpeg); $gr.Dispose(); $b.Dispose(); $im | ForEach-Object { $_.Dispose() }"
    CreateObject("WScript.Shell").Run "powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -Command """ & ps & """", 0, True
    If Len(Dir(outp)) > 0 Then JuntarImagens = outp
Fim:
End Function

' Imagem do plano comprido deitada (rodada 90 graus no sentido do relogio; 270 ficava de pernas para o ar - Pedro 06/12) para caber no preview largo. Se ja for larga ou falhar: a mesma.
Private Function ImagemDeitada(ByVal f As String, ByVal nome As String) As String
    Dim outp As String, ps As String
    On Error GoTo Fim
    ImagemDeitada = f
    If Len(f) = 0 Then Exit Function
    If Len(Dir(f)) = 0 Then Exit Function
    outp = Environ("TEMP") & "\" & nome & "_" & Format(Now, "hhnnss") & ".jpg"
    ps = "Add-Type -AssemblyName System.Drawing; $i=[Drawing.Image]::FromFile('" & f & "'); " & _
         "if($i.Height -gt $i.Width){ $b=New-Object Drawing.Bitmap $i; $b.RotateFlip([Drawing.RotateFlipType]::Rotate90FlipNone); " & _
         "$b.Save('" & outp & "',[Drawing.Imaging.ImageFormat]::Jpeg); $b.Dispose() }; $i.Dispose()"
    CreateObject("WScript.Shell").Run "powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -Command """ & ps & """", 0, True
    If Len(Dir(outp)) > 0 Then ImagemDeitada = outp
Fim:
End Function

' ---------- Planos (paginas de impressao) para a janela CONCLUSAO: um preview por plano ----------
Public Function NPlanosPag() As Long
    NPlanosPag = mPgN
End Function
Public Function PagNomeI(ByVal j As Long) As String
    On Error Resume Next
    If j < 1 Or j > mPgN Then Exit Function
    PagNomeI = mPgMat(j)
    If mRots(mPgObj(j)) Then PagNomeI = "R" & ChrW(211) & "TULOS " & ChrW(183) & " " & PagNomeI
End Function
Public Function PagRotI(ByVal j As Long) As Boolean
    On Error Resume Next
    If j >= 1 And j <= mPgN Then PagRotI = mRots(mPgObj(j))
End Function
Public Function PagRepI(ByVal j As Long) As Long
    On Error Resume Next
    PagRepI = 1
    If j >= 1 And j <= mPgN Then PagRepI = mPgRep(j)
    If PagRepI < 1 Then PagRepI = 1
End Function
Public Function PagLargI(ByVal j As Long) As Double
    On Error Resume Next
    If j >= 1 And j <= mPgN Then PagLargI = mPgW(j)
End Function
Public Function PagCompI(ByVal j As Long) As Double
    On Error Resume Next
    If j >= 1 And j <= mPgN Then PagCompI = mPgH(j)
End Function
Public Function PagPrevI(ByVal j As Long) As String
    On Error Resume Next
    If j >= 1 And j <= mPgN Then PagPrevI = mPgPrev(j)
End Function
' placa do objeto deste plano e quanto gasta (so no 1.o plano do objeto): "PVC 5 mm: 0,50 m2"; "" = sem placa
Public Function PagPlacaI(ByVal j As Long) As String
    On Error Resume Next
    If j >= 1 And j <= mPgN Then PagPlacaI = mPgPl(j)
End Function
' para a janela CONCLUSAO poder escrever no servico.log (para saber onde parou se o Corel fechar)
Public Sub LogJanela(ByVal t As String)
    LogServico t
End Sub
Private Function PlacaDoPlano(ByVal j As Long) As String
    Dim o As Long, k As Long, x As Double, y As Double, w As Double, h As Double, und As cdrUnit
    On Error Resume Next
    If j < 1 Or j > mPgN Then Exit Function
    o = mPgObj(j)
    If o < 1 Or mOrig Is Nothing Then Exit Function
    If o > mOrig.Count Then Exit Function
    For k = 1 To j - 1
        If mPgObj(k) = o Then Exit Function
    Next k
    If Len(mPlacas(o)) = 0 Then Exit Function
    und = ActiveDocument.Unit: ActiveDocument.Unit = cdrMillimeter
    mOrig(o).GetBoundingBox x, y, w, h, False
    ActiveDocument.Unit = und
    PlacaDoPlano = mPlacas(o) & ": " & Format((w / 1000) * (h / 1000) * QtdDe(o), "0.00") & " m" & ChrW(178)
End Function

Public Function NMateriais() As Long
    NMateriais = mMatN
End Function
Public Function MatNomeI(ByVal g As Long) As String
    On Error Resume Next
    If g >= 1 And g <= mMatN Then MatNomeI = mMatNm(g)
End Function
Public Function MatPlanosI(ByVal g As Long) As Long
    On Error Resume Next
    MatPlanosI = 0
    If g >= 1 And g <= mMatN Then MatPlanosI = mMatPl(g)
    If MatPlanosI < 1 Then MatPlanosI = 1
End Function
Public Function MatCompI(ByVal g As Long) As Double
    On Error Resume Next
    If g >= 1 And g <= mMatN Then MatCompI = mMatComp(g)
End Function
Public Function MatLargI(ByVal g As Long) As Double
    On Error Resume Next
    If g >= 1 And g <= mMatN Then MatLargI = mMatLarg(g)
End Function
Public Function MatPrevI(ByVal g As Long) As String
    On Error Resume Next
    If g >= 1 And g <= mMatN Then MatPrevI = mMatPrev(g)
End Function
Public Function MatM2I(ByVal g As Long) As Double
    On Error Resume Next
    MatM2I = MatCompI(g) * MatLargI(g)
End Function

' Nome do material sem acentos nem espacos, para o nome do ficheiro PDF
Private Function MatFich(ByVal g As Long) As String
    Dim t As String, i As Long, c As String, r As String, ac As String, se As String
    On Error Resume Next
    ac = ChrW(193) & ChrW(192) & ChrW(194) & ChrW(195) & ChrW(201) & ChrW(202) & ChrW(205) & ChrW(211) & ChrW(210) & ChrW(212) & ChrW(213) & ChrW(218) & ChrW(220) & ChrW(199)
    se = "AAAAEEIOOOOUUC"
    t = MatNomeI(g)
    For i = 1 To Len(t)
        c = Mid$(t, i, 1)
        If InStr(ac, c) > 0 Then c = Mid$(se, InStr(ac, c), 1)
        If c Like "[A-Za-z0-9]" Then
            r = r & c
        ElseIf c = " " Or c = "+" Or c = "-" Or c = "." Then
            If Len(r) > 0 Then If Right$(r, 1) <> "_" Then r = r & "_"
        End If
    Next i
    Do While Len(r) > 0 And Right$(r, 1) = "_"
        r = Left$(r, Len(r) - 1)
    Loop
    MatFich = r
End Function
' linhas de materiais da impressao de todos os objetos (sem repetir), no formato da folha antiga:
' "Vinil monomérico", "Vinil transparente (espelhado)", "Laminação brilho"...
Public Function ImpObjetosTxt() As String
    Dim i As Long, n As Long, t As String, ln As String
    On Error Resume Next
    n = 0: n = UBound(mVin)
    Dim v As String, ls As Variant, l1 As Variant
    For i = 1 To n
        v = LCase$(VinDe(i))
        If Len(v) > 0 Then
            If v Like "lona*" Then
                ls = Array("Lonas", IIf(InStr(v, "vulcanizada") > 0, "Lonas vulcanizada", ""), IIf(InStr(v, "ilh") > 0, "Lonas com ilh" & ChrW(243) & "s", ""))
            ElseIf v = "tecido" Then
                ls = Array("Tecido")
            ElseIf v Like "roll*" Then
                ls = Array("Roll-ups")
            Else
                ls = Array("Vinil " & VinDe(i))      ' monomérico, polimérico, cast, fosco, transparente (espelhado), microperfurado
            End If
            For Each l1 In ls
                ln = CStr(l1)
                If Len(ln) > 0 Then If InStr(vbLf & t & vbLf, vbLf & ln & vbLf) = 0 Then t = t & ln & vbLf
            Next l1
        End If
    Next i
    For i = 1 To n
        If Len(LamDe(i)) > 0 Then
            ln = "Lamina" & ChrW(231) & ChrW(227) & "o " & LamDe(i)
            If InStr(vbLf & t & vbLf, vbLf & ln & vbLf) = 0 Then t = t & ln & vbLf
        End If
    Next i
    If Len(t) > 0 Then t = Left$(t, Len(t) - 1)
    ImpObjetosTxt = t
End Function
Private Function JuntarMat(ByVal a As String, ByVal b As String) As String
    Dim ln As Variant, r As String
    ' da janela final so ficam as linhas que nao sao de impressao (essas vem dos objetos)
    For Each ln In Split(a, vbLf)
        If Len(ln) > 0 And Not (ln Like "Vinil*" Or ln Like "Lamina*" Or ln Like "Lonas*" Or ln = "Tecido" Or ln Like "Roll*") Then r = r & ln & vbLf
    Next ln
    If Len(r) > 0 Then a = Left$(r, Len(r) - 1) Else a = ""
    If Len(a) = 0 Then JuntarMat = b: Exit Function
    If Len(b) = 0 Then JuntarMat = a: Exit Function
    JuntarMat = b & vbLf & a
End Function

' Volta a recortar (cantos redondos) uma janela sem barra do Windows depois de ela mudar de tamanho
Public Sub RefazerRegiao(ByVal frm As Object)
    Dim h As LongPtr, rw As RECT
    On Error Resume Next
    h = FindWindowA(vbNullString, frm.Caption)
    If h = 0 Then Exit Sub
    GetWindowRect h, rw
    CantosEasy h, rw.Right - rw.Left, rw.Bottom - rw.Top
End Sub

' CANTOS REDONDOS + SOMBRA de todas as janelas do EASY sem barra do Windows (menu, concluido, rever, objeto...).
' Um so sitio para todas: o Windows 11 arredonda os cantos e poe a sombra (lisos, sem serrilhado). No Windows 10
' (nao ha cantos do Windows) recorta a janela com cantos redondos como antes.
Public Sub CantosEasy(ByVal h As LongPtr, ByVal ww As Long, ByVal hh As Long)
    Dim rg As LongPtr
    On Error Resume Next
    If h = 0 Then Exit Sub
    ' (01/12 04:38: os cantos do proprio Windows 11 NAO pegam nestas janelas sem moldura - ficavam quadradas)
    SetClassLongBP h, -26, GetClassLongBP(h, -26) Or &H20000          ' sombra (CS_DROPSHADOW): segue a forma recortada
    rg = CreateRoundRectRgn(0, 0, ww + 1, hh + 1, 48, 48)              ' cantos redondos sempre
    If rg <> 0 Then SetWindowRgn h, rg, 1
End Sub

' ===================== PAINELIZACAO (12/12, Pedro) =====================
' A janela Objeto guarda em PainelCfg (por objeto: mPnl) como dividir o objeto em paineis. Depois do bleed (para o
' bleed ficar so nas bordas de fora) cada objeto com paineis e cortado em PowerClips com sobreposicao, com as marcas
' escolhidas, e os paineis ficam uns por baixo dos outros num so grupo (assim cabem na largura do rolo).
' cfg = "cols|rows|sob|max|pw|ph|rodar|marcas|guia|linhas|guiaM|num|grande|cor|mascara|modo"

Private Function PnlDe(ByVal i As Long) As String
    On Error Resume Next
    PnlDe = ""
    PnlDe = mPnl(i)
End Function

Private Sub PorPnl(ByVal i As Long, ByVal cfg As String)
    Dim n As Long
    On Error Resume Next
    n = 0: n = UBound(mPnl)
    If n < i Then
        If n = 0 Then ReDim mPnl(1 To i) Else ReDim Preserve mPnl(1 To i)
    End If
    mPnl(i) = cfg
End Sub

' "pos:tamanho;pos:tamanho;..." de uma medida dividida em n paineis com sobreposicao (tam > 0 = paineis desse tamanho)
Public Function PnzFaixas(ByVal total As Double, ByVal n As Long, ByVal sob As Double, ByVal tam As Double) As String
    Dim i As Long, pos As Double, ln As Double, r As String
    If n < 1 Then n = 1
    If tam > sob And tam > 0 Then
        n = -Int(-(total - sob) / (tam - sob)): If n < 1 Then n = 1
        If n > 30 Then n = 30
        For i = 1 To n
            pos = (i - 1) * (tam - sob): ln = tam
            If i = n Then ln = total - pos
            r = r & IIf(i > 1, ";", "") & PnzNum(pos) & ":" & PnzNum(ln)
        Next i
    Else
        ln = (total + (n - 1) * sob) / n
        For i = 1 To n
            pos = (i - 1) * (ln - sob)
            r = r & IIf(i > 1, ";", "") & PnzNum(pos) & ":" & PnzNum(ln)
        Next i
    End If
    PnzFaixas = r
End Function

Private Function PnzNum(ByVal v As Double) As String
    PnzNum = Replace(CStr(Round(v, 3)), ",", ".")
End Function

Private Function PainelizarPecas(ByVal pecas As Collection) As Collection
    Dim res As New Collection, ip As Long, cfg As String, nv As Shape
    For ip = 1 To pecas.Count
        cfg = PnlDe(ip)
        Set nv = Nothing
        If Len(cfg) > 0 Then Set nv = Painelizar(pecas(ip), cfg, ip)
        If nv Is Nothing Then res.Add pecas(ip) Else res.Add nv
    Next ip
    Set PainelizarPecas = res
End Function

Private Sub PnzCorLinha(ByVal sh As Shape, ByVal cor As String, ByVal larg As Double)
    On Error Resume Next
    sh.Outline.SetProperties larg
    Select Case LCase$(cor)
        Case "magenta": sh.Outline.Color.CMYKAssign 0, 100, 0, 0
        Case "cyan": sh.Outline.Color.CMYKAssign 100, 0, 0, 0
        Case "registo": sh.Outline.Color.RegistrationAssign
        Case Else: sh.Outline.Color.CMYKAssign 0, 0, 0, 100
    End Select
End Sub

Private Function Painelizar(ByVal s As Shape, ByVal cfg As String, ByVal idx As Long) As Shape
    Dim p() As String, cols As Long, rows As Long, sob As Double, mx As Double, pw As Double, ph As Double
    Dim rodar As Boolean, marcas As Boolean, guia As Boolean, linhas As Boolean, guiaM As Boolean, numerar As Boolean
    Dim blS As Double, cxL As Double, cxR As Double, cyT As Double, cyB As Double
    Dim mk As Double, cor As String, mask As String, fx() As String, fy() As String, a() As String, b() As String
    Dim x As Double, y As Double, w As Double, h As Double, lyr As Layer
    Dim r As Long, c As Long, k As Long, n As Long, x0 As Double, x1 As Double, yT As Double, yB As Double
    Dim caixaP As Shape, dup As Shape, ln As Shape, tx As Shape, grp As New ShapeRange, todos As New ShapeRange
    Dim pg As Shape, gx As Double, gy As Double, gw As Double, gh As Double, curTop As Double, gap As Double
    Const O As Double = 2
    On Error GoTo Falhou
    p = Split(cfg, "|")
    If UBound(p) < 15 Then Exit Function
    cols = Val(p(0)): rows = Val(p(1)): sob = Val(p(2)): mx = Val(p(3)): pw = Val(p(4)): ph = Val(p(5))
    rodar = (p(6) = "1"): marcas = (p(7) = "1"): guia = (p(8) = "1"): linhas = (p(9) = "1"): guiaM = (p(10) = "1"): numerar = (p(11) = "1")
    If p(12) = "1" Then mk = 15 Else mk = 8       ' 12/12 02:20 (Pedro): grandes 15 mm, pequenas 8 mm
    cor = p(13): mask = p(14)
    blS = 0: If UBound(p) >= 17 Then blS = Val(p(17))      ' 12/12 02:40: bleed no lado da sobreposicao (max 3 mm)
    If blS < 0 Then blS = 0
    If blS > 3 Then blS = 3
    If mx <= 0 Then mx = 1520
    s.GetBoundingBox x, y, w, h, False
    fx = Split(PnzFaixas(w, cols, sob, pw), ";")
    fy = Split(PnzFaixas(h, rows, sob, ph), ";")
    cols = UBound(fx) + 1: rows = UBound(fy) + 1
    n = cols * rows
    If n <= 1 Then Exit Function
    If Len(mask) <> n Then mask = String$(n, "1")
    Set lyr = s.Layer
    gap = 20 + IIf(marcas Or guiaM, O + mk, 0) * 2 + IIf(numerar, 12, 0)
    curTop = y + h
    k = 0
    For r = 1 To rows
        For c = 1 To cols
            k = k + 1
            If Mid$(mask, k, 1) = "1" Then
                a = Split(fx(c - 1), ":"): b = Split(fy(r - 1), ":")
                x0 = x + Val(a(0)): x1 = x0 + Val(a(1))
                yT = y + h - Val(b(0)): yB = yT - Val(b(1))
                Set grp = New ShapeRange
                ' o recorte leva o bleed da sobreposicao (so nos lados que encostam a outro painel); miras/guias ficam no corte
                cxL = x0: cxR = x1: cyT = yT: cyB = yB
                If c > 1 Then cxL = x0 - blS
                If c < cols Then cxR = x1 + blS
                If r > 1 Then cyT = yT + blS
                If r < rows Then cyB = yB - blS
                Set caixaP = lyr.CreateRectangle2(cxL, cyB, cxR - cxL, cyT - cyB)
                caixaP.Fill.ApplyNoFill: caixaP.Outline.SetNoOutline
                Set dup = s.Duplicate(0, 0)
                dup.AddToPowerClip caixaP, cdrFalse
                caixaP.Name = "Painel F" & r & "-C" & c
                If rodar And (k Mod 2 = 0) Then caixaP.Rotate 180
                grp.Add caixaP
                If linhas Then
                    Set ln = lyr.CreateRectangle2(x0, yB, x1 - x0, yT - yB): ln.Fill.ApplyNoFill: PnzCorLinha ln, cor, 0.1: grp.Add ln
                End If
                If marcas Then
                    Set ln = lyr.CreateLineSegment(x0 - O - mk, yT, x0 - O, yT): PnzCorLinha ln, cor, 0.25: grp.Add ln
                    Set ln = lyr.CreateLineSegment(x0, yT + O, x0, yT + O + mk): PnzCorLinha ln, cor, 0.25: grp.Add ln
                    Set ln = lyr.CreateLineSegment(x1 + O, yT, x1 + O + mk, yT): PnzCorLinha ln, cor, 0.25: grp.Add ln
                    Set ln = lyr.CreateLineSegment(x1, yT + O, x1, yT + O + mk): PnzCorLinha ln, cor, 0.25: grp.Add ln
                    Set ln = lyr.CreateLineSegment(x0 - O - mk, yB, x0 - O, yB): PnzCorLinha ln, cor, 0.25: grp.Add ln
                    Set ln = lyr.CreateLineSegment(x0, yB - O, x0, yB - O - mk): PnzCorLinha ln, cor, 0.25: grp.Add ln
                    Set ln = lyr.CreateLineSegment(x1 + O, yB, x1 + O + mk, yB): PnzCorLinha ln, cor, 0.25: grp.Add ln
                    Set ln = lyr.CreateLineSegment(x1, yB - O, x1, yB - O - mk): PnzCorLinha ln, cor, 0.25: grp.Add ln
                End If
                ' guia de sobreposicao: linha fina dentro do painel onde acaba a parte que fica por baixo do vizinho
                If guia And sob > 0 Then
                    If c > 1 Then Set ln = lyr.CreateLineSegment(x0 + sob, yB, x0 + sob, yT): PnzCorLinha ln, cor, 0.1: grp.Add ln
                    If c < cols Then Set ln = lyr.CreateLineSegment(x1 - sob, yB, x1 - sob, yT): PnzCorLinha ln, cor, 0.1: grp.Add ln
                    If r > 1 Then Set ln = lyr.CreateLineSegment(x0, yT - sob, x1, yT - sob): PnzCorLinha ln, cor, 0.1: grp.Add ln
                    If r < rows Then Set ln = lyr.CreateLineSegment(x0, yB + sob, x1, yB + sob): PnzCorLinha ln, cor, 0.1: grp.Add ln
                End If
                ' guia de marcas de sobreposicao: tracos por fora do painel na linha da sobreposicao
                If guiaM And sob > 0 Then
                    If c > 1 Then
                        Set ln = lyr.CreateLineSegment(x0 + sob, yT + O, x0 + sob, yT + O + mk): PnzCorLinha ln, cor, 0.25: grp.Add ln
                        Set ln = lyr.CreateLineSegment(x0 + sob, yB - O, x0 + sob, yB - O - mk): PnzCorLinha ln, cor, 0.25: grp.Add ln
                    End If
                    If c < cols Then
                        Set ln = lyr.CreateLineSegment(x1 - sob, yT + O, x1 - sob, yT + O + mk): PnzCorLinha ln, cor, 0.25: grp.Add ln
                        Set ln = lyr.CreateLineSegment(x1 - sob, yB - O, x1 - sob, yB - O - mk): PnzCorLinha ln, cor, 0.25: grp.Add ln
                    End If
                    If r > 1 Then
                        Set ln = lyr.CreateLineSegment(x0 - O, yT - sob, x0 - O - mk, yT - sob): PnzCorLinha ln, cor, 0.25: grp.Add ln
                        Set ln = lyr.CreateLineSegment(x1 + O, yT - sob, x1 + O + mk, yT - sob): PnzCorLinha ln, cor, 0.25: grp.Add ln
                    End If
                    If r < rows Then
                        Set ln = lyr.CreateLineSegment(x0 - O, yB + sob, x0 - O - mk, yB + sob): PnzCorLinha ln, cor, 0.25: grp.Add ln
                        Set ln = lyr.CreateLineSegment(x1 + O, yB + sob, x1 + O + mk, yB + sob): PnzCorLinha ln, cor, 0.25: grp.Add ln
                    End If
                End If
                If numerar Then
                    Set tx = lyr.CreateArtisticText(x0 + O + mk, yB - O - 8, "F" & r & "-C" & c, , , "Arial", IIf(mk >= 15, 28, 18))
                    On Error Resume Next
                    tx.Fill.UniformColor.CMYKAssign 0, 0, 0, 100
                    If LCase$(cor) = "magenta" Then tx.Fill.UniformColor.CMYKAssign 0, 100, 0, 0
                    If LCase$(cor) = "cyan" Then tx.Fill.UniformColor.CMYKAssign 100, 0, 0, 0
                    On Error GoTo Falhou
                    tx.GetBoundingBox gx, gy, gw, gh, False
                    tx.Move 0, (yB - O - 2) - (gy + gh)
                    grp.Add tx
                End If
                Set pg = grp.Group
                pg.Name = "Painel F" & r & "-C" & c
                ' painel mais largo que o rolo mas que cabe deitado: roda 90 graus
                pg.GetBoundingBox gx, gy, gw, gh, False
                If (x1 - x0) > mx + 1 And (yT - yB) <= mx + 1 Then pg.Rotate 90: pg.GetBoundingBox gx, gy, gw, gh, False
                ' uns por baixo dos outros, alinhados a esquerda do objeto
                pg.Move x - gx, curTop - (gy + gh)
                curTop = curTop - gh - gap
                todos.Add pg
            End If
        Next c
    Next r
    If todos.Count = 0 Then Exit Function
    s.Delete
    Set Painelizar = todos.Group
    Painelizar.Name = "Paineis objeto " & idx
    LogServico "painelizacao: objeto " & idx & " dividido em " & todos.Count & " painel(eis) (" & cols & " col x " & rows & " filas, sobreposicao " & sob & " mm)"
    Exit Function
Falhou:
    LogServico "painelizacao: objeto " & idx & " FALHOU (" & Err.Number & " " & Err.Description & ") - fica inteiro"
    On Error Resume Next
    If todos.Count > 0 Then todos.Delete
    If grp.Count > 0 Then grp.Delete
    Set Painelizar = Nothing
End Function
