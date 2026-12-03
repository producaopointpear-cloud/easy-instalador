Attribute VB_Name = "MirasRoland"
'==============================================================
'  MIRAS ÓTICAS ROLAND (GS2-24 / CutStudio) - Macro CorelDRAW
'  Sem perguntas e sem seleção. Trabalha sempre com a PÁGINA:
'   - 4 bolas pretas de 12 mm à face com as laterais da página;
'   - 10 mm entre a borda da página e a borda das bolas (vertical);
'   - barra 15x5 mm a 9 mm à direita da bola superior esquerda;
'   - depois aumenta a página para as miras ficarem dentro;
'   - põe o zero das réguas no canto inferior esquerdo da página.
'  Se já houver miras desta macro, tira-as e repõe a página antes.
'==============================================================
Option Explicit

' ---------- MEDIDAS (mm) - altera aqui se for preciso ----------
Private Const DIAM_BOLA As Double = 12      ' diâmetro das bolas
Private Const FOLGA_V As Double = 10        ' da borda da página à BORDA da bola (vertical)
Private Const BARRA_LARG As Double = 15     ' largura da barra retangular
Private Const BARRA_ALT As Double = 5       ' altura da barra retangular
Private Const BARRA_FOLGA As Double = 9     ' espaço entre a bola e a barra
Private Const BARRA_SUBIDA As Double = 4    ' fundo da barra acima do fundo da bola
Private Const NOME As String = "Miras Roland"
Private mUltFolga As Double          ' folga usada nas ultimas miras (para repor a pagina)
' ---------------------------------------------------------------

' Nome do botao na barra: ROLAND
Public Sub ROLAND()
    CriarMirasRoland
End Sub

' folgaV: da borda da pagina a borda da bola (-1 = o valor por defeito, 10 mm).
' Com o retangulo do contorno do PRINT a pagina e 0,5 mm maior que o retangulo (a linha de 1 mm cabe inteira): ai usa-se 9,5
' para as bolas ficarem a 10 mm do retangulo.
Public Sub CriarMirasRoland(Optional ByVal folgaV As Double = -1)
    Dim doc As Document, pg As Page, fv As Double
    If folgaV < 0 Then fv = FOLGA_V Else fv = folgaV
    If ActiveDocument Is Nothing Then Exit Sub
    Set doc = ActiveDocument
    Set pg = ActivePage
    doc.Unit = cdrMillimeter

    Dim extra As Double
    extra = 2 * (fv + DIAM_BOLA)     ' quanto a página cresce em altura

    doc.BeginCommandGroup NOME
    On Error GoTo Falha

    ' Se já houver miras, remove-as e repõe a altura original da página
    Dim velho As Shape
    Set velho = pg.Shapes.FindShape(Name:=NOME)
    If Not velho Is Nothing Then
        velho.Delete
        If mUltFolga <= 0 Then mUltFolga = FOLGA_V
        pg.SetSize pg.SizeWidth, pg.SizeHeight - 2 * (mUltFolga + DIAM_BOLA)
    End If

    ' Limites da página
    Dim x As Double, y As Double, w As Double, h As Double
    x = pg.LeftX: y = pg.BottomY
    w = pg.SizeWidth: h = pg.SizeHeight

    ' Centros das bolas
    Dim esq As Double, dir_ As Double, inf As Double, sup As Double
    esq = x + DIAM_BOLA / 2: dir_ = x + w - DIAM_BOLA / 2
    inf = y - fv - DIAM_BOLA / 2: sup = y + h + fv + DIAM_BOLA / 2
    mUltFolga = fv

    Dim marcas As ShapeRange, s As Shape
    Set marcas = CreateShapeRange
    marcas.Add Bola(esq, sup)
    marcas.Add Bola(dir_, sup)
    marcas.Add Bola(esq, inf)
    marcas.Add Bola(dir_, inf)

    Set s = ActiveLayer.CreateRectangle2(esq + DIAM_BOLA / 2 + BARRA_FOLGA, _
                                         sup - DIAM_BOLA / 2 + BARRA_SUBIDA, BARRA_LARG, BARRA_ALT)
    Pintar s
    marcas.Add s

    Set s = marcas.Group
    s.Name = NOME

    ' Aumenta a página até ao limite das miras (cresce igual em cima e em baixo)
    pg.SetSize w, h + extra
    ' Garante que a página fica exatamente à volta das miras
    Dim bx As Double, by As Double, bw As Double, bh As Double
    s.GetBoundingBox bx, by, bw, bh
    ' (se a página não cresceu por igual, desloca TUDO para manter as posições)
    Dim dx As Double, dy As Double
    dx = pg.LeftX - bx: dy = pg.BottomY - by
    If Abs(dx) > 0.0001 Or Abs(dy) > 0.0001 Then pg.Shapes.All.Move dx, dy

    ' Zero das réguas no canto inferior esquerdo da página
    doc.DrawingOriginX = doc.DrawingOriginX + pg.LeftX
    doc.DrawingOriginY = doc.DrawingOriginY + pg.BottomY

    doc.EndCommandGroup
    ActiveWindow.Refresh
    Exit Sub

Falha:
    doc.EndCommandGroup
    EditorLayout.EasyMsg "Erro: " & Err.Description, vbCritical, NOME
End Sub

Private Function Bola(ByVal cx As Double, ByVal cy As Double) As Shape
    Dim s As Shape
    Set s = ActiveLayer.CreateEllipse2(cx, cy, DIAM_BOLA / 2, DIAM_BOLA / 2)
    Pintar s
    Set Bola = s
End Function

Private Sub Pintar(ByVal s As Shape)
    s.Fill.ApplyUniformFill CreateCMYKColor(0, 0, 0, 100)
    s.Outline.SetNoOutline
End Sub
