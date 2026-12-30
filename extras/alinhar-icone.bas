' Script de apoio da aula (DIO), com acentos removidos para importar sem erro.
' Move um icone da planilha ativa para uma posicao exata. Nao faz parte da ferramenta final.
Sub MoverIconeParaPosicao()
    Dim shp As Shape
    Dim ws As Worksheet
    Dim nomeIconeProcurado As String
    Dim novaPosicaoX As Double
    Dim novaPosicaoY As Double

    Set ws = ActiveSheet

    ' Troque pelo nome exato que aparece na Caixa de Nome do Excel
    nomeIconeProcurado = "Icone 1"

    novaPosicaoX = 100 ' distancia da borda esquerda, em pontos
    novaPosicaoY = 50  ' distancia do topo, em pontos

    For Each shp In ws.Shapes
        If shp.Name = nomeIconeProcurado Then
            shp.Left = novaPosicaoX
            shp.Top = novaPosicaoY
            MsgBox "Icone '" & nomeIconeProcurado & "' movido com sucesso!", vbInformation
            Exit Sub
        End If
    Next shp

    MsgBox "Icone '" & nomeIconeProcurado & "' nao encontrado.", vbExclamation
End Sub
