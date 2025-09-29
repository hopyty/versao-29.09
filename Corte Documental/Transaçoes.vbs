'------------------------------
' Sub para atualizar relatório existente
'------------------------------
Sub AtualizarRelatorio(centro, relatorioNome, classificacao, validado, imprimir)
    ConectarBanco
    
    Dim sqlUpdate
    sqlUpdate = "UPDATE RelatoriosGerados SET " & _
                "Classificacao = '" & classificacao & "', " & _
                "Validado = '" & validado & "', " & _
                "TipoSalvar = '" & imprimir & "', " & _
                "DataHora = #" & Now() & "# " & _
                "WHERE Centro = '" & centro & "' AND Relatorio = '" & relatorioNome & "' AND Classificacao = '" & classificacao & "'"
    
    conn.Execute sqlUpdate
    conn.Close
End Sub
Sub ExecutarRelatorio(centro, relatorioNome, classificacao)
    Dim validado, imprimir
    
    ' Pergunta se o relatório foi validado
    validado = MsgBox("Você validou o relatório " & relatorioNome & " para o centro " & centro & "?", vbYesNo + vbQuestion, "Validação")
    If validado = vbYes Then
        validado = "SIM"
    Else
        validado = "NÃO"
    End If
    
    ' Pergunta se deseja imprimir
    imprimir = MsgBox("Deseja imprimir o relatório " & relatorioNome & "?", vbYesNo + vbQuestion, "Impressão")
    If imprimir = vbYes Then
        imprimir = "SIM"
        ' Aqui você pode colocar a rotina de impressão
    Else
        imprimir = "NÃO"
    End If
    
    ' Atualiza o relatório no banco
    AtualizarRelatorio centro, relatorioNome, classificacao, validado, imprimir
    
    MsgBox "Relatório " & relatorioNome & " atualizado para o centro " & centro
		
End Sub

Sub ExecutarCO1P(centro)
    Call ExecutarRelatorio(centro, "CO1P", "PRÉ CORTE")
End Sub

Sub ExecutarCOGI(centro)
    Call ExecutarRelatorio(centro, "COGI", "PRÉ CORTE")
End Sub

Sub ExecutarCOOIS(centro)
    Call ExecutarRelatorio(centro, "COOIS", "PRÉ CORTE")
End Sub

Sub ExecutarKOC4(centro)
    Call ExecutarRelatorio(centro, "KOC4", "PRÉ CORTE")
End Sub

Sub ExecutarVF04(centro)
    Call ExecutarRelatorio(centro, "VF04", "PRÉ CORTE")
End Sub

Sub ExecutarZ54P(centro)
    Call ExecutarRelatorio(centro, "Z54P", "PRÉ CORTE")
End Sub

Sub ExecutarZ5A8N(centro)
    Call ExecutarRelatorio(centro, "Z5A8N", "PRÉ CORTE")
End Sub

Sub ExecutarZ070007(centro)
    Call ExecutarRelatorio(centro, "Z070007", "PRÉ CORTE")
End Sub

Sub ExecutarZWM17(centro)
    Call ExecutarRelatorio(centro, "ZWM17", "PRÉ CORTE")
End Sub

Sub ExecutarLT22(centro)
    Call ExecutarRelatorio(centro, "LT22", "PRÉ CORTE")
End Sub

Sub ExecutarLT24(centro)
    Call ExecutarRelatorio(centro, "LT24", "PRÉ CORTE")
End Sub

Sub Executar1VL06O(centro)
    Call ExecutarRelatorio(centro, "1VL06O", "PRÉ CORTE")
End Sub

Sub Executar2VL06O(centro)
    Call ExecutarRelatorio(centro, "2VL06O", "PRÉ CORTE")
End Sub

Sub ExecutarMB52(centro)
    Call ExecutarRelatorio(centro, "MB52", "PRÉ CORTE")
End Sub



Sub ExecutarZ678INICIAL(centro)
    Call ExecutarRelatorio(centro, "Z678", "CORTE DOCUMENTAL INICIAL")
End Sub


Sub ExecutarMC5INICIAL(centro)
    Call ExecutarRelatorio(centro, "MC.5", "CORTE DOCUMENTAL INICIAL")
End Sub

Sub ExecutarZWM24NINICIAL(centro)
    Call ExecutarRelatorio(centro, "ZWM24N", "CORTE DOCUMENTAL INICIAL")
End Sub

Sub ExecutarLX03INICIAL(centro)
    Call ExecutarRelatorio(centro, "LX03", "CORTE DOCUMENTAL INICIAL")
End Sub

Sub ExecutarZ678FINAL(centro)
    Call ExecutarRelatorio(centro, "Z678", "CORTE DOCUMENTAL FINAL")
End Sub

Sub ExecutarMC5FINAL(centro)
    Call ExecutarRelatorio(centro, "MC.5", "CORTE DOCUMENTAL FINAL")
End Sub

Sub ExecutarZWM24NFINAL(centro)
    Call ExecutarRelatorio(centro, "ZWM24N", "CORTE DOCUMENTAL FINAL")
End Sub

Sub ExecutarLX03FINAL(centro)
    Call ExecutarRelatorio(centro, "LX03", "CORTE DOCUMENTAL FINAL")
End Sub