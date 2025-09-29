Sub IniciarcorteDeposito()
    ConectarBanco

    sql = "SELECT Centro, Deposito, [Nome Deposito], Status, CorteInicial, CorteFinal FROM Dados WHERE Status = 'PROGRAMADO'"
    rs.Open sql, conn

    Dim relatorioHTML
    relatorioHTML = "<table border='1'><tr>" & _
                    "<th>CENTRO</th>" & _
                    "<th>DEPOSITO</th>" & _
					"<th>DESCRIÇÃO</th>" & _
					"<th>CHECK CORTE INICIAL</th>" & _
					"<th>CHECK CORTE FINAL</th>" & _
                    "</tr>"

    Do While Not rs.EOF
        Dim acaoHTML
        Dim linhaClasse, rowId
        rowId = rs.Fields("Centro").Value



        ' Montar a linha com a cor definida
        relatorioHTML = relatorioHTML & "<tr" & linhaClasse & ">" & _
                         "<td>" & rs.Fields("Centro").Value & "</td>" & _
						 "<td>" & rs.Fields("Deposito").Value & "</td>" & _
						 "<td>" & rs.Fields("Nome Deposito").Value & "</td>" & _
						 "<td>" & rs.Fields("CorteInicial").Value & "</td>" & _
						 "<td>" & rs.Fields("CorteFinal").Value & "</td>" & _
                         "</tr>"

        rs.MoveNext
    Loop

    relatorioHTML = relatorioHTML & "</table>"

    document.getElementById("IniciarcorteDeposito").style.display = "Block"
    document.getElementById("IniciarcorteDeposito").innerHTML = relatorioHTML

    rs.Close
    conn.Close
End Sub

'------------------------------
' Sub para criar a tabela inicial
'------------------------------
Sub IniciarcorteCentro()
    ConectarBanco

    sql = "SELECT DISTINCT Centro, Status FROM Dados WHERE Status = 'PROGRAMADO'"
    rs.Open sql, conn

    Dim relatorioHTML
    relatorioHTML = "<table border='1'>" & _
                    "<tr>" & _
                    "<th>CENTRO</th>" & _
                    "<th>PRÉ CORTE</th>" & _
                    "<th>CORTE DOCUMENTAL INICIAL</th>" & _
                    "<th>CORTE DOCUMENTAL FINAL</th>" & _
                    "</tr>"

    Do While Not rs.EOF
        Dim PreCorteHTML, CorteDocumentalInicialHTML, CorteDocumentalFinalHTML
        Dim rowId
        rowId = rs.Fields("Centro").Value
        
        '--- Botões Pré Corte ---
        PreCorteHTML = "<button class='btn-editar' onclick='Call ExecutarCO1P(""" & rowId & """)'>CO1P</button>" & _
                       "<button class='btn-editar' onclick='Call ExecutarCOGI(""" & rowId & """)'>COGI</button>" & _
                       "<button class='btn-editar' onclick='Call ExecutarCOOIS(""" & rowId & """)'>COOIS</button>" & _
                       "<button class='btn-editar' onclick='Call ExecutarKOC4(""" & rowId & """)'>KOC4</button>" & _
                       "<button class='btn-editar' onclick='Call ExecutarVF04(""" & rowId & """)'>VF04</button>" & _
                       "<button class='btn-editar' onclick='Call ExecutarZ54P(""" & rowId & """)'>Z54P</button>" & _
                       "<button class='btn-editar' onclick='Call ExecutarZ5A8N(""" & rowId & """)'>Z5A8N</button>" & _
                       "<button class='btn-editar' onclick='Call ExecutarZ070007(""" & rowId & """)'>Z070007</button>" & _
                       "<button class='btn-editar' onclick='Call ExecutarZWM17(""" & rowId & """)'>ZWM17</button>" & _
                       "<button class='btn-editar' onclick='Call ExecutarLT22(""" & rowId & """)'>LT22</button>" & _
                       "<button class='btn-editar' onclick='Call ExecutarLT24(""" & rowId & """)'>LT24</button>" & _
                       "<button class='btn-editar' onclick='Call Executar1VL06O(""" & rowId & """)'>1.VL06O</button>" & _
                       "<button class='btn-editar' onclick='Call Executar2VL06O(""" & rowId & """)'>2.VL06O</button>" & _
                       "<button class='btn-editar' onclick='Call ExecutarMB52(""" & rowId & """)'>MB52</button>"

        '--- Botões Corte Inicial ---
        CorteDocumentalInicialHTML = "<button class='btn-editar' onclick='Call ExecutarZ678INICIAL(""" & rowId & """)'>Z678</button>" & _
                                    "<button class='btn-editar' onclick='Call ExecutarMC5INICIAL(""" & rowId & """)'>MC.5</button>" & _
                                    "<button class='btn-editar' onclick='Call ExecutarZWM24NINICIAL(""" & rowId & """)'>ZWM24N</button>" & _
                                    "<button class='btn-editar' onclick='Call ExecutarLX03INICIAL(""" & rowId & """)'>LX03</button>"

        '--- Botões Corte Final ---
        CorteDocumentalFinalHTML  = "<button class='btn-editar' onclick='Call ExecutarZ678FINAL(""" & rowId & """)'>Z678</button>" & _
                                    "<button class='btn-editar' onclick='Call ExecutarMC5FINAL(""" & rowId & """)'>MC.5</button>" & _
                                    "<button class='btn-editar' onclick='Call ExecutarZWM24NFINAL(""" & rowId & """)'>ZWM24N</button>" & _
                                    "<button class='btn-editar' onclick='Call ExecutarLX03FINAL(""" & rowId & """)'>LX03</button>"

        '--- Monta linha da tabela ---
        relatorioHTML = relatorioHTML & "<tr>" & _
                         "<td>" & rs.Fields("Centro").Value & "</td>" & _
                         "<td>" & PreCorteHTML & "</td>" & _
                         "<td>" & CorteDocumentalInicialHTML & "</td>" & _
                         "<td>" & CorteDocumentalFinalHTML & "</td>" & _
                         "</tr>"

        rs.MoveNext
    Loop

    relatorioHTML = relatorioHTML & "</table>"

    document.getElementById("IniciarcorteCentro").style.display = "block"
    document.getElementById("IniciarcorteCentro").innerHTML = relatorioHTML

    rs.Close
    conn.Close
End Sub

'------------------------------
' Sub para gerar o checklist
'------------------------------
Sub AtualizarChecklist()
    ConectarBanco
    
    sql = "SELECT Código, Centro, Relatorio, Validado, TipoSalvar, Classificacao, DataHora FROM RelatoriosGerados ORDER BY Classificacao DESC"
    rs.Open sql, conn
    
    Dim relatorioHTML
    relatorioHTML = "<table border='1'>" & _
                    "<tr>" & _
                    "<th>CENTRO</th>" & _
					"<th>TIPO CORTE</th>" & _
                    "<th>RELATÓRIO</th>" & _
                    "<th>TIPO</th>" & _
                    "<th>DATA/HORA</th>" & _
                    "<th>VALIDADO</th>" & _
                    "</tr>"
    
    Do While Not rs.EOF
        Dim linhaId, chk
        linhaId = rs("Código").Value
        
        If rs("Validado").Value = "SIM" Then
            chk = "<input type='checkbox' onclick='Call AtualizarValidado(" & linhaId & ", ""SIM"")' checked>"
        Else
            chk = "<input type='checkbox' onclick='Call AtualizarValidado(" & linhaId & ", ""NÃO"")'>"
        End If
        
        relatorioHTML = relatorioHTML & "<tr>" & _
                        "<td>" & rs("Centro").Value & "</td>" & _
						"<td>" & rs("Classificacao").Value & "</td>" & _
                        "<td>" & rs("Relatorio").Value & "</td>" & _
                        "<td>" & rs("TipoSalvar").Value & "</td>" & _
                        "<td>" & rs("DataHora").Value & "</td>" & _
                        "<td>" & chk & "</td>" & _
                        "</tr>"
        
        rs.MoveNext
    Loop
    
    relatorioHTML = relatorioHTML & "</table>"
	
    document.getElementById("CheckListDiv").style.display = "block"
    document.getElementById("CheckListDiv").innerHTML = relatorioHTML
	document.getElementById("IniciarcorteCentro").style.display = "none"
	document.getElementById("TIniciarcorteCentro").style.display = "none"
	document.getElementById("IniciarcorteDeposito").style.display = "none"
	document.getElementById("TIniciarcorteDeposito").style.display = "none"
	document.getElementById("btn1IniciarcorteDeposito").style.display = "none"
	document.getElementById("btn2IniciarcorteDeposito").style.display = "none"
    document.getElementById("Tbtn1IniciarcorteDeposito").style.display = "none"
	document.getElementById("Tbtn2IniciarcorteDeposito").style.display = "none"
	document.getElementById("Recarregar").style.display = "Block"
	
    rs.Close
    conn.Close
End Sub

Sub GerarRelatoriosPadrao()
    ConectarBanco
    
    Dim sqlSelect, rsCentros, sqlDelete
    sqlDelete = "DELETE FROM RelatoriosGerados"
    conn.Execute sqlDelete
    
    sqlSelect = "SELECT DISTINCT Centro FROM Dados WHERE Status = 'PROGRAMADO'"
    
    Set rsCentros = CreateObject("ADODB.Recordset")
    rsCentros.Open sqlSelect, conn
    
    Dim centro
    Do While Not rsCentros.EOF
        centro = rsCentros("Centro").Value
        
        ' Inserir relatórios de PRÉ CORTE
        InserirRelatorioPadrao centro, "CO1P", "PRÉ CORTE"
        InserirRelatorioPadrao centro, "COGI", "PRÉ CORTE"
        InserirRelatorioPadrao centro, "COOIS", "PRÉ CORTE"
        InserirRelatorioPadrao centro, "KOC4", "PRÉ CORTE"
        InserirRelatorioPadrao centro, "VF04", "PRÉ CORTE"
        InserirRelatorioPadrao centro, "Z54P", "PRÉ CORTE"
        InserirRelatorioPadrao centro, "Z5A8N", "PRÉ CORTE"
        InserirRelatorioPadrao centro, "Z070007", "PRÉ CORTE"
        InserirRelatorioPadrao centro, "ZWM17", "PRÉ CORTE"
        InserirRelatorioPadrao centro, "LT22", "PRÉ CORTE"
        InserirRelatorioPadrao centro, "LT24", "PRÉ CORTE"
        InserirRelatorioPadrao centro, "1VL06O", "PRÉ CORTE"
        InserirRelatorioPadrao centro, "2VL06O", "PRÉ CORTE"
        InserirRelatorioPadrao centro, "MB52", "PRÉ CORTE"
        
        ' Inserir relatórios de CORTE DOCUMENTAL INICIAL
        InserirRelatorioPadrao centro, "Z678", "CORTE DOCUMENTAL INICIAL"
        InserirRelatorioPadrao centro, "MC.5", "CORTE DOCUMENTAL INICIAL"
        InserirRelatorioPadrao centro, "ZWM24N", "CORTE DOCUMENTAL INICIAL"
        InserirRelatorioPadrao centro, "LX03", "CORTE DOCUMENTAL INICIAL"
        
        ' Inserir relatórios de CORTE DOCUMENTAL FINAL (se diferente, senão pode repetir os anteriores)
        InserirRelatorioPadrao centro, "Z678", "CORTE DOCUMENTAL FINAL"
        InserirRelatorioPadrao centro, "MC.5", "CORTE DOCUMENTAL FINAL"
        InserirRelatorioPadrao centro, "ZWM24N", "CORTE DOCUMENTAL FINAL"
        InserirRelatorioPadrao centro, "LX03", "CORTE DOCUMENTAL FINAL"
        
        rsCentros.MoveNext
    Loop
    
    rsCentros.Close
    conn.Close
    
    MsgBox "Relatórios padrão gerados para todos os centros."
End Sub

Sub InserirRelatorioPadrao(centro, relatorioNome, classificacao)
    Dim sqlInsert
    sqlInsert = "INSERT INTO RelatoriosGerados (Centro, Relatorio, Classificacao, Validado, TipoSalvar, DataHora) " & _
                "VALUES ('" & centro & "', '" & relatorioNome & "', '" & classificacao & "', 'NÃO', 'NÃO', #" & Now() & "#)"
    conn.Execute sqlInsert
End Sub  

Sub RecarregarHTA()
    window.location.reload(True)
End Sub