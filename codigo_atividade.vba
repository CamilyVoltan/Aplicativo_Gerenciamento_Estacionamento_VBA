Sub insert_client()
    'sub - subrotina ou procedimento
    'Dimension - Declara uma variável (Variant, Integer...)
    Dim client_number As Integer

    client_number = InputBox("Selecione o número do cliente")

    For lin = 3 To 23
        'If Cells(lin, 2).Value = Range("G18") Then
        'If Cells(lin, 2).Value = [client_number] Then
        If Cells(lin, 2).Value = client_number Then
            MsgBox ("Cliente já está no parque!")
        End If
    Next lin

'Muda para a folha clientes
Worksheets("Clients").Activate
For lin = 3 To 1000
    If Cells(lin, 2).Value = client_number Then
    'MsgBox ("Número do Cliente Encontrado")
    client_name = Cells(lin, 3).Value
    category = Cells(lin, 4).Value
    End If
Next lin

'Verifica se encontra o cliente - senão existir retorne
If client_name = "" Then
    MsgBox "Cliente não existe"
    Exit Sub
End If
    
    
'Muda para a folha Park e adicionamos os clientes á tabela
Worksheets("Park").Activate
For lin = 3 To 23
If Cells(lin, 2).Value = "" Then
    Cells(lin, 2).Value = client_number
    Cells(lin, 3).Value = client_name
    Cells(lin, 4).Value = category
    Cells(lin, 5).Value = Time()
    Exit For
End If
Next lin

'Vai procurar lugar vazio no parque para adicionar
lin = 3
col = 7
lugarEncontrado = False
For pos = 1 To 20
    If Cells(lin, col).Value = "" Then
       Cells(lin, col).Value = client_number
       lugarEncontrado = True
       Exit For
    End If
    lin = lin + 1
    If lin = 13 Then
        lin = 3
        col = 12
    End If
Next pos

If lugarEncontrado = False Then
    MsgBox ("Parque cheio!!")
    Exit Sub
End If

'Muda para a folha histórico - completar histórico
Worksheets("Historic").Activate
For lin = 6 To 1000
    If Cells(lin, 2).Value = "" Then
        Cells(lin, 2).Value = client_number
        Cells(lin, 3).Value = Date
        Cells(lin, 4).Value = Time()
        Exit For
    End If
Next lin

End Sub

Sub exit_client()

Dim client_number As Integer

client_number = InputBox("Selecione o número do cliente")

'Apagar o cliente da tabela
For lin = 3 To 23
    If Cells(lin, 2).Value = client_number Then
        Cells(lin, 2).Value = ""
        Cells(lin, 3).Value = ""
        Cells(lin, 4).Value = ""
        Cells(lin, 5).Value = ""
        Exit For
    End If
Next lin

'Apagar o cliente do parque
lin = 3
col = 7
For pos = 1 To 20
    If Cells(lin, col).Value = client_number Then
        Cells(lin, col).Value = ""
        Exit For
    End If
    If lin = 12 Then
        lin = 3
        col = 12
    Else
        lin = lin + 1
    End If
Next pos

'Completar a Tabela Histórico
Worksheets("Historic").Activate
For lin = 6 To 1000
    If (Cells(lin, 2).Value = client_number) And (Cells(lin, 5).Value = "") Then
        'Exit Hour
        hora_saida = Time()
        Cells(lin, 5).Value = hora_saida
        'Entry Hour
        hora_entrada = Cells(lin, 4).Value
        
        'Calcular o tempo em horas
        horas_totais = (hora_saida - hora_entrada) * 24
        
        'MsgBox (horas_totais)
        'Regra para calcular o preço
        If horas_totais <= 1 Then
            valor_a_pagar = 0
        Else
            valor_a_pagar = (horas_a_pagar - 1) * 2
        End If
        
        'Coluna 6 - valor a pagar
        Cells(lin, 6) = valor_a_pagar
        
        Exit For
    End If
Next lin

End Sub
