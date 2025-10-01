Attribute VB_Name = "CVSS4macro"
Option Explicit

' ================== НАСТРОЙКИ ==================
Private Const LLM_ENDPOINT As String = ""   ' например: https://api.openai.com/v1/chat/completions
Private Const LLM_API_KEY As String = ""    ' ваш API-ключ
Private Const LLM_MODEL As String = ""      ' например: gpt-4o-mini, или иная модель
' ===============================================

' Главный запуск
Public Sub CVSSv4_VectorForSelection()
    Dim selText As String
    selText = Trim(Selection.Range.Text)
    If Len(selText) = 0 Then
        MsgBox "Сначала выделите текст уязвимости или сценарий атаки.", vbExclamation, "CVSS v4.0"
        Exit Sub
    End If
    If LLM_ENDPOINT = "" Or LLM_MODEL = "" Then
        MsgBox "Заполните LLM_ENDPOINT и LLM_MODEL в начале модуля.", vbExclamation, "CVSS v4.0"
        Exit Sub
    End If

    Dim prompt As String
    prompt = BuildPrompt_CVSSv4(selText)

    Dim payload As String
    payload = BuildJsonPayload(prompt)

    Dim rawResp As String, content As String
    On Error GoTo HttpErr
    rawResp = HttpPostJson(LLM_ENDPOINT, LLM_API_KEY, payload)
    On Error GoTo 0

    ' Аккуратно вытаскиваем assistant.message.content и игнорируем reasoning_content, tool_calls и пр.
    content = ExtractAssistantContent(rawResp)
    If Len(content) = 0 Then content = rawResp ' фолбэк, если провайдер вернул просто текст

    Dim vector As String, notes As String
    If Not ParseVectorAndNotes(content, vector, notes) Then
        ' Попробуем выдернуть один только вектор из текста
        vector = ExtractVectorOnly(content)
        If Len(vector) = 0 Then
            MsgBox "Не удалось разобрать ответ модели. Ответ (обрезано):" & vbCrLf & Left$(content, 800), vbCritical, "CVSS v4.0"
            Exit Sub
        End If
        notes = Trim(CleanAfterJsonGarbage(RemoveNewlines(content)))
    End If

    Dim note As String
    note = "CVSS v4.0 — вектор: " & vector
    If Len(notes) > 0 Then
        note = note & vbCrLf & "Пояснения к метрикам: " & notes
    End If

    Selection.Comments.Add Range:=Selection.Range, Text:=note
    MsgBox "Вектор CVSS v4.0 добавлен в примечание.", vbInformation, "Готово"
    Exit Sub

HttpErr:
    MsgBox "Ошибка запроса к LLM API: " & Err.Description, vbCritical, "CVSS v4.0"
End Sub

' ---------- Промпт с методикой CVSS v4.0 (без счёта и без reasoning_content) ----------
Private Function BuildPrompt_CVSSv4(ByVal vulnText As String) As String
    Dim p As String
    p = ""
    p = p & "Ты — эксперт по CVSS v4.0. Определи ТОЛЬКО базовые метрики и вектор, " & _
            "без вычисления числового балла и без каких-либо скрытых полей типа reasoning_content." & vbLf & vbLf

    p = p & "Методика CVSS v4.0 (кратко):" & vbLf & _
            "- Работай с Base-группой метрик. Threat и Environmental не оценивай." & vbLf & _
            "- Exploitability: AV (Attack Vector: N/A/L/P), AC (Attack Complexity: L/H), AT (Attack Requirements: N/P), PR (Privileges Required: N/L/H), UI (User Interaction: N/P/A)." & vbLf & _
            "- Impact: оцени отдельно Vulnerable System (VC/VI/VA: H/L/N) и при наличии Subsequent System (SC/SI/SA: H/L/N)." & vbLf & _
            "- AV:N если атака проводилась из сети интернет, A если была смежная сеть или атака путем перехвата трафика, L если атака была локально на сервере или узле, к которому был получен доступ через SSH или RDP, P если атака была проведена физически, например на жесткий диск." & vbLf & _
            "- Если Subsequent System не затрагивается — ставь SC: N, SI: N, SA: N." & vbLf & _
            "- Для UI используй значения: N — не требуется; P — пассивные, невольные действия пользователя; A — активные, сознательные действия." & vbLf & _
            "- AT=N, если нет внешних условий развертывания/исполнения, необходимых для атаки; AT=P, если требуются такие условия, однако в такие условия не входят предварительно установленные настройки." & vbLf & _
            "- Придерживайся 'разумно наихудшего' сценария (reasonable worst case) по руководству FIRST, но явно отмечай ключевые допущения в пояснениях." & vbLf & _
            "- Разницы 'Scope' больше нет: вместо этого есть разделение на влияние на уязвимую систему (V*) и на последующую (S*)." & vbLf & _
            "- Формат вектора: CVSS:4.0/AV:x/AC:x/AT:x/PR:x/UI:x/VC:x/VI:x/VA:x/SC:x/SI:x/SA:x." & vbLf & vbLf

    p = p & "Задача:" & vbLf & _
            "1) Верни только одну строку, без JSON, без метаданных." & vbLf & _
            "2) Формат ответа ТОЧНО такой:" & vbLf & _
            "VECTOR=CVSS:4.0/AV:../AC:../AT:../PR:../UI:../VC:../VI:../VA:../SC:../SI:../SA:..; " & _
            "EXPLAIN=AV:..., AC:..., AT:..., PR:..., UI:..., VC:..., VI:..., VA:..., SC:..., SI:..., SA:..." & vbLf & _
            "3) Не выводи Base Score и не добавляй никаких служебных полей (например, reasoning_content)." & vbLf & vbLf

    p = p & "Текст для оценки:" & vbLf & vulnText
    BuildPrompt_CVSSv4 = p
End Function

' ---------- Формирование JSON под chat-completions ----------
Private Function BuildJsonPayload(ByVal prompt As String) As String
    Dim body As String
    body = "{""model"":""" & JsonEscape(LLM_MODEL) & """,""temperature"":0," & _
           """messages"":[" & _
           "{""role"":""system"",""content"":""You are a strict CVSS 4.0 vector assistant. Return exactly one line in the specified format, with no JSON and no reasoning_content.""}," & _
           "{""role"":""user"",""content"":""" & JsonEscape(prompt) & """}" & _
           "]}"
    BuildJsonPayload = body
End Function

' ---------- HTTP POST ----------
Private Function HttpPostJson(ByVal url As String, ByVal apiKey As String, ByVal body As String) As String
#If Mac Then
    HttpPostJson = HttpPostJson_Mac(url, apiKey, body)
#Else
    HttpPostJson = HttpPostJson_Win(url, apiKey, body)
#End If
End Function

' Windows
Private Function HttpPostJson_Win(ByVal url As String, ByVal apiKey As String, ByVal body As String) As String
    Dim http As Object
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.Open "POST", url, False
    http.setRequestHeader "Content-Type", "application/json"
    If apiKey <> "" Then http.setRequestHeader "Authorization", "Bearer " & apiKey
    http.Send body
    HttpPostJson_Win = http.responseText
End Function

' macOS (AppleScriptTask + curl). Требует LLMHelper.scpt (см. ниже).
Private Function HttpPostJson_Mac(ByVal url As String, ByVal apiKey As String, ByVal body As String) As String
    Dim packed As String
    packed = url & "|||APIKEY|||" & apiKey & "|||BODY|||" & body
    HttpPostJson_Mac = AppleScriptTask("LLMHelper.scpt", "PostJSON", packed)
End Function

' ---------- Парсинг ответа: тянем choices[0].message.content ----------
Private Function ExtractAssistantContent(ByVal resp As String) As String
    Dim idx As Long, pos As Long
    idx = InStr(1, resp, """choices""", vbTextCompare)
    If idx = 0 Then idx = 1
    pos = InStr(idx, resp, """content"":", vbTextCompare)
    If pos = 0 Then Exit Function

    ' найти первую кавычку после "content":
    Dim colon As Long, q1 As Long
    colon = InStr(pos, resp, ":")
    If colon = 0 Then Exit Function
    q1 = InStr(colon + 1, resp, """")
    If q1 = 0 Then Exit Function

    ExtractAssistantContent = ReadJsonString(resp, q1 + 1)
End Function

' Читает JSON-строку начиная с позиции i (после открывающей кавычки)
Private Function ReadJsonString(ByVal s As String, ByVal i As Long) As String
    Dim out As String, ch As String, esc As Boolean
    Dim ucode As String, j As Long
    out = ""
    esc = False
    For j = i To Len(s)
        ch = Mid$(s, j, 1)
        If esc Then
            Select Case ch
                Case """": out = out & """"
                Case "\": out = out & "\"
                Case "/": out = out & "/"
                Case "b": out = out & vbBack
                Case "f": out = out & vbFormFeed
                Case "n": out = out & vbLf
                Case "r": ' игнорируем \r
                Case "t": out = out & vbTab
                Case "u"
                    ' простая поддержка \uXXXX
                    If j + 4 <= Len(s) Then
                        ucode = Mid$(s, j + 1, 4)
                        out = out & ChrW(CLng("&H" & ucode))
                        j = j + 4
                    End If
                Case Else
                    out = out & ch
            End Select
            esc = False
        Else
            If ch = "\" Then
                esc = True
            ElseIf ch = """" Then
                Exit For
            Else
                out = out & ch
            End If
        End If
    Next j
    ReadJsonString = out
End Function

' ---------- Разбор "VECTOR=...; EXPLAIN=..." или извлечение просто вектора ----------
Private Function ParseVectorAndNotes(ByVal s As String, ByRef vector As String, ByRef notes As String) As Boolean
    Dim line As String: line = Trim(RemoveNewlines(s))
    line = CleanAfterJsonGarbage(line) ' отрезать ...,"reasoning_content":...
    
    Dim pV As Long: pV = InStr(1, line, "VECTOR=", vbTextCompare)
    If pV > 0 Then
        Dim startV As Long: startV = pV + Len("VECTOR=")
        Dim endV As Long: endV = InStr(startV, line, ";")
        If endV = 0 Then endV = Len(line) + 1
        vector = Trim(Mid$(line, startV, endV - startV))
        
        Dim pE As Long
        pE = InStr(endV + 1, line, "EXPLAIN=", vbTextCompare)
        If pE = 0 Then pE = InStr(endV + 1, line, "NOTES=", vbTextCompare)
        If pE > 0 Then
            notes = Trim(Mid$(line, pE + Len(IIf(InStr(1, Mid$(line, pE), "EXPLAIN=", vbTextCompare) = 1, "EXPLAIN=", "NOTES=")), Len(line)))
        Else
            notes = ""
        End If
        ParseVectorAndNotes = (InStr(1, vector, "CVSS:4.0", vbTextCompare) > 0)
        Exit Function
    End If

    ' Фолбэк: тащим просто CVSS:4.0/...
    vector = ExtractVectorOnly(line)
    notes = ""
    ParseVectorAndNotes = (Len(vector) > 0)
End Function

Private Function ExtractVectorOnly(ByVal s As String) As String
    Dim i As Long: i = InStr(1, s, "CVSS:4.0", vbTextCompare)
    If i = 0 Then Exit Function
    Dim j As Long: j = i
    Do While j <= Len(s)
        Dim ch As String: ch = Mid$(s, j, 1)
        If (ch Like "[A-Z0-9:/.-]") Or (ch = " ") Then
            ' допустим пробел после двоеточия, но обрежем позже
        Else
            Exit Do
        End If
        j = j + 1
    Loop
    ExtractVectorOnly = Trim(Mid$(s, i, j - i))
    ' если вдруг оборвали на кавычке/запятой — почистим хвост
    ExtractVectorOnly = Trim(Split(ExtractVectorOnly, """")(0))
    ExtractVectorOnly = Trim(Split(ExtractVectorOnly, ",")(0))
End Function

' Отрезать хвост вида , "refusal": null, "reasoning_content": ...
Private Function CleanAfterJsonGarbage(ByVal s As String) As String
    Dim marks(1 To 5) As String
    marks(1) = ",""refusal"""
    marks(2) = ",""annotations"""
    marks(3) = ",""audio"""
    marks(4) = ",""tool_calls"""
    marks(5) = ",""reasoning_content"""
    Dim k As Long, p As Long, cut As Long
    cut = 0
    For k = LBound(marks) To UBound(marks)
        p = InStr(1, s, marks(k), vbTextCompare)
        If p > 0 Then
            If cut = 0 Or p < cut Then cut = p
        End If
    Next k
    If cut > 0 Then
        CleanAfterJsonGarbage = Left$(s, cut - 1)
    Else
        CleanAfterJsonGarbage = s
    End If
End Function

Private Function RemoveNewlines(ByVal s As String) As String
    Dim t As String
    t = Replace(s, vbCr, " ")
    t = Replace(t, vbLf, " ")
    t = Replace(t, vbTab, " ")
    RemoveNewlines = Trim(t)
End Function

' ---------- Утилиты ----------
Private Function JsonEscape(ByVal s As String) As String
    Dim t As String
    t = s
    t = Replace(t, "\", "\\")
    t = Replace(t, """", "\""")
    t = Replace(t, vbCrLf, "\n")
    t = Replace(t, vbCr, "\n")
    t = Replace(t, vbLf, "\n")
    JsonEscape = t
End Function