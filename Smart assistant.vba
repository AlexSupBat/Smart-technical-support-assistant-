Private Sub btnClear_Click() 'очищаем все поля

    cmbProblem.Value = ""
    txtGuide = ""
    txtClientName = ""
    txtCaseNumber = ""
    cmbSituation.Value = ""
    txtResult = ""
    
End Sub

Private Sub btnExit_Click()

    Unload Me 'вхыод
    
End Sub

Private Sub btnGenerate_Click() 'логика работы генерации ответов
 Dim a As String 'переменная для имени
        a = txtClientName.Text
    Dim b As Long 'переменная для числа тип Long(число до 2 млрд)
        b = Val(txtCaseNumber.Value)
        
            Select Case cmbSituation.Value 'если в комбобоксе выбрали строку, то заолняем txtResult (окно результата)
                Case "Приветствие и  уход в ожидание"
                    txtResult.Value = "Здравствйте, " & a & ", ожидайте, пожалуйста, я пока изучу" & vbNewLine & _
                    "информацию и вернусь к Вам!"
                Case "Выход с обращения"
                    txtResult.Value = a & ", благодарю за ваше обращение, всего хорошего!"
                Case "Перевод обращения в другой отдел"
                    If b = 0 Then
                        txtResult.Value = a & ", передал ваше обращение в смежный отдел, ожидайте," & vbNewLine & _
                        "пожалуйста, обратной связи"
                    Else
                        txtResult.Value = a & ", передал ваше обращение в смежный отдел, номер вашего" & vbNewLine & _
                        "обращения " & b & ". Ожидайте, пожалуйста, орбратной связи!"
                    End If
                Case "Выход с ожидания"
                    If b = 0 Then
                        txtResult.Value = a & ", благодарю за ваше обращение, всего хорошего!"
                    Else
                        txtResult.Value = a & ", благодарю за ваше обращение, всего хорошего! Номер" & vbNewLine & _
                        "вашего обращения: " & b
                    End If
            End Select
    
End Sub

Private Sub btnShowGuide_Click()

    Select Case cmbProblem.Value 'Если строка выбрана, то заполняем текстбокс
        Case "Нет интернета"
            txtGuide.Value = "1. Проверить индикаторы на роутере." & vbNewLine & _
                             "2. Перезагрузить роутер." & vbNewLine & _
                             "3. Проверить оплату по тарифу"
        Case "Низкая скорость"
            txtGuide.Value = "1. Сделать замер скорости на https://yandex.ru/internet/" & vbNewLine & _
                             "2. Перезагрузить роутер" & vbNewLine & _
                             "3. Проверить к какому каналу 2.4 или 5 GHz подключен"
        Case "Не работает ТВ"
            txtGuide.Value = "1. Проверить кабель HDMI/AV" & vbNewLine & _
                             "2. Переключить ТВ на нужный вход(HDMI 1/2)" & vbNewLine & _
                             "3. Перезагрузить приставцку"
        Case "Проблема с Wi-Fi"
            txtGuide.Value = "1. Перезагрузите роутер" & vbNewLine & _
                             "2. Проверить видел ли Wi-Fi с других устройств" & vbNewLine & _
                             "3. Проверить правильность пароля"
        Case Else
            MsgBox "Сначала выберите проблему из списка!", vbExclamation, "Внимание"
    End Select
    
End Sub

Private Sub UserForm_Initialize()
       
    With cmbProblem 'наполняю список проблемами(cmbbox), в момент запуска макроса
        .AddItem "Нет интернета"
        .AddItem "Низкая скорость"
        .AddItem "Не работает ТВ"
        .AddItem "Проблема с Wi-Fi"
    End With
    
     With cmbSituation 'Наполняю список ситуаций(cmbbox), в момент запуска макроса
        .AddItem "Приветствие и  уход в ожидание"
        .AddItem "Выход с обращения"
        .AddItem "Перевод обращения в другой отдел"
        .AddItem "Выход с ожидания"
    End With
        
