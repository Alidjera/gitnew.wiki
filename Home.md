Function GetValueByTimeAdvanced(timeStr As String) As Integer
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    
    ' Заполняем словарь КЛЮЧ => ЗНАЧЕНИЕ
    dict("00:00-01:00") = 76
    dict("01:00-02:00") = 76
    dict("02:00-03:00") = 90
    dict("03:00-04:00") = 90
    dict("04:00-05:00") = 90
    dict("05:00-06:00") = 81
    dict("06:00-07:00") = 81
    ' ... добавьте свои
    
    ' Проверяем есть ли такой ключ
    If dict.Exists(timeStr) Then
        GetValueByTimeAdvanced = dict(timeStr)
    Else
        GetValueByTimeAdvanced = 0
    End If
End Function