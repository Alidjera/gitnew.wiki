Sub ProcessToSheets()
    Dim wsSource As Worksheet
    Dim wsDest As Worksheet
    Dim lastRowSrc As Long
    Dim i As Long
    Dim lastName As String
    Dim originalTime As String
    Dim newTimeRange As String
    Dim dateValue As String
    Dim shiftCost As Double
    Dim lastRowDest As Long
    Dim hourStart As Integer
    
    ' Лист с исходными данными (после ручного переноса)
    ' A = дата, B = время, C = фамилия
    Set wsSource = ThisWorkbook.Worksheets("Jucx1")
    lastRowSrc = wsSource.Cells(wsSource.Rows.Count, 1).End(xlUp).Row
    
    ' Перебираем все строки
    For i = 2 To lastRowSrc
        dateValue = wsSource.Cells(i, 1).Value      ' дата
        originalTime = wsSource.Cells(i, 2).Value   ' время (например, "00:00")
        lastName = wsSource.Cells(i, 3).Value       ' фамилия
        
        If lastName <> "" And originalTime <> "" Then
            ' Извлекаем начальный час из времени
            hourStart = Val(Left(originalTime, 2))
            
            ' Формируем новый временной диапазон (начальный час + 6 часов)
            newTimeRange = Format(hourStart, "00") & ":00 - " & Format(hourStart + 6, "00") & ":00"
            
            ' Рассчитываем стоимость смены
            shiftCost = CalculateShiftCost(lastName, hourStart)
            
            ' Ищем лист с фамилией
            On Error Resume Next
            Set wsDest = ThisWorkbook.Worksheets(lastName)
            On Error GoTo 0
            
            ' Если лист существует
            If Not wsDest Is Nothing Then
                ' Находим последнюю пустую строку в столбце A
                lastRowDest = wsDest.Cells(wsDest.Rows.Count, 1).End(xlUp).Row + 1
                
                ' Записываем дату + новый временной диапазон
                wsDest.Cells(lastRowDest, 1).Value = dateValue & " " & newTimeRange
                
                ' Записываем стоимость смены
                wsDest.Cells(lastRowDest, 2).Value = shiftCost
            Else
                ' Если листа нет - создаём?
                ' Set wsDest = ThisWorkbook.Worksheets.Add
                ' wsDest.Name = lastName
                Debug.Print "Лист не найден: " & lastName
            End If
        End If
    Next i
    
    MsgBox "Готово! Данные распределены по листам.", vbInformation
End Sub

Function CalculateShiftCost(lastName As String, hourStart As Integer) As Double
    ' Цены для старших судей (пример)
    ' Цены для младших судей (пример)
    
    ' Сначала определим цену в зависимости от времени смены
    Dim seniorRate As Double
    Dim juniorRate As Double
    
    Select Case hourStart
        Case 0, 1, 2, 3      ' смена 00-06, 01-07, 02-08, 03-09
            seniorRate = 91
            juniorRate = 85
        Case 4, 5, 6, 7      ' смена 04-10, 05-11, 06-12, 07-13
            seniorRate = 88
            juniorRate = 82
        Case 8, 9, 10, 11    ' смена 08-14, 09-15, 10-16, 11-17
            seniorRate = 95
            juniorRate = 88
        Case 12, 13, 14, 15  ' смена 12-18, 13-19, 14-20, 15-21
            seniorRate = 92
            juniorRate = 85
        Case 16, 17, 18, 19  ' смена 16-22, 17-23, 18-00, 19-01
            seniorRate = 90
            juniorRate = 83
        Case 20, 21, 22, 23  ' смена 20-02, 21-03, 22-04, 23-05
            seniorRate = 94
            juniorRate = 87
        Case Else
            seniorRate = 0
            juniorRate = 0
    End Select
    
    ' Список старших судей (меняйте под себя)
    Dim seniorJudges As Object
    Set seniorJudges = CreateObject("Scripting.Dictionary")
    seniorJudges("Петров") = True
    seniorJudges("Иванов") = True
    seniorJudges("Сидоров") = True
    ' seniorJudges("Кузнецов") = True   ' добавляйте
    
    ' Возвращаем цену в зависимости от должности
    If seniorJudges.Exists(lastName) Then
        CalculateShiftCost = seniorRate
    Else
        CalculateShiftCost = juniorRate
    End If
End Function