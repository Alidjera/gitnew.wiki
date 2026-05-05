Welcome to the gitnew wiki!
341858
Sub CollectDataFromDateSheets()
    Dim wsDest As Worksheet
    Dim wsSrc As Worksheet
    Dim arrCells As Variant
    Dim vCell As Variant
    Dim lastRowDest As Long
    Dim sheetName As String
    Dim cellValue As String
    Dim lines() As String
    Dim firstTwoLines As String
    Dim i As Long
    
    ' Заданные ячейки
    arrCells = Array("B2", "C14", "D26", "F38", "B74", "C86")
    
    ' Лист назначения (уже существует)
    Set wsDest = ThisWorkbook.Worksheets("Сборка")
    
    ' Находим последнюю заполненную строку на листе "Сборка"
    lastRowDest = wsDest.Cells(wsDest.Rows.Count, 1).End(xlUp).Row + 1
    If lastRowDest = 2 And wsDest.Range("A1").Value = "" Then lastRowDest = 1
    
    ' Перебор всех листов
    For Each wsSrc In ThisWorkbook.Worksheets
        sheetName = wsSrc.Name
        
        ' Пропускаем лист "Сборка"
        If sheetName <> "Сборка" Then
            For Each vCell In arrCells
                cellValue = wsSrc.Range(vCell).Value
                
                ' Если ячейка не пустая
                If cellValue <> "" Then
                    ' Приводим переносы строк к единому формату vbLf
                    cellValue = Replace(cellValue, vbCrLf, vbLf)
                    cellValue = Replace(cellValue, vbCr, vbLf)
                    
                    ' Разбиваем и берём первые две строки
                    If InStr(cellValue, vbLf) > 0 Then
                        lines = Split(cellValue, vbLf)
                        firstTwoLines = lines(0)
                        If UBound(lines) >= 1 Then
                            firstTwoLines = firstTwoLines & vbLf & lines(1)
                        End If
                    Else
                        firstTwoLines = cellValue
                    End If
                    
                    ' Записываем в лист "Сборка" (добавляем в конец)
                    wsDest.Cells(lastRowDest, 1).Value = sheetName
                    wsDest.Cells(lastRowDest, 2).Value = vCell
                    wsDest.Cells(lastRowDest, 3).Value = firstTwoLines
                    
                    lastRowDest = lastRowDest + 1
                End If
            Next vCell
        End If
    Next wsSrc
    
    ' Если были добавлены данные, добавляем заголовки, если их нет
    If wsDest.Range("A1").Value = "" And lastRowDest > 1 Then
        wsDest.Range("A1").Value = "Исходный лист"
        wsDest.Range("B1").Value = "Адрес ячейки"
        wsDest.Range("C1").Value = "Первые две строки"
        wsDest.Range("A1:C1").Font.Bold = True
    End If
    
    wsDest.Columns("A:C").AutoFit
    
    MsgBox "Готово! Добавлено записей: " & (lastRowDest - IIf(wsDest.Range("A1").Value = "", 1, 2)), vbInformation
End Sub