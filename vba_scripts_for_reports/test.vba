Option Explicit

Sub BuildFullGOSTDocument()
    Dim doc As Document
    Dim sec As Section
    Dim i As Integer
    Dim headings As Variant
    Dim h As Variant
    
    Set doc = ActiveDocument
    Application.ScreenUpdating = False
    
    ' 1. Список заголовков, перед которыми нужно начать новый раздел с большой рамкой
    headings = Array("СОДЕРЖАНИЕ", "ВВЕДЕНИЕ", "ГЛАВА 1", "ГЛАВА 2", "ГЛАВА 3", "ЗАКЛЮЧЕНИЕ", "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", "СПИСОК ЛИТЕРАТУРЫ")
    
    ' Расставляем разрывы разделов перед каждой главой
    For Each h In headings
        InsertSectionBreakBeforeText doc, CStr(h)
    Next h
    
    ' 2. Настраиваем все разделы, начиная со 2-го (1-й раздел — титульный лист без рамки)
    For i = 2 To doc.Sections.Count
        Set sec = doc.Sections(i)
        
        ' Настройка полей по ГОСТ (слева 20 мм, остальные по 5 мм, отступ текста от рамки)
        With sec.PageSetup
            .PaperSize = wdPaperA4
            .Orientation = wdOrientPortrait
            .LeftMargin = MillimetersToPoints(25)   ' 20 мм рамка + 5 мм отступ текста
            .RightMargin = MillimetersToPoints(10)  ' 5 мм рамка + 5 мм отступ текста
            .TopMargin = MillimetersToPoints(10)    ' 5 мм рамка + 5 мм отступ текста
            .BottomMargin = MillimetersToPoints(25) ' Место под маленький штамп (15 мм + 5 мм + 5 мм)
            .FooterDistance = MillimetersToPoints(5)
            .HeaderDistance = MillimetersToPoints(5)
            .DifferentFirstPageHeaderFooter = True
        End With
        
        ' Отключаем наследование колонтитулов от предыдущих разделов
        sec.Headers(wdHeaderFooterFirstPage).LinkToPrevious = False
        sec.Headers(wdHeaderFooterPrimary).LinkToPrevious = False
        sec.Footers(wdHeaderFooterFirstPage).LinkToPrevious = False
        sec.Footers(wdHeaderFooterPrimary).LinkToPrevious = False
        
        ' Очищаем старые колонтитулы
        sec.Headers(wdHeaderFooterFirstPage).Range.Delete
        sec.Headers(wdHeaderFooterPrimary).Range.Delete
        sec.Footers(wdHeaderFooterFirstPage).Range.Delete
        sec.Footers(wdHeaderFooterPrimary).Range.Delete
        
        ' Рисуем внешнюю рамку страницы (20 мм слева, по 5 мм сверху/справа/снизу)
        DrawOuterBorder sec.Headers(wdHeaderFooterFirstPage)
        DrawOuterBorder sec.Headers(wdHeaderFooterPrimary)
        
        ' Вставляем БОЛЬШОЙ штамп (40 мм) на 1-ю страницу раздела
        CreateBigStamp sec.Footers(wdHeaderFooterFirstPage)
        
        ' Вставляем МАЛЕНЬКИЙ штамп (15 мм) на остальные страницы раздела
        CreateSmallStamp sec.Footers(wdHeaderFooterPrimary)
    Next i
    
    doc.Fields.Update
    Application.ScreenUpdating = True
    MsgBox "Готово! Разделы, внешние рамки и штампы по ГОСТ установлены.", vbInformation
End Sub

' --- Поиск заголовков и вставка разрыва раздела ---
Private Sub InsertSectionBreakBeforeText(doc As Document, targetText As String)
    Dim rng As Range
    Set rng = doc.Content
    
    With rng.Find
        .ClearFormatting
        .Text = targetText
        .MatchCase = False
        .MatchWholeWord = False
        Do While .Execute
            ' Проверяем, что найденное слово стоит в начале абзаца (это заголовок, а не упоминание в тексте)
            If rng.Start = rng.Paragraphs(1).Range.Start Then
                ' Если перед абзацем ещё нет разрыва раздела — ставим его
                If rng.Start > 10 Then
                    Dim prevChar As String
                    prevChar = doc.Range(rng.Start - 1, rng.Start).Text
                    If prevChar <> Chr(12) Then
                        rng.Collapse wdCollapseStart
                        rng.InsertBreak Type:=wdSectionBreakNextPage
                        rng.MoveStart wdCharacter, 2
                    End If
                End If
            End If
            rng.Collapse wdCollapseEnd
        Loop
    End With
End Sub

' --- Внешняя рамка листа (прямоугольник в колонтитуле, привязанный к краю страницы) ---
Private Sub DrawOuterBorder(hdr As HeaderFooter)
    Dim shp As Shape
    ' Формат А4: 210 x 297 мм. Рамка: отступ слева 20 мм, сверху 5 мм, ширина 185 мм, высота 287 мм
    Set shp = hdr.Shapes.AddShape(msoShapeRectangle, _
        Left:=MillimetersToPoints(20), _
        Top:=MillimetersToPoints(5), _
        Width:=MillimetersToPoints(185), _
        Height:=MillimetersToPoints(287), _
        Anchor:=hdr.Range)
        
    With shp
        .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
        .RelativeVerticalPosition = wdRelativeVerticalPositionPage
        .Fill.Visible = msoFalse
        .Line.Visible = msoTrue
        .Line.ForeColor.RGB = RGB(0, 0, 0)
        .Line.Weight = 1.5
        .WrapFormat.Type = wdWrapNone
    End With
End Sub

' --- БОЛЬШОЙ ШТАМП (Форма 2, 185 x 40 мм) ---
Private Sub CreateBigStamp(ftr As HeaderFooter)
    Dim tbl As Table
    Dim r As Integer, c As Integer
    Dim colWidths As Variant
    
    ' Создаём таблицу 8 строк x 9 столбцов
    Set tbl = ftr.Tables.Add(Range:=ftr.Range, NumRows:=8, NumColumns:=9)
    colWidths = Array(7, 10, 23, 15, 10, 70, 15, 15, 20) ' Сумма = 185 мм
    
    FormatStampTable tbl, colWidths, 8
    
    ' Объединение ячеек по ГОСТ 2.104 (Форма 2)
    ' Правый блок (наименование, обозначение, листы, вуз)
    tbl.Cell(1, 6).Merge MergeTo:=tbl.Cell(3, 9) ' Обозначение документа (ВКР...)
    tbl.Cell(4, 6).Merge MergeTo:=tbl.Cell(8, 6) ' Наименование работы / главы
    
    tbl.Cell(4, 7).Merge MergeTo:=tbl.Cell(4, 7) ' Лит.
    tbl.Cell(4, 8).Merge MergeTo:=tbl.Cell(4, 8) ' Лист
    tbl.Cell(4, 9).Merge MergeTo:=tbl.Cell(4, 9) ' Листов
    
    tbl.Cell(5, 7).Merge MergeTo:=tbl.Cell(5, 7) ' Поле Лит.
    tbl.Cell(5, 8).Merge MergeTo:=tbl.Cell(5, 8) ' Поле Лист
    tbl.Cell(5, 9).Merge MergeTo:=tbl.Cell(5, 9) ' Поле Листов
    
    tbl.Cell(6, 7).Merge MergeTo:=tbl.Cell(8, 9) ' Название вуза / кафедры
    
    ' Заполнение подписей граф
    SetCellText tbl.Cell(3, 1), "Изм.", 8
    SetCellText tbl.Cell(3, 2), "Лист", 8
    SetCellText tbl.Cell(3, 3), "№ докум.", 8
    SetCellText tbl.Cell(3, 4), "Подпись", 8
    SetCellText tbl.Cell(3, 5), "Дата", 8
    
    SetCellText tbl.Cell(4, 1), "Разраб.", 8
    SetCellText tbl.Cell(5, 1), "Провер.", 8
    SetCellText tbl.Cell(6, 1), "Реценз.", 8
    SetCellText tbl.Cell(7, 1), "Н. контр.", 8
    SetCellText tbl.Cell(8, 1), "Утверд.", 8
    
    SetCellText tbl.Cell(4, 7), "Лит.", 8
    SetCellText tbl.Cell(4, 8), "Лист", 8
    SetCellText tbl.Cell(4, 9), "Листов", 8
    
    ' Вставляем автоматические поля страниц в ячейки Лист и Листов
    InsertPageField tbl.Cell(5, 8), "PAGE"
    InsertPageField tbl.Cell(5, 9), "NUMPAGES"
    
    ' Заглушки для ваших данных (отредактируйте под себя прямо в коде или в Word)
    SetCellText tbl.Cell(1, 6), "ВКР 00.00.00 0.000-0", 12, True
    SetCellText tbl.Cell(4, 6), "НАИМЕНОВАНИЕ РАЗДЕЛА", 11, True
    SetCellText tbl.Cell(6, 7), "АлтГУ, кафедра ИБ", 9, True
End Sub

' --- МАЛЕНЬКИЙ ШТАМП (Форма 2а, 185 x 15 мм) ---
Private Sub CreateSmallStamp(ftr As HeaderFooter)
    Dim tbl As Table
    Dim colWidths As Variant
    
    ' Создаём таблицу 3 строки x 7 столбцов
    Set tbl = ftr.Tables.Add(Range:=ftr.Range, NumRows:=3, NumColumns:=7)
    colWidths = Array(7, 10, 23, 15, 10, 110, 10) ' Сумма = 185 мм
    
    FormatStampTable tbl, colWidths, 3
    
    ' Объединение ячеек по ГОСТ 2.104 (Форма 2а)
    tbl.Cell(1, 6).Merge MergeTo:=tbl.Cell(3, 6) ' Обозначение документа
    tbl.Cell(2, 7).Merge MergeTo:=tbl.Cell(3, 7) ' Номер листа
    
    ' Заполнение текста
    SetCellText tbl.Cell(3, 1), "Изм.", 8
    SetCellText tbl.Cell(3, 2), "Лист", 8
    SetCellText tbl.Cell(3, 3), "№ докум.", 8
    SetCellText tbl.Cell(3, 4), "Подпись", 8
    SetCellText tbl.Cell(3, 5), "Дата", 8
    SetCellText tbl.Cell(1, 7), "Лист", 8
    
    SetCellText tbl.Cell(1, 6), "ВКР 00.00.00 0.000-0", 12, True
    InsertPageField tbl.Cell(2, 7), "PAGE"
End Sub

' --- Базовое форматирование таблицы штампа ---
Private Sub FormatStampTable(tbl As Table, colWidths As Variant, numRows As Integer)
    Dim r As Integer, c As Integer
    
    With tbl
        .Rows.WrapAroundText = True
        .Rows.HorizontalPosition = MillimetersToPoints(20)
        .Rows.RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
        .Rows.VerticalPosition = wdTableBottom
        .Rows.RelativeVerticalPosition = wdRelativeVerticalPositionMargin
        .Rows.AllowOverlap = True
        
        .TopPadding = 0
        .BottomPadding = 0
        .LeftPadding = MillimetersToPoints(1)
        .RightPadding = MillimetersToPoints(1)
        
        ' Все границы толстые (1.5 пт)
        .Borders.InsideLineStyle = wdLineStyleSingle
        .Borders.OutsideLineStyle = wdLineStyleSingle
        .Borders.InsideLineWidth = wdLineWidth150pt
        .Borders.OutsideLineWidth = wdLineWidth150pt
    End With
    
    ' Выставляем высоту каждой строки ровно 5 мм и ширину столбцов
    For r = 1 To numRows
        tbl.Rows(r).HeightRule = wdRowHeightExactly
        tbl.Rows(r).Height = MillimetersToPoints(5)
        For c = 1 To UBound(colWidths) + 1
            tbl.Cell(r, c).Width = MillimetersToPoints(colWidths(c - 1))
            tbl.Cell(r, c).VerticalAlignment = wdCellAlignVerticalCenter
        Next c
    Next r
End Sub

Private Sub SetCellText(cel As Cell, txt As String, fSize As Integer, Optional isBold As Boolean = False)
    cel.Range.Text = txt
    With cel.Range.Font
        .Name = "Times New Roman"
        .Size = fSize
        .Bold = isBold
    End With
    cel.Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
    cel.Range.ParagraphFormat.SpaceBefore = 0
    cel.Range.ParagraphFormat.SpaceAfter = 0
    cel.Range.ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
End Sub

Private Sub InsertPageField(cel As Cell, fieldName As String)
    cel.Range.Text = ""
    cel.Range.Fields.Add Range:=cel.Range, Type:=wdFieldEmpty, Text:=fieldName, PreserveFormatting:=True
    With cel.Range.Font
        .Name = "Times New Roman"
        .Size = 10
    End With
    cel.Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
End Sub