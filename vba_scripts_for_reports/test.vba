Option Explicit

Sub MakeCourseworkFast()
    Dim doc As Document
    Dim sectionsList As Variant
    Dim i As Integer
    Dim rng As Range
    Dim sec As Section
    Dim origView As WdViewType
    
    Set doc = ActiveDocument
    origView = doc.ActiveWindow.View.Type
    
    ' Отключаем отрисовку и переводим в режим Черновика для максимальной скорости
    Application.ScreenUpdating = False
    doc.ActiveWindow.View.Type = wdNormalView
    
    ' 1. Титульный лист (без рамки)
    Set rng = doc.Content
    rng.Text = "ТИТУЛЬНЫЙ ЛИСТ" & vbCrLf & "(Без рамки)"
    rng.Font.Name = "Times New Roman"
    rng.Font.Size = 14
    rng.ParagraphFormat.Alignment = wdAlignParagraphCenter
    
    ' 2. Список разделов
    sectionsList = Array( _
        "СОДЕРЖАНИЕ", _
        "ВВЕДЕНИЕ", _
        "ГЛАВА 1. НАЗВАНИЕ ПЕРВОЙ ГЛАВЫ", _
        "ГЛАВА 2. НАЗВАНИЕ ВТОРОЙ ГЛАВЫ", _
        "ЗАКЛЮЧЕНИЕ", _
        "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ", _
        "ПРИЛОЖЕНИЕ А" _
    )
    
    For i = LBound(sectionsList) To UBound(sectionsList)
        Set rng = doc.Content
        rng.Collapse wdCollapseEnd
        rng.InsertBreak Type:=wdSectionBreakNextPage
        
        Set rng = doc.Content
        rng.Collapse wdCollapseEnd
        rng.Text = sectionsList(i) & vbCrLf & "Текст первой страницы раздела..." & Chr(12) & "Текст второй страницы раздела (маленькая рамка 15 мм)..."
        
        With doc.Sections(doc.Sections.Count).Range
            .Font.Name = "Times New Roman"
            .Font.Size = 14
            .Paragraphs(1).Range.Bold = True
            .Paragraphs(1).Alignment = wdAlignParagraphCenter
            .Paragraphs(2).Range.Bold = False
            .Paragraphs(2).Alignment = wdAlignParagraphJustify
        End With
    Next i
    
    ' 3. Настраиваем 2-й раздел (создаём эталонные рамки и штампы ОДИН раз)
    Set sec = doc.Sections(2)
    SetupSectionPage sec
    
    DrawBorder sec.Headers(wdHeaderFooterFirstPage)
    DrawBorder sec.Headers(wdHeaderFooterPrimary)
    
    AddBigStamp sec.Footers(wdHeaderFooterFirstPage), CStr(sectionsList(0))
    AddSmallStamp sec.Footers(wdHeaderFooterPrimary)
    
    ' 4. Для остальных разделов (с 3-го по 8-й) мгновенно клонируем готовые колонтитулы!
    For i = 3 To doc.Sections.Count
        Set sec = doc.Sections(i)
        SetupSectionPage sec
        
        ' Копируем внешние рамки и штампы из 2-го раздела без перестройки таблиц
        sec.Headers(wdHeaderFooterFirstPage).Range.FormattedText = doc.Sections(2).Headers(wdHeaderFooterFirstPage).Range.FormattedText
        sec.Headers(wdHeaderFooterPrimary).Range.FormattedText = doc.Sections(2).Headers(wdHeaderFooterPrimary).Range.FormattedText
        sec.Footers(wdHeaderFooterFirstPage).Range.FormattedText = doc.Sections(2).Footers(wdHeaderFooterFirstPage).Range.FormattedText
        sec.Footers(wdHeaderFooterPrimary).Range.FormattedText = doc.Sections(2).Footers(wdHeaderFooterPrimary).Range.FormattedText
        
        ' Обновляем только название текущего раздела в скопированном большом штампе
        PutTxt sec.Footers(wdHeaderFooterFirstPage).Range.Tables(1).Cell(4, 6), CStr(sectionsList(i - 2)), 10, True

    Next i
    
    ' Возвращаем обычный вид разметки страницы и обновляем номера листов
    doc.ActiveWindow.View.Type = origView
    doc.Fields.Update
    Application.ScreenUpdating = True
    MsgBox "Готово! Создано 15 страниц.", vbInformation
End Sub

Private Sub SetupSectionPage(sec As Section)
    With sec.PageSetup
        .PaperSize = wdPaperA4
        .Orientation = wdOrientPortrait
        .LeftMargin = MillimetersToPoints(25)
        .RightMargin = MillimetersToPoints(10)
        .TopMargin = MillimetersToPoints(10)
        .BottomMargin = MillimetersToPoints(22)
        .FooterDistance = MillimetersToPoints(5)
        .HeaderDistance = MillimetersToPoints(5)
        .DifferentFirstPageHeaderFooter = True
    End With
    
    sec.Headers(wdHeaderFooterFirstPage).LinkToPrevious = False
    sec.Headers(wdHeaderFooterPrimary).LinkToPrevious = False
    sec.Footers(wdHeaderFooterFirstPage).LinkToPrevious = False
    sec.Footers(wdHeaderFooterPrimary).LinkToPrevious = False
    
    sec.Headers(wdHeaderFooterFirstPage).Range.Text = ""
    sec.Headers(wdHeaderFooterPrimary).Range.Text = ""
    sec.Footers(wdHeaderFooterFirstPage).Range.Text = ""
    sec.Footers(wdHeaderFooterPrimary).Range.Text = ""
End Sub

Private Sub DrawBorder(hdr As HeaderFooter)
    Dim shp As Shape
    Set shp = hdr.Shapes.AddShape(msoShapeRectangle, _
        MillimetersToPoints(20), MillimetersToPoints(5), _
        MillimetersToPoints(185), MillimetersToPoints(287), hdr.Range)
    shp.RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
    shp.RelativeVerticalPosition = wdRelativeVerticalPositionPage
    shp.Fill.Visible = msoFalse
    shp.Line.ForeColor.RGB = RGB(0, 0, 0)
    shp.Line.Weight = 1.5
    shp.WrapFormat.Type = wdWrapNone
End Sub
Private Sub AddBigStamp(ftr As HeaderFooter, secName As String)
    Dim rng As Range
    Dim tbl As Table
    Dim w As Variant
    Dim r As Integer, c As Integer
    
    Set rng = ftr.Range
    rng.Collapse wdCollapseStart
    Set tbl = ftr.Range.Tables.Add(rng, 8, 9)
    w = Array(7, 10, 23, 15, 10, 70, 15, 15, 20)
    
    SetupTable tbl, w, 8, 252
    
    ' 1. Делаем тонкими (0.5 пт) вспомогательные горизонтальные линии ДО объединения ячеек
    ' Верхние пустые строки в левой части (строки 1 и 2)
    For r = 1 To 2
        For c = 1 To 5
            tbl.Cell(r, c).Borders(wdBorderBottom).LineWidth = wdLineWidth050pt
        Next c
    Next r
    
    ' Строки должностей в левой части (строки 4, 5, 6, 7)
    For r = 4 To 7
        For c = 1 To 5
            tbl.Cell(r, c).Borders(wdBorderBottom).LineWidth = wdLineWidth050pt
        Next c
    Next r
    
    ' Линия под заголовками Лит. / Лист / Листов (4-я строка, столбцы 7-9)
    For c = 7 To 9
        tbl.Cell(4, c).Borders(wdBorderBottom).LineWidth = wdLineWidth050pt
    Next c
    
    ' 2. Объединяем основные ячейки
    tbl.Cell(6, 7).Merge tbl.Cell(8, 9)
    tbl.Cell(4, 6).Merge tbl.Cell(8, 6)
    tbl.Cell(1, 6).Merge tbl.Cell(3, 9)
    
    ' 3. Заполняем текст
    PutTxt tbl.Cell(3, 1), "Изм.", 6
    PutTxt tbl.Cell(3, 2), "Лист", 7
    PutTxt tbl.Cell(3, 3), "№ докум.", 7
    PutTxt tbl.Cell(3, 4), "Подпись", 7
    PutTxt tbl.Cell(3, 5), "Дата", 7
    
    PutTxt tbl.Cell(4, 1), "Разраб.", 6
    PutTxt tbl.Cell(5, 1), "Провер.", 6
    PutTxt tbl.Cell(6, 1), "Реценз.", 6
    PutTxt tbl.Cell(7, 1), "Н. контр.", 6
    PutTxt tbl.Cell(8, 1), "Утверд.", 6
    
    PutTxt tbl.Cell(4, 7), "Лит.", 8
    PutTxt tbl.Cell(4, 8), "Лист", 8
    PutTxt tbl.Cell(4, 9), "Листов", 8
    
    PutField tbl.Cell(5, 8), "PAGE"
    PutField tbl.Cell(5, 9), "NUMPAGES"
    
    PutTxt tbl.Cell(1, 6), "ВКР 00.00.00 0.000-0", 12, True
    PutTxt tbl.Cell(4, 6), secName, 10, True
    PutTxt tbl.Cell(6, 7), "АлтГУ, кафедра ИБ", 9, True
End Sub

Private Sub AddSmallStamp(ftr As HeaderFooter)
    Dim rng As Range
    Dim tbl As Table
    Dim w As Variant
    Dim r As Integer, c As Integer
    
    Set rng = ftr.Range
    rng.Collapse wdCollapseStart
    Set tbl = ftr.Range.Tables.Add(rng, 3, 7)
    w = Array(7, 10, 23, 15, 10, 110, 10)
    
    SetupTable tbl, w, 3, 277
    
    ' 1. Делаем тонкими (0.5 пт) две верхние горизонтальные линии в левой части (строки 1 и 2, столбцы 1-5)
    For r = 1 To 2
        For c = 1 To 5
            tbl.Cell(r, c).Borders(wdBorderBottom).LineWidth = wdLineWidth050pt
        Next c
    Next r
    
    ' 2. Объединяем ячейки
    tbl.Cell(2, 7).Merge tbl.Cell(3, 7)
    tbl.Cell(1, 6).Merge tbl.Cell(3, 6)
    
    ' 3. Заполняем текст
    PutTxt tbl.Cell(3, 1), "Изм.", 6
    PutTxt tbl.Cell(3, 2), "Лист", 7
    PutTxt tbl.Cell(3, 3), "№ докум.", 7
    PutTxt tbl.Cell(3, 4), "Подпись", 7
    PutTxt tbl.Cell(3, 5), "Дата", 7
    PutTxt tbl.Cell(1, 7), "Лист", 7
    
    PutTxt tbl.Cell(1, 6), "ВКР 00.00.00 0.000-0", 12, True
    PutField tbl.Cell(2, 7), "PAGE"
End Sub

Private Sub SetupTable(tbl As Table, w As Variant, rowsCount As Integer, topMM As Double)
    Dim r As Integer, c As Integer
    tbl.AllowAutoFit = False
    tbl.Borders.Enable = False
    tbl.Rows.WrapAroundText = True
    tbl.Rows.HorizontalPosition = MillimetersToPoints(20)
    tbl.Rows.RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
    tbl.Rows.VerticalPosition = MillimetersToPoints(topMM)
    tbl.Rows.RelativeVerticalPosition = wdRelativeVerticalPositionPage
    tbl.Rows.AllowOverlap = True
    tbl.TopPadding = 0
    tbl.BottomPadding = 0
    tbl.LeftPadding = 0
    tbl.RightPadding = 0
    
    ' Базовые границы задаём сплошной основной линией (1.5 пт)
    tbl.Borders(wdBorderTop).LineStyle = wdLineStyleSingle
    tbl.Borders(wdBorderTop).LineWidth = wdLineWidth150pt
    tbl.Borders(wdBorderHorizontal).LineStyle = wdLineStyleSingle
    tbl.Borders(wdBorderHorizontal).LineWidth = wdLineWidth150pt
    tbl.Borders(wdBorderVertical).LineStyle = wdLineStyleSingle
    tbl.Borders(wdBorderVertical).LineWidth = wdLineWidth150pt
    
    For r = 1 To rowsCount
        tbl.Rows(r).HeightRule = wdRowHeightExactly
        tbl.Rows(r).Height = MillimetersToPoints(5)
        For c = 1 To UBound(w) + 1
            With tbl.Cell(r, c)
                .Width = MillimetersToPoints(w(c - 1))
                .VerticalAlignment = wdCellAlignVerticalCenter
                .LeftPadding = 0
                .RightPadding = 0
                .TopPadding = 0
                .BottomPadding = 0
            End With
        Next c
    Next r
End Sub

Private Sub PutTxt(cel As Cell, txt As String, sz As Integer, Optional bld As Boolean = False)
    cel.Range.Text = txt
    cel.Range.Font.Name = "Times New Roman"
    cel.Range.Font.Size = sz
    cel.Range.Font.Bold = bld
    cel.Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
    cel.Range.ParagraphFormat.SpaceBefore = 0
    cel.Range.ParagraphFormat.SpaceAfter = 0
    cel.Range.ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
End Sub

Private Sub PutField(cel As Cell, fName As String)
    Dim rng As Range
    cel.Range.Text = ""
    Set rng = cel.Range
    rng.Collapse wdCollapseStart
    rng.Fields.Add rng, wdFieldEmpty, fName, True
    cel.Range.Font.Name = "Times New Roman"
    cel.Range.Font.Size = 10
    cel.Range.ParagraphFormat.Alignment = wdAlignParagraphCenter
End Sub
