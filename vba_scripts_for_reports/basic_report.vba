Sub CreateGOST3BlocksWithPageNumbers()
    Dim doc As Document
    Dim i As Integer
    
    Set doc = ActiveDocument
    doc.Content.Delete
    
    ' Параметры страницы A4
    With doc.PageSetup
        .PaperSize = wdPaperA4
        .Orientation = wdOrientPortrait
        .TopMargin = CentimetersToPoints(1.5)
        .BottomMargin = CentimetersToPoints(5#)
        .LeftMargin = CentimetersToPoints(2.5)
        .RightMargin = CentimetersToPoints(1#)
    End With
    
    ' Создаём 3 независимых раздела
    For i = 1 To 3
        If i > 1 Then
            doc.Characters.Last.InsertBreak Type:=wdSectionBreakNextPage
        End If
        
        With doc.Sections(i)
            .PageSetup.DifferentFirstPageHeaderFooter = True
            .PageSetup.BottomMargin = CentimetersToPoints(5#)
            
            ' Сбрасываем нумерацию каждого блока на 1
            With .Headers(wdHeaderFooterFirstPage).PageNumbers
                .RestartNumberingAtSection = True
                .StartingNumber = 1
            End With
            
            ' Отключаем связь колонтитулов между разделами
            If i > 1 Then
                .Headers(wdHeaderFooterFirstPage).LinkToPrevious = False
                .Footers(wdHeaderFooterFirstPage).LinkToPrevious = False
                .Headers(wdHeaderFooterPrimary).LinkToPrevious = False
                .Footers(wdHeaderFooterPrimary).LinkToPrevious = False
            End If
        End With
        
        ' Добавляем 2-ю страницу в блок для наглядности
        doc.Characters.Last.InsertBreak Type:=wdPageBreak
        
        ' 1-я страница блока (большой штамп 40 мм)
        DrawFrameAndStamp doc, doc.Sections(i).Headers(wdHeaderFooterFirstPage), True, i
        
        ' Остальные страницы блока (малый штамп 15 мм)
        DrawFrameAndStamp doc, doc.Sections(i).Headers(wdHeaderFooterPrimary), False, i
    Next i
    
    ' Обновляем все поля нумерации в документе
    doc.Fields.Update
    Dim sec As Section
    For Each sec In doc.Sections
        sec.Headers(wdHeaderFooterFirstPage).Range.Fields.Update
        sec.Headers(wdHeaderFooterPrimary).Range.Fields.Update
    Next sec
    
    MsgBox "Готово! Создано 3 блока с рамками, штампами и автонумерацией по разделам.", vbInformation, "ГОСТ 2.104"
End Sub

Private Sub DrawFrameAndStamp(doc As Document, hdr As HeaderFooter, isBigStamp As Boolean, blockNum As Integer)
    Dim shp As Shape
    Dim tbl As Table
    Dim r As Range
    Dim topPos As Single
    
    hdr.Range.Delete
    
    ' Внешняя рамка по ГОСТ (185 х 287 мм)
    Set shp = hdr.Shapes.AddShape(msoShapeRectangle, _
        Left:=CentimetersToPoints(2#), _
        Top:=CentimetersToPoints(0.5), _
        Width:=CentimetersToPoints(18.5), _
        Height:=CentimetersToPoints(28.7))
        
    With shp
        .RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
        .RelativeVerticalPosition = wdRelativeVerticalPositionPage
        .Left = CentimetersToPoints(2#)
        .Top = CentimetersToPoints(0.5)
        .Fill.Visible = msoFalse
        .Line.Visible = msoTrue
        .Line.ForeColor.RGB = RGB(0, 0, 0)
        .Line.Weight = 1.5
        .WrapFormat.Type = wdWrapNone
    End With
    
    Set r = hdr.Range.Duplicate
    r.Collapse wdCollapseEnd
    
    If isBigStamp Then
        ' Большой штамп (Форма 2, 185 х 40 мм)
        Set tbl = hdr.Range.Tables.Add(Range:=r, NumRows:=8, NumColumns:=9)
        topPos = 25.2
        FormatStampTable tbl, topPos, Array(0.7, 1#, 2.3, 1.5, 1#, 7#, 1.5, 1.5, 2#)
        
        tbl.Cell(1, 6).Merge MergeTo:=tbl.Cell(8, 6)
        tbl.Cell(6, 7).Merge MergeTo:=tbl.Cell(8, 9)
        
        SetCellText tbl.Cell(3, 1), "Изм."
        SetCellText tbl.Cell(3, 2), "Лист"
        SetCellText tbl.Cell(3, 3), "№ докум."
        SetCellText tbl.Cell(3, 4), "Подп."
        SetCellText tbl.Cell(3, 5), "Дата"
        SetCellText tbl.Cell(4, 1), "Разраб."
        SetCellText tbl.Cell(5, 1), "Пров."
        SetCellText tbl.Cell(7, 1), "Н. контр."
        SetCellText tbl.Cell(8, 1), "Утв."
        
        ' Заголовки и автополя для Лит / Лист / Листов
        SetCellText tbl.Cell(4, 7), "Лит.", True
        SetCellText tbl.Cell(4, 8), "Лист", True
        SetCellText tbl.Cell(4, 9), "Листов", True
        
        InsertPageField tbl.Cell(5, 8), wdFieldPage
        InsertPageField tbl.Cell(5, 9), wdFieldSectionPages
        
        SetCellText tbl.Cell(1, 6), "Блок " & blockNum & " (Первый лист)", True
    Else
        ' Малый штамп (Форма 2а, 185 х 15 мм)
        Set tbl = hdr.Range.Tables.Add(Range:=r, NumRows:=3, NumColumns:=7)
        topPos = 27.7
        FormatStampTable tbl, topPos, Array(0.7, 1#, 2.3, 1.5, 1#, 11#, 1#)
        
        tbl.Cell(1, 6).Merge MergeTo:=tbl.Cell(3, 6)
        tbl.Cell(2, 7).Merge MergeTo:=tbl.Cell(3, 7)
        
        SetCellText tbl.Cell(3, 1), "Изм."
        SetCellText tbl.Cell(3, 2), "Лист"
        SetCellText tbl.Cell(3, 3), "№ докум."
        SetCellText tbl.Cell(3, 4), "Подп."
        SetCellText tbl.Cell(3, 5), "Дата"
        SetCellText tbl.Cell(1, 7), "Лист", True
        
        ' Автополе текущего листа раздела
        InsertPageField tbl.Cell(2, 7), wdFieldPage
        
        SetCellText tbl.Cell(1, 6), "Блок " & blockNum & " (Последующие листы)", True
    End If
End Sub

Private Sub FormatStampTable(tbl As Table, topCm As Single, colWidths As Variant)
    Dim c As Integer
    Dim rw As Row
    
    With tbl
        .Rows.WrapAroundText = True
        .Rows.RelativeHorizontalPosition = wdRelativeHorizontalPositionPage
        .Rows.RelativeVerticalPosition = wdRelativeVerticalPositionPage
        .Rows.HorizontalPosition = CentimetersToPoints(2#)
        .Rows.VerticalPosition = CentimetersToPoints(topCm)
        .Rows.AllowOverlap = True
        
        .TopPadding = 0
        .BottomPadding = 0
        .LeftPadding = CentimetersToPoints(0.05)
        .RightPadding = CentimetersToPoints(0.05)
        
        .Borders.Enable = False
        With .Borders(wdBorderTop)
            .LineStyle = wdLineStyleSingle
            .LineWidth = wdLineWidth150pt
            .Color = wdColorBlack
        End With
        With .Borders(wdBorderHorizontal)
            .LineStyle = wdLineStyleSingle
            .LineWidth = wdLineWidth150pt
            .Color = wdColorBlack
        End With
        With .Borders(wdBorderVertical)
            .LineStyle = wdLineStyleSingle
            .LineWidth = wdLineWidth150pt
            .Color = wdColorBlack
        End With
    End With
    
    For c = 0 To UBound(colWidths)
        If c = UBound(colWidths) Then
            tbl.Columns(c + 1).Width = CentimetersToPoints(colWidths(c) - 0.02)
        Else
            tbl.Columns(c + 1).Width = CentimetersToPoints(colWidths(c))
        End If
    Next c
    
    For Each rw In tbl.Rows
        rw.HeightRule = wdRowHeightExactly
        rw.Height = CentimetersToPoints(0.5)
    Next rw
End Sub

Private Sub SetCellText(cl As Cell, txt As String, Optional centerAlign As Boolean = False)
    With cl.Range
        .Text = txt
        .Font.Name = "Times New Roman"
        .Font.Size = 8
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.SpaceAfter = 0
        .ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
        If centerAlign Then .ParagraphFormat.Alignment = wdAlignParagraphCenter
    End With
    cl.VerticalAlignment = wdCellAlignVerticalCenter
End Sub

Private Sub InsertPageField(cl As Cell, fieldType As WdFieldType)
    Dim rng As Range
    Set rng = cl.Range
    rng.Collapse wdCollapseStart
    rng.Fields.Add Range:=rng, Type:=fieldType, PreserveFormatting:=False
    With cl.Range
        .Font.Name = "Times New Roman"
        .Font.Size = 9
        .ParagraphFormat.SpaceBefore = 0
        .ParagraphFormat.SpaceAfter = 0
        .ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
        .ParagraphFormat.Alignment = wdAlignParagraphCenter
    End With
    cl.VerticalAlignment = wdCellAlignVerticalCenter
End Sub
