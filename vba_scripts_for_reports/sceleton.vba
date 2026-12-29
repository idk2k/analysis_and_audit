Sub CreateEmptyCourseworkSkeleton()
    Dim doc As Document
    Dim sectionsList As Variant
    Dim i As Integer
    Dim rng As Range
    
    Set doc = ActiveDocument
    Set rng = doc.Content
    rng.Collapse wdCollapseEnd
    
    ' 1. Заполняем 1-й лист (Титульный лист без рамки)
    rng.Text = "ТИТУЛЬНЫЙ ЛИСТ" & vbCrLf & "(Оформите титульник здесь — рамка на него не ставится)"
    rng.Font.Name = "Times New Roman"
    rng.Font.Size = 14
    rng.ParagraphFormat.Alignment = wdAlignParagraphCenter
    
    ' Список всех разделов, которые должны начинаться с новой страницы и большой рамки
    sectionsList = Array("СОДЕРЖАНИЕ", "ВВЕДЕНИЕ", "ГЛАВА 1. НАЗВАНИЕ ПЕРВОЙ ГЛАВЫ", "ГЛАВА 2. НАЗВАНИЕ ВТОРОЙ ГЛАВЫ", "ЗАКЛЮЧЕНИЕ", "СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ")
    
    ' 2. Создаём каждый раздел с новой страницы
    For i = LBound(sectionsList) To UBound(sectionsList)
        Set rng = doc.Content
        rng.Collapse wdCollapseEnd
        
        ' Вставляем разрыв раздела со следующей страницы
        rng.InsertBreak Type:=wdSectionBreakNextPage
        
        ' Переходим в новый раздел и пишем заголовок
        Set rng = doc.Content
        rng.Collapse wdCollapseEnd
        rng.Text = sectionsList(i) & vbCrLf & "Текст раздела..." & vbCrLf
        
        ' Форматируем заголовок (первый абзац нового раздела)
        With doc.Sections(doc.Sections.Count).Range.Paragraphs(1)
            .Range.Font.Name = "Times New Roman"
            .Range.Font.Size = 14
            .Range.Font.Bold = True
            .Alignment = wdAlignParagraphCenter
        End With
        
        ' Форматируем обычный текст (второй абзац)
        With doc.Sections(doc.Sections.Count).Range.Paragraphs(2)
            .Range.Font.Name = "Times New Roman"
            .Range.Font.Size = 14
            .Range.Font.Bold = False
            .Alignment = wdAlignParagraphJustify
            .FirstLineIndent = MillimetersToPoints(12.5)
        End With
    Next i
    
    MsgBox "Каркас курсовой создан! Теперь запустите основной скрипт для добавления рамок.", vbInformation
End Sub
