Attribute VB_Name = "modPrintHeaders"
Option Explicit

' Макрос оформления печатных колонтитулов.
' Отмена в любом диалоге выбора изображения означает «пропустить этот слот».
' Правый верхний колонтитул всегда содержит имя файла и номер страницы.

Private Const HEADER_IMAGE_HEIGHT_PT As Double = 28
Private Const FOOTER_IMAGE_HEIGHT_PT As Double = 22

Public Sub ApplyPrintHeadersAndFooters()
    Dim headerLeft As String
    Dim headerCenter As String
    Dim headerRight As String
    Dim footerLeft As String
    Dim footerCenter As String
    Dim footerRight As String
    Dim answer As VbMsgBoxResult
    Dim ws As Worksheet
    Dim appliedCount As Long
    Dim failedCount As Long
    Dim failedNames As String
    Dim oldScreenUpdating As Boolean

    If ActiveWorkbook Is Nothing Then
        MsgBox "Сначала откройте книгу Excel.", vbExclamation
        Exit Sub
    End If

    If TypeName(ActiveSheet) <> "Worksheet" Then
        MsgBox "Выберите лист Excel перед запуском макроса.", vbExclamation
        Exit Sub
    End If

    headerLeft = PickHeaderImage("Левый верхний колонтитул")
    headerCenter = PickHeaderImage("Центральный верхний колонтитул")
    headerRight = PickHeaderImage("Правый верхний колонтитул")
    footerLeft = PickHeaderImage("Левый нижний колонтитул")
    footerCenter = PickHeaderImage("Центральный нижний колонтитул")
    footerRight = PickHeaderImage("Правый нижний колонтитул")

    answer = MsgBox( _
        "Применить оформление ко всем листам книги?" & vbCrLf & vbCrLf & _
        "Да — ко всем листам" & vbCrLf & _
        "Нет — только к активному листу" & vbCrLf & _
        "Отмена — завершить работу", _
        vbYesNoCancel + vbQuestion, "Область применения")

    If answer = vbCancel Then Exit Sub

    oldScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    On Error GoTo FatalError

    If answer = vbYes Then
        For Each ws In ActiveWorkbook.Worksheets
            If ApplyToOneSheet(ws, headerLeft, headerCenter, headerRight, _
                               footerLeft, footerCenter, footerRight) Then
                appliedCount = appliedCount + 1
            Else
                failedCount = failedCount + 1
                failedNames = failedNames & vbCrLf & "• " & ws.Name
            End If
        Next ws
    Else
        Set ws = ActiveSheet
        If ApplyToOneSheet(ws, headerLeft, headerCenter, headerRight, _
                           footerLeft, footerCenter, footerRight) Then
            appliedCount = 1
        Else
            failedCount = 1
            failedNames = vbCrLf & "• " & ws.Name
        End If
    End If

    Application.ScreenUpdating = oldScreenUpdating

    If failedCount = 0 Then
        MsgBox "Готово! Оформлено листов: " & appliedCount & ".", vbInformation
    Else
        MsgBox "Оформлено листов: " & appliedCount & "." & vbCrLf & _
               "Листы с ошибками: " & failedCount & failedNames, vbExclamation
    End If
    Exit Sub

FatalError:
    Application.ScreenUpdating = oldScreenUpdating
    MsgBox "Ошибка при оформлении колонтитулов: " & Err.Description, vbCritical
End Sub

Private Function PickHeaderImage(ByVal slotName As String) As String
    Dim selectedFile As Variant

    selectedFile = Application.GetOpenFilename( _
        FileFilter:="Файлы изображений (*.png;*.jpg;*.jpeg;*.bmp;*.gif),*.png;*.jpg;*.jpeg;*.bmp;*.gif", _
        Title:=slotName & " — выберите изображение (Отмена — пропустить)")

    If VarType(selectedFile) = vbBoolean Then
        PickHeaderImage = vbNullString
    Else
        PickHeaderImage = CStr(selectedFile)
    End If
End Function

Private Function ApplyToOneSheet( _
    ByVal ws As Worksheet, _
    ByVal headerLeft As String, _
    ByVal headerCenter As String, _
    ByVal headerRight As String, _
    ByVal footerLeft As String, _
    ByVal footerCenter As String, _
    ByVal footerRight As String) As Boolean

    On Error GoTo ApplyError

    With ws.PageSetup
        ' Единый вариант колонтитулов для всех страниц листа.
        .DifferentFirstPageHeaderFooter = False
        .OddAndEvenPagesHeaderFooter = False

        ' Верхний колонтитул.
        .LeftHeader = vbNullString
        .CenterHeader = vbNullString
        .RightHeader = "&F" & vbLf & "Страница &P из &N"

        If Len(headerLeft) > 0 Then
            SetHeaderPicture .LeftHeaderPicture, headerLeft, HEADER_IMAGE_HEIGHT_PT
            .LeftHeader = "&G"
        End If

        If Len(headerCenter) > 0 Then
            SetHeaderPicture .CenterHeaderPicture, headerCenter, HEADER_IMAGE_HEIGHT_PT
            .CenterHeader = "&G"
        End If

        If Len(headerRight) > 0 Then
            SetHeaderPicture .RightHeaderPicture, headerRight, HEADER_IMAGE_HEIGHT_PT
            .RightHeader = "&G" & vbLf & "&F" & vbLf & "Страница &P из &N"
        End If

        ' Нижний колонтитул.
        .LeftFooter = vbNullString
        .CenterFooter = vbNullString
        .RightFooter = vbNullString

        If Len(footerLeft) > 0 Then
            SetHeaderPicture .LeftFooterPicture, footerLeft, FOOTER_IMAGE_HEIGHT_PT
            .LeftFooter = "&G"
        End If

        If Len(footerCenter) > 0 Then
            SetHeaderPicture .CenterFooterPicture, footerCenter, FOOTER_IMAGE_HEIGHT_PT
            .CenterFooter = "&G"
        End If

        If Len(footerRight) > 0 Then
            SetHeaderPicture .RightFooterPicture, footerRight, FOOTER_IMAGE_HEIGHT_PT
            .RightFooter = "&G"
        End If
    End With

    ApplyToOneSheet = True
    Exit Function

ApplyError:
    ApplyToOneSheet = False
End Function

Private Sub SetHeaderPicture( _
    ByVal pictureObject As Object, _
    ByVal imagePath As String, _
    ByVal targetHeight As Double)

    With pictureObject
        .Filename = imagePath
        .LockAspectRatio = True
        .Height = targetHeight
    End With
End Sub
