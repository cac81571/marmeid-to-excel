Attribute VB_Name = "MermaidSequenceToShapes"
Option Explicit

' Mermaid シーケンス図（最小） -> Excel オートシェイプ変換
' アクティブシートの A 列に sequenceDiagram を書いて MermaidSequenceToShapes を実行する。
' 対応: participant / actor、->> と -->>、未宣言 ID の自動追加。
' お手本図形のシート名は、記法シートの「設定シート」の右のセル。空なら「設定」。

Private Const SETTING_SHEET As String = "設定"
Private Const NOTATION_SHEET As String = "記法"

Private Const TPL_ACTOR As String = "tpl_seq_actor"
Private Const TPL_LIFELINE As String = "tpl_seq_lifeline"
Private Const TPL_MSG As String = "tpl_seq_msg"
Private Const TPL_MSG_DOT As String = "tpl_seq_msg_dot"

' 配置の初期値（ポイント）。記法シートの sequenceDiagram 行が空のときに使う
Private Const ORIGIN_LEFT As Single = 80
Private Const ORIGIN_TOP As Single = 40
Private Const ACTOR_GAP As Single = 160
Private Const MSG_START_GAP As Single = 40
Private Const MSG_ROW_GAP As Single = 50
Private Const LIFELINE_EXTRA As Single = 40

Private PlaceOriginLeft As Single
Private PlaceOriginTop As Single
Private PlaceActorGap As Single
Private PlaceMsgRowGap As Single

Sub MermaidSequenceToShapes()
    Dim ws As Worksheet: Set ws = ActiveSheet
    Dim cfgName As String, layoutErr As String
    Dim actors As Object, actorOrder As Collection, msgs As Collection
    Dim r As Long, s As String, seenHeader As Boolean, lineKind As String
    Dim miss As String

    If Not LoadSeqLayout(layoutErr) Then
        MsgBox layoutErr, vbExclamation
        Exit Sub
    End If

    cfgName = SETTING_SHEET
    If SheetExists(NOTATION_SHEET) Then cfgName = SettingSheetName()
    If Not SheetExists(cfgName) Then
        MsgBox "設定シート「" & cfgName & "」がありません。" & vbCrLf & _
               "「記法」シートの「設定シート」の右のセルを確認してください。", vbExclamation
        Exit Sub
    End If

    Set actors = CreateObject("Scripting.Dictionary")
    Set actorOrder = New Collection
    Set msgs = New Collection

    For r = 1 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        s = Trim(CStr(ws.Cells(r, 1).Value & ""))
        If s = "" Then GoTo NextRow

        lineKind = ClassifySeqLine(s)
        If lineKind = "bad" Then
            ws.Cells(r, 1).Interior.Color = RGB(255, 192, 203)
            GoTo NextRow
        End If
        If ws.Cells(r, 1).Interior.Color = RGB(255, 192, 203) Then ws.Cells(r, 1).Interior.ColorIndex = xlNone

        Select Case lineKind
            Case "header"
                seenHeader = True
            Case "participant"
                If Not AddParticipant(s, actors, actorOrder) Then
                    ws.Cells(r, 1).Interior.Color = RGB(255, 192, 203)
                End If
            Case "message"
                If Not AddMessage(s, actors, actorOrder, msgs) Then
                    ws.Cells(r, 1).Interior.Color = RGB(255, 192, 203)
                End If
        End Select
NextRow:
    Next

    If Not seenHeader Then
        MsgBox "A 列に sequenceDiagram がありません。", vbExclamation
        Exit Sub
    End If
    If actorOrder.Count = 0 Then
        MsgBox "参加者がありません。", vbExclamation
        Exit Sub
    End If

    Dim cfg As Worksheet: Set cfg = Worksheets(cfgName)
    If FindTemplate(cfg, TPL_ACTOR) Is Nothing Then miss = miss & TPL_ACTOR & vbCrLf
    If FindTemplate(cfg, TPL_LIFELINE) Is Nothing Then miss = miss & TPL_LIFELINE & vbCrLf
    If FindTemplate(cfg, TPL_MSG) Is Nothing Then miss = miss & TPL_MSG & vbCrLf
    If FindTemplate(cfg, TPL_MSG_DOT) Is Nothing Then miss = miss & TPL_MSG_DOT & vbCrLf
    If miss <> "" Then
        MsgBox "シート「" & cfg.Name & "」に、次の名前のお手本図形がありません。" & vbCrLf & vbCrLf & miss, vbExclamation
        Exit Sub
    End If

    DrawSequence ws, cfg, actors, actorOrder, msgs
End Sub

' header / participant / message / skip / bad
Private Function ClassifySeqLine(ByVal s As String) As String
    Dim re As Object, low As String
    low = LCase$(s)
    If low = "sequencediagram" Or Left$(low, 15) = "sequencediagram " Then
        ClassifySeqLine = "header"
        Exit Function
    End If
    If Left$(low, 9) = "flowchart" Or Left$(low, 5) = "graph" Then
        ClassifySeqLine = "bad"
        Exit Function
    End If
    If Left$(s, 2) = "%%" Then
        ClassifySeqLine = "skip"
        Exit Function
    End If
    If Left$(low, 11) = "participant" Or Left$(low, 5) = "actor" Then
        ClassifySeqLine = "participant"
        Exit Function
    End If
    Set re = CreateObject("VBScript.RegExp")
    re.IgnoreCase = True
    ' ID に - を含めると B-->>A が B- と ->> に分かれるので、ID は英数字と _ . のみ
    re.Pattern = "^[A-Za-z_][A-Za-z0-9_.]*\s*(-->>|->>)\s*[A-Za-z_][A-Za-z0-9_.]*(\s*:.*)?$"
    If re.Test(s) Then
        ClassifySeqLine = "message"
        Exit Function
    End If
    re.Pattern = "(-->>|->>|-->|->|--x|-x)"
    If re.Test(s) Then
        ClassifySeqLine = "bad"
        Exit Function
    End If
    ClassifySeqLine = "skip"
End Function

Private Function AddParticipant(ByVal s As String, actors As Object, actorOrder As Collection) As Boolean
    Dim re As Object, m As Object, id As String, label As String
    Set re = CreateObject("VBScript.RegExp")
    re.IgnoreCase = True
    re.Pattern = "^(participant|actor)\s+([A-Za-z_][A-Za-z0-9_.]*)(?:\s+as\s+(.+))?$"
    Set m = re.Execute(s)
    If m.Count = 0 Then Exit Function
    id = m(0).SubMatches(1)
    label = Trim$(m(0).SubMatches(2) & "")
    If label = "" Then label = id
    EnsureActor actors, actorOrder, id, label
    AddParticipant = True
End Function

Private Function AddMessage(ByVal s As String, actors As Object, actorOrder As Collection, msgs As Collection) As Boolean
    Dim re As Object, m As Object
    Dim src As String, dst As String, op As String, label As String, tpl As String
    Set re = CreateObject("VBScript.RegExp")
    re.IgnoreCase = True
    re.Pattern = "^([A-Za-z_][A-Za-z0-9_.]*)\s*(-->>|->>)\s*([A-Za-z_][A-Za-z0-9_.]*)(?:\s*:\s*(.*))?$"
    Set m = re.Execute(s)
    If m.Count = 0 Then Exit Function
    src = m(0).SubMatches(0)
    op = m(0).SubMatches(1)
    dst = m(0).SubMatches(2)
    label = Trim$(m(0).SubMatches(3) & "")
    If src = dst Then Exit Function
    EnsureActor actors, actorOrder, src, src
    EnsureActor actors, actorOrder, dst, dst
    If op = "-->>" Then tpl = TPL_MSG_DOT Else tpl = TPL_MSG
    msgs.Add src & vbLf & dst & vbLf & tpl & vbLf & label
    AddMessage = True
End Function

Private Sub EnsureActor(actors As Object, actorOrder As Collection, ByVal id As String, ByVal label As String)
    If actors.Exists(id) Then Exit Sub
    actors(id) = label
    actorOrder.Add id
End Sub

Private Sub DrawSequence(ws As Worksheet, cfg As Worksheet, actors As Object, actorOrder As Collection, msgs As Collection)
    Dim centers As Object: Set centers = CreateObject("Scripting.Dictionary")
    Dim actorSh As Object: Set actorSh = CreateObject("Scripting.Dictionary")
    Dim id, i As Long, sh As Shape, c As Shape
    Dim leftAt As Single, y As Single, lifeBottom As Single
    Dim e As Variant, src As String, dst As String, tplName As String, label As String
    Dim srcX As Single, dstX As Single
    Dim failNo As Long, failSrc As String, failDesc As String

    On Error GoTo Fail
    Application.ScreenUpdating = False

    leftAt = PlaceOriginLeft
    For i = 1 To actorOrder.Count
        id = CStr(actorOrder(i))
        Set sh = CopyShape(FindTemplate(cfg, TPL_ACTOR), ws)
        sh.Name = "seq_actor_" & id
        sh.Left = leftAt
        sh.Top = PlaceOriginTop
        sh.TextFrame2.TextRange.Text = CStr(actors(id))
        Set actorSh(id) = sh
        centers(id) = sh.Left + sh.Width / 2
        leftAt = leftAt + PlaceActorGap
    Next

    Set sh = actorSh(CStr(actorOrder(1)))
    lifeBottom = sh.Top + sh.Height + MSG_START_GAP + msgs.Count * PlaceMsgRowGap + LIFELINE_EXTRA

    For i = 1 To actorOrder.Count
        id = CStr(actorOrder(i))
        Set sh = actorSh(id)
        Set c = AddLineFromTemplate(FindTemplate(cfg, TPL_LIFELINE), ws, _
            CSng(centers(id)), sh.Top + sh.Height, CSng(centers(id)), lifeBottom)
        c.Name = "seq_life_" & id
    Next

    y = sh.Top + sh.Height + MSG_START_GAP
    For Each e In msgs
        src = MsgPart(CStr(e), 0)
        dst = MsgPart(CStr(e), 1)
        tplName = MsgPart(CStr(e), 2)
        label = MsgPart(CStr(e), 3)
        srcX = CSng(centers(src))
        dstX = CSng(centers(dst))
        Set c = AddLineFromTemplate(FindTemplate(cfg, tplName), ws, srcX, y, dstX, y)
        c.Name = "seq_msg_" & src & "_" & dst
        AddMsgLabel ws, srcX, dstX, y, label
        y = y + PlaceMsgRowGap
    Next

    Application.ScreenUpdating = True
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    failNo = Err.Number: failSrc = Err.Source: failDesc = Err.Description
    Err.Raise failNo, failSrc, failDesc
End Sub

' 始点・終点つきで線を作り、お手本の線の見た目を写す
Private Function AddLineFromTemplate(tpl As Shape, dest As Worksheet, _
    ByVal x1 As Single, ByVal y1 As Single, ByVal x2 As Single, ByVal y2 As Single) As Shape
    Dim sh As Shape, connType As Long
    If tpl.Connector Then
        connType = tpl.ConnectorFormat.Type
    Else
        connType = msoConnectorStraight
    End If
    Set sh = dest.Shapes.AddConnector(connType, x1, y1, x2, y2)
    On Error Resume Next
    sh.Line.DashStyle = tpl.Line.DashStyle
    sh.Line.EndArrowheadStyle = tpl.Line.EndArrowheadStyle
    sh.Line.BeginArrowheadStyle = tpl.Line.BeginArrowheadStyle
    sh.Line.Weight = tpl.Line.Weight
    sh.Line.ForeColor.RGB = tpl.Line.ForeColor.RGB
    On Error GoTo 0
    Set AddLineFromTemplate = sh
End Function

Private Sub AddMsgLabel(ws As Worksheet, ByVal x1 As Single, ByVal x2 As Single, ByVal y As Single, ByVal label As String)
    Dim tb As Shape, midX As Single
    If label = "" Then Exit Sub
    midX = (x1 + x2) / 2
    Set tb = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, midX - 20, y - 18, 40, 16)
    tb.Line.Visible = msoFalse
    tb.Fill.Visible = msoTrue
    tb.Fill.ForeColor.RGB = RGB(255, 255, 255)
    With tb.TextFrame2
        .WordWrap = msoFalse
        .AutoSize = msoAutoSizeShapeToFitText
        .MarginLeft = 2
        .MarginRight = 2
        .MarginTop = 0
        .MarginBottom = 0
        .VerticalAnchor = msoAnchorMiddle
        .TextRange.Text = label
        .TextRange.Font.Size = 11
        .TextRange.ParagraphFormat.Alignment = msoAlignCenter
    End With
    tb.Left = midX - tb.Width / 2
    tb.Top = y - tb.Height - 2
End Sub

Private Function MsgPart(ByVal item As String, ByVal index As Long) As String
    Dim parts
    parts = Split(item, vbLf)
    If index >= LBound(parts) And index <= UBound(parts) Then MsgPart = parts(index)
End Function

Private Function FindTemplate(cfg As Worksheet, ByVal name As String) As Shape
    Dim sh As Shape
    For Each sh In cfg.Shapes
        If StrComp(sh.Name, name, vbTextCompare) = 0 Then
            Set FindTemplate = sh
            Exit Function
        End If
    Next
End Function

Private Function CopyShape(tpl As Shape, dest As Worksheet) As Shape
    Dim sh As Shape
    Set sh = dest.Shapes.AddShape(tpl.AutoShapeType, 0, 0, tpl.Width, tpl.Height)
    tpl.PickUp
    sh.Apply
    With sh.TextFrame2
        .HorizontalAnchor = tpl.TextFrame2.HorizontalAnchor
        .VerticalAnchor = tpl.TextFrame2.VerticalAnchor
        .TextRange.Font.Size = tpl.TextFrame2.TextRange.Font.Size
        .TextRange.Font.Fill.ForeColor.RGB = tpl.TextFrame2.TextRange.Font.Fill.ForeColor.RGB
        .TextRange.Font.NameFarEast = tpl.TextFrame2.TextRange.Font.NameFarEast
    End With
    Set CopyShape = sh
End Function

' 記法シートの sequenceDiagram 行から配置を読む。空欄は初期値のまま
Private Function LoadSeqLayout(ByRef errMsg As String) As Boolean
    Dim ws As Worksheet
    Dim headerRow As Long, dataRow As Long, c As Long, r As Long
    Dim noteCol As Long, leftCol As Long, topCol As Long, gapCol As Long, msgCol As Long

    PlaceOriginLeft = ORIGIN_LEFT
    PlaceOriginTop = ORIGIN_TOP
    PlaceActorGap = ACTOR_GAP
    PlaceMsgRowGap = MSG_ROW_GAP
    LoadSeqLayout = True

    If Not SheetExists(NOTATION_SHEET) Then Exit Function
    Set ws = Worksheets(NOTATION_SHEET)

    noteCol = 0
    For headerRow = 1 To 15
        For c = 1 To 30
            If CellText(ws, headerRow, c) = "記法" Then
                If LCase$(CellText(ws, headerRow + 1, c)) = "sequencediagram" _
                    Or HeaderCol(ws, headerRow, "開始 Left") > 0 _
                    Or HeaderCol(ws, headerRow, "参加者間隔") > 0 Then
                    noteCol = c
                    Exit For
                End If
            End If
        Next
        If noteCol > 0 Then Exit For
    Next
    If noteCol = 0 Then Exit Function

    leftCol = HeaderCol(ws, headerRow, "開始 Left")
    topCol = HeaderCol(ws, headerRow, "開始 Top")
    gapCol = HeaderCol(ws, headerRow, "参加者間隔")
    msgCol = HeaderCol(ws, headerRow, "メッセージ行の間隔")

    dataRow = 0
    For r = headerRow + 1 To headerRow + 50
        If LCase$(CellText(ws, r, noteCol)) = "sequencediagram" Then
            dataRow = r
            Exit For
        End If
    Next
    If dataRow = 0 Then Exit Function

    If Not ApplyPlaceNum(ws, dataRow, leftCol, PlaceOriginLeft, errMsg) Then LoadSeqLayout = False: Exit Function
    If Not ApplyPlaceNum(ws, dataRow, topCol, PlaceOriginTop, errMsg) Then LoadSeqLayout = False: Exit Function
    If Not ApplyPlaceNum(ws, dataRow, gapCol, PlaceActorGap, errMsg) Then LoadSeqLayout = False: Exit Function
    If Not ApplyPlaceNum(ws, dataRow, msgCol, PlaceMsgRowGap, errMsg) Then LoadSeqLayout = False: Exit Function
End Function

Private Function HeaderCol(ws As Worksheet, ByVal row As Long, ByVal title As String) As Long
    Dim c As Long
    For c = 1 To 30
        If CellText(ws, row, c) = title Then HeaderCol = c: Exit Function
    Next
End Function

Private Function ApplyPlaceNum(ws As Worksheet, ByVal row As Long, ByVal col As Long, ByRef value As Single, ByRef errMsg As String) As Boolean
    Dim v As String
    ApplyPlaceNum = True
    If col < 1 Then Exit Function
    v = CellText(ws, row, col)
    If v = "" Then Exit Function
    If Not IsNumeric(v) Then
        errMsg = "「記法」シートの " & row & " 行目の配置は数値にしてください。（" & v & "）"
        ApplyPlaceNum = False
        Exit Function
    End If
    value = CSng(v)
End Function

Private Function SettingSheetName() As String
    Dim ws As Worksheet, r As Long, c As Long, name As String
    SettingSheetName = SETTING_SHEET
    If Not SheetExists(NOTATION_SHEET) Then Exit Function
    Set ws = Worksheets(NOTATION_SHEET)
    For r = 1 To 15
        For c = 1 To 30
            If CellText(ws, r, c) = "設定シート" Then
                name = CellText(ws, r, c + 1)
                If name = "" Then name = CellText(ws, r + 1, c)
                If name <> "" Then SettingSheetName = name
                Exit Function
            End If
        Next
    Next
End Function

Private Function SheetExists(ByVal name As String) As Boolean
    Dim ws As Worksheet
    For Each ws In Worksheets
        If StrComp(ws.Name, name, vbTextCompare) = 0 Then SheetExists = True: Exit Function
    Next
End Function

Private Function CellText(ws As Worksheet, ByVal row As Long, ByVal col As Long) As String
    CellText = Trim(CStr(ws.Cells(row, col).Value & ""))
End Function

' アクティブシートの図形・コネクタなどをすべて削除する（フォームボタンは残す）
Sub ClearAllObjects()
    Dim i As Long
    With ActiveSheet
        For i = .Shapes.Count To 1 Step -1
            If Not IsFormButton(.Shapes(i)) Then .Shapes(i).Delete
        Next
    End With
End Sub

' アクティブシートの図形・コネクタなどをすべて選択する（フォームボタンは除く）
' Range 一括指定は環境によって 1004 になるので、選べるものだけ順に追加する
Sub SelectAllObjects()
    Dim sh As Shape
    Dim first As Boolean
    first = True
    On Error Resume Next
    For Each sh In ActiveSheet.Shapes
        If Not IsFormButton(sh) Then
            sh.Select Replace:=first
            If Err.Number = 0 Then
                first = False
            Else
                Err.Clear
            End If
        End If
    Next
    On Error GoTo 0
End Sub

' フォームコントロールのボタンか
Private Function IsFormButton(sh As Shape) As Boolean
    If sh.Type <> msoFormControl Then Exit Function
    IsFormButton = (sh.FormControlType = xlButtonControl)
End Function
