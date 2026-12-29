Attribute VB_Name = "modQuestTracker"
Option Explicit

Public Const GOLD_OBJ_INDEX            As Integer = 12

Private Const TRACKER_MAX_QUESTS       As Long = 5
Private Const TRACKER_LINE_BLOCK       As Long = 16
Private Const TRACKER_MAX_LINE_CHARS   As Long = 32
Private Const TRACKER_WIDTH            As Long = 200
Private Const TRACKER_PADDING          As Long = 4
Private Const TRACKER_INDENT           As Long = 8
Private Const TRACKER_COLUMN_GAP       As Long = 6
Private Const TRACKER_LINE_HEIGHT      As Long = 14
Private Const TRACKER_DEFAULT_X        As Long = 10
Private Const TRACKER_DEFAULT_Y        As Long = 400
Private Const TRACKER_DRAG_THRESHOLD   As Long = 3
Private Const TRACKER_BACKGROUND_ALPHA As Byte = 150

' Same color as the quest title in FrmQuests.
Private Const TITLE_COLOR_RED          As Byte = 235
Private Const TITLE_COLOR_GREEN        As Byte = 164
Private Const TITLE_COLOR_BLUE         As Byte = 14

' Click zones of the header, from left to right: title, previous, counter, next and minimize.
Private Const PAGER_PREVIOUS_LEFT      As Long = 100
Private Const PAGER_COUNTER_LEFT       As Long = 125
Private Const PAGER_NEXT_LEFT          As Long = 155
Private Const PAGER_NEXT_RIGHT         As Long = 178
Private Const PAGER_ARROW_MARGIN       As Long = 10

Private Const NORMAL_ELEMENTAL_TAG     As Long = 0
Private Const TRUNCATED_TEXT_MARK      As String = "..."
Private Const QUEST_LIST_SEPARATOR     As String = "-"
Private Const EMPTY_QUEST_LIST         As String = "0"
Private Const SETTINGS_PANEL           As String = "SEGUIDORMISIONES"
Private Const SETTINGS_CHARACTERS      As String = "SEGUIDORPERSONAJES"

' Kill and visit use the same values as e_QuestProgressKind in the server.
Public Enum e_QuestObjectiveKind
    eObjectiveKill = 1
    eObjectiveObject = 2
    eObjectiveSpell = 3
    eObjectiveVisit = 4
End Enum

Private Enum e_TrackerLineStyle
    eLineHeader = 1
    eLineTitle = 2
    eLinePending = 3
    eLineCompleted = 4
End Enum

Private Type t_QuestObjective
    Kind           As e_QuestObjectiveKind
    targetIndex    As Integer
    requiredAmount As Long
    currentAmount  As Long
End Type

Private Type t_ActiveQuest
    questIndex     As Integer
    talkToNpc      As Integer
    deliverMap     As Integer
    IsTracked      As Boolean
    ObjectiveCount As Long
    Objectives()   As t_QuestObjective
End Type

Private Type t_TrackerLine
    leftText    As String
    rightText   As String
    LeftOffset  As Long
    RightOffset As Long
    Style       As e_TrackerLineStyle
    ProgressColor As RGBA
End Type

Private activeQuests(1 To TRACKER_MAX_QUESTS)     As t_ActiveQuest
Private activeQuestCount                          As Long
Private previousIndexes(1 To TRACKER_MAX_QUESTS)  As Integer
Private previousTracked(1 To TRACKER_MAX_QUESTS)  As Boolean
Private previousQuestCount                        As Long
Private hasReceivedQuests                         As Boolean
Private characterName                             As String
Private savedQuestList                            As String

Private trackerLines()     As t_TrackerLine
Private lineCapacity       As Long
Private lineCount          As Long
Private linesDirty         As Boolean

Private panelX             As Long
Private panelY             As Long
Private displayY           As Long
Private panelHeight        As Long
Private isMinimized        As Boolean

Private isPressOnPanel     As Boolean
Private isHeaderPressed    As Boolean
Private isPanelMoved       As Boolean
Private pressX             As Long
Private pressY             As Long
Private grabOffsetX        As Long
Private grabOffsetY        As Long
Private visibleQuest       As Integer
Private hasPager           As Boolean
Private pagerText          As String
Private pagerOffset        As Long

Public Sub ClearTracker()
    activeQuestCount = 0
    previousQuestCount = 0
    hasReceivedQuests = False
    characterName = vbNullString
    savedQuestList = vbNullString
    lineCount = 0
    linesDirty = False
    isPressOnPanel = False
    visibleQuest = 0
End Sub

Public Sub InvalidateLines()
    linesDirty = True
End Sub

Public Sub BeginQuestUpdate()
    On Error GoTo BeginQuestUpdate_Err
    Dim questPosition As Long
    If Not hasReceivedQuests Then Call LoadTrackerSettings
    previousQuestCount = activeQuestCount
    For questPosition = 1 To activeQuestCount
        previousIndexes(questPosition) = activeQuests(questPosition).questIndex
        previousTracked(questPosition) = activeQuests(questPosition).IsTracked
    Next questPosition
    activeQuestCount = 0
    Exit Sub
BeginQuestUpdate_Err:
    Call RegistrarError(Err.Number, Err.Description, "modQuestTracker.BeginQuestUpdate", Erl)
End Sub

Public Sub AddActiveQuest(ByVal questIndex As Integer, ByVal talkToNpc As Integer, ByVal deliverMap As Integer)
    On Error GoTo AddActiveQuest_Err
    If activeQuestCount >= TRACKER_MAX_QUESTS Then Exit Sub
    activeQuestCount = activeQuestCount + 1
    With activeQuests(activeQuestCount)
        .questIndex = questIndex
        .talkToNpc = talkToNpc
        .deliverMap = deliverMap
        .ObjectiveCount = 0
        .IsTracked = ShouldTrackQuest(questIndex)
    End With
    If hasReceivedQuests And Not WasActiveQuest(questIndex) Then visibleQuest = questIndex
    Exit Sub
AddActiveQuest_Err:
    Call RegistrarError(Err.Number, Err.Description, "modQuestTracker.AddActiveQuest", Erl)
End Sub

Public Sub AddQuestObjective(ByVal objectiveKind As e_QuestObjectiveKind, ByVal targetIndex As Integer, ByVal requiredAmount As Long, ByVal currentAmount As Long)
    On Error GoTo AddQuestObjective_Err
    If activeQuestCount = 0 Then Exit Sub
    With activeQuests(activeQuestCount)
        .ObjectiveCount = .ObjectiveCount + 1
        If .ObjectiveCount = 1 Then
            ReDim .Objectives(1 To 1)
        Else
            ReDim Preserve .Objectives(1 To .ObjectiveCount)
        End If
        .Objectives(.ObjectiveCount).Kind = objectiveKind
        .Objectives(.ObjectiveCount).targetIndex = targetIndex
        .Objectives(.ObjectiveCount).requiredAmount = requiredAmount
        .Objectives(.ObjectiveCount).currentAmount = currentAmount
    End With
    Exit Sub
AddQuestObjective_Err:
    Call RegistrarError(Err.Number, Err.Description, "modQuestTracker.AddQuestObjective", Erl)
End Sub

Public Sub EndQuestUpdate()
    hasReceivedQuests = True
    linesDirty = True
    Call SaveTrackedQuests
End Sub

Public Sub UpdateObjectiveProgress(ByVal questIndex As Integer, ByVal objectiveKind As e_QuestObjectiveKind, ByVal targetIndex As Integer, ByVal currentAmount As Long)
    On Error GoTo UpdateObjectiveProgress_Err
    Dim questPosition     As Long
    Dim objectivePosition As Long
    questPosition = FindActiveQuest(questIndex)
    If questPosition = 0 Then Exit Sub
    With activeQuests(questPosition)
        For objectivePosition = 1 To .ObjectiveCount
            If .Objectives(objectivePosition).Kind = objectiveKind And .Objectives(objectivePosition).targetIndex = targetIndex Then
                .Objectives(objectivePosition).currentAmount = currentAmount
            End If
        Next objectivePosition
    End With
    If Not isMinimized And activeQuests(questPosition).IsTracked Then
        If Not IsPendingInVisibleQuest(objectiveKind, targetIndex) Then visibleQuest = questIndex
    End If
    linesDirty = True
    Exit Sub
UpdateObjectiveProgress_Err:
    Call RegistrarError(Err.Number, Err.Description, "modQuestTracker.UpdateObjectiveProgress", Erl)
End Sub

Private Function IsPendingInVisibleQuest(ByVal objectiveKind As e_QuestObjectiveKind, ByVal targetIndex As Integer) As Boolean
    Dim questPosition     As Long
    Dim objectivePosition As Long
    questPosition = FindActiveQuest(visibleQuest)
    If questPosition = 0 Then Exit Function
    If Not activeQuests(questPosition).IsTracked Then Exit Function
    With activeQuests(questPosition)
        For objectivePosition = 1 To .ObjectiveCount
            If .Objectives(objectivePosition).Kind = objectiveKind And .Objectives(objectivePosition).targetIndex = targetIndex Then
                If .Objectives(objectivePosition).currentAmount < .Objectives(objectivePosition).requiredAmount Then
                    IsPendingInVisibleQuest = True
                    Exit Function
                End If
            End If
        Next objectivePosition
    End With
End Function

' Only rebuilds the panel when the object belongs to an active quest.
Public Sub OnInventoryObjectChanged(ByVal ObjIndex As Integer)
    On Error GoTo OnInventoryObjectChanged_Err
    Dim questPosition     As Long
    Dim objectivePosition As Long
    If linesDirty Or ObjIndex <= 0 Then Exit Sub
    For questPosition = 1 To activeQuestCount
        With activeQuests(questPosition)
            For objectivePosition = 1 To .ObjectiveCount
                If .Objectives(objectivePosition).Kind = eObjectiveObject And .Objectives(objectivePosition).targetIndex = ObjIndex Then
                    linesDirty = True
                    Exit Sub
                End If
            Next objectivePosition
        End With
    Next questPosition
    Exit Sub
OnInventoryObjectChanged_Err:
    Call RegistrarError(Err.Number, Err.Description, "modQuestTracker.OnInventoryObjectChanged", Erl)
End Sub

Public Sub ToggleQuestTracking(ByVal questSlot As Long)
    If questSlot < 1 Or questSlot > activeQuestCount Then Exit Sub
    activeQuests(questSlot).IsTracked = Not activeQuests(questSlot).IsTracked
    If activeQuests(questSlot).IsTracked Then visibleQuest = activeQuests(questSlot).questIndex
    linesDirty = True
    Call SaveTrackedQuests
End Sub

Public Function GetActiveQuestIndex(ByVal questSlot As Long) As Integer
    If questSlot < 1 Or questSlot > activeQuestCount Then Exit Function
    GetActiveQuestIndex = activeQuests(questSlot).questIndex
End Function

Public Function GetQuestListCaption(ByVal questIndex As Integer) As String
    On Error GoTo GetQuestListCaption_Err
    Dim questPosition As Long
    Dim trackingMark  As String
    trackingMark = "[  ] "
    questPosition = FindActiveQuest(questIndex)
    If questPosition > 0 Then
        If activeQuests(questPosition).IsTracked Then trackingMark = "[x] "
    End If
    GetQuestListCaption = trackingMark & QuestList(questIndex).nombre
    Exit Function
GetQuestListCaption_Err:
    Call RegistrarError(Err.Number, Err.Description, "modQuestTracker.GetQuestListCaption", Erl)
End Function

Public Sub RenderQuestTracker()
    On Error GoTo RenderQuestTracker_Err
    Dim linePosition As Long
    Dim drawX        As Integer
    Dim drawY        As Integer
    Dim lineY        As Integer
    Dim lineColor(3) As RGBA
    If linesDirty Then Call RebuildLines
    If lineCount = 0 Then Exit Sub
    drawX = panelX + gameplay_render_offset.x
    drawY = displayY + gameplay_render_offset.y
    Call Engine_Draw_Box(drawX, drawY, TRACKER_WIDTH, panelHeight, RGBA_From_Comp(10, 10, 10, TRACKER_BACKGROUND_ALPHA))
    lineY = drawY + TRACKER_PADDING
    For linePosition = 1 To lineCount
        With trackerLines(linePosition)
            Select Case .Style
                Case eLineHeader
                    Call RGBAList(lineColor, TITLE_COLOR_RED, TITLE_COLOR_GREEN, TITLE_COLOR_BLUE)
                    Call Engine_Text_Render(pagerText, drawX + pagerOffset, lineY, lineColor)
                    If hasPager Then
                        Call Engine_Text_Render("<", drawX + PAGER_PREVIOUS_LEFT + PAGER_ARROW_MARGIN, lineY, lineColor)
                        Call Engine_Text_Render(">", drawX + PAGER_NEXT_LEFT + PAGER_ARROW_MARGIN, lineY, lineColor)
                    End If
                Case eLineTitle
                    Call RGBAList(lineColor, TITLE_COLOR_RED, TITLE_COLOR_GREEN, TITLE_COLOR_BLUE)
                Case eLineCompleted
                    Call RGBAList(lineColor, 143, 206, 106)
                Case Else
                    Call RGBAList(lineColor, 235, 235, 235)
            End Select
            Call Engine_Text_Render(.leftText, drawX + .LeftOffset, lineY, lineColor)
            If .Style = eLinePending Then Call RGBAList(lineColor, .ProgressColor.R, .ProgressColor.G, .ProgressColor.b)
            If LenB(.rightText) > 0 Then Call Engine_Text_Render(.rightText, drawX + .RightOffset, lineY, lineColor)
        End With
        lineY = lineY + TRACKER_LINE_HEIGHT
    Next linePosition
    Exit Sub
RenderQuestTracker_Err:
    Call RegistrarError(Err.Number, Err.Description, "modQuestTracker.RenderQuestTracker", Erl)
End Sub

' Only the header takes the click. The rest goes through to the map.
Public Sub BeginMousePress(ByVal Button As Integer, ByVal x As Long, ByVal y As Long)
    On Error GoTo BeginMousePress_Err
    Dim linePosition As Long
    isPressOnPanel = False
    If Button <> vbLeftButton Or UsingSkill <> 0 Or pausa Then Exit Sub
    linePosition = GetLineAt(x, y)
    If linePosition = 0 Then Exit Sub
    If trackerLines(linePosition).Style <> eLineHeader Then Exit Sub
    isHeaderPressed = True
    isPressOnPanel = True
    isPanelMoved = False
    pressX = x
    pressY = y
    grabOffsetX = x - panelX
    grabOffsetY = y - displayY
    Exit Sub
BeginMousePress_Err:
    Call RegistrarError(Err.Number, Err.Description, "modQuestTracker.BeginMousePress", Erl)
End Sub

Public Function IsPressOnTracker() As Boolean
    IsPressOnTracker = isPressOnPanel
End Function

Public Sub DragPanel(ByVal x As Long, ByVal y As Long)
    On Error GoTo DragPanel_Err
    If Not isHeaderPressed Then Exit Sub
    If Not isPanelMoved Then
        If Abs(x - pressX) < TRACKER_DRAG_THRESHOLD And Abs(y - pressY) < TRACKER_DRAG_THRESHOLD Then Exit Sub
        isPanelMoved = True
    End If
    panelX = x - grabOffsetX
    panelY = y - grabOffsetY
    Call UpdatePanelPosition
    Exit Sub
DragPanel_Err:
    Call RegistrarError(Err.Number, Err.Description, "modQuestTracker.DragPanel", Erl)
End Sub

Public Sub EndMousePress()
    On Error GoTo EndMousePress_Err
    If isPanelMoved Then
        panelY = displayY
        Call SavePanelSettings
    ElseIf isHeaderPressed Then
        If GetPagerStep(grabOffsetX) <> 0 Then
            Call ChangeVisibleQuest(GetPagerStep(grabOffsetX))
        ElseIf grabOffsetX < PAGER_PREVIOUS_LEFT Or grabOffsetX >= PAGER_NEXT_RIGHT Then
            isMinimized = Not isMinimized
            linesDirty = True
            Call SavePanelSettings
        End If
    End If
    isHeaderPressed = False
    isPanelMoved = False
    Exit Sub
EndMousePress_Err:
    Call RegistrarError(Err.Number, Err.Description, "modQuestTracker.EndMousePress", Erl)
End Sub

' VB6 replaces the second press of a double click, so fast clicks on the arrows are restored here.
Public Sub RepeatPagerPress()
    If GetPagerStep(grabOffsetX) <> 0 Then isHeaderPressed = True
End Sub

' Returns -1 for the previous arrow, 1 for the next one and 0 for the rest of the header.
Private Function GetPagerStep(ByVal headerOffset As Long) As Long
    If Not hasPager Then Exit Function
    If headerOffset >= PAGER_PREVIOUS_LEFT And headerOffset < PAGER_COUNTER_LEFT Then
        GetPagerStep = -1
    ElseIf headerOffset >= PAGER_NEXT_LEFT And headerOffset < PAGER_NEXT_RIGHT Then
        GetPagerStep = 1
    End If
End Function

Private Sub ChangeVisibleQuest(ByVal pagerStep As Long)
    On Error GoTo ChangeVisibleQuest_Err
    Dim questPosition  As Long
    Dim checkedQuests  As Long
    questPosition = FindActiveQuest(visibleQuest)
    For checkedQuests = 1 To activeQuestCount
        questPosition = questPosition + pagerStep
        If questPosition < 1 Then questPosition = activeQuestCount
        If questPosition > activeQuestCount Then questPosition = 1
        If activeQuests(questPosition).IsTracked Then
            visibleQuest = activeQuests(questPosition).questIndex
            linesDirty = True
            Exit Sub
        End If
    Next checkedQuests
    Exit Sub
ChangeVisibleQuest_Err:
    Call RegistrarError(Err.Number, Err.Description, "modQuestTracker.ChangeVisibleQuest", Erl)
End Sub

Private Function WasActiveQuest(ByVal questIndex As Integer) As Boolean
    Dim questPosition As Long
    For questPosition = 1 To previousQuestCount
        If previousIndexes(questPosition) = questIndex Then
            WasActiveQuest = True
            Exit Function
        End If
    Next questPosition
End Function

Private Function GetLineAt(ByVal x As Long, ByVal y As Long) As Long
    Dim linePosition As Long
    If lineCount = 0 Then Exit Function
    If x < panelX Or x >= panelX + TRACKER_WIDTH Then Exit Function
    If y < displayY Or y >= displayY + panelHeight Then Exit Function
    linePosition = (y - displayY - TRACKER_PADDING) \ TRACKER_LINE_HEIGHT + 1
    If linePosition <= lineCount Then GetLineAt = linePosition
End Function

Private Function FindActiveQuest(ByVal questIndex As Integer) As Long
    Dim questPosition As Long
    If questIndex <= 0 Then Exit Function
    For questPosition = 1 To activeQuestCount
        If activeQuests(questPosition).questIndex = questIndex Then
            FindActiveQuest = questPosition
            Exit Function
        End If
    Next questPosition
End Function

' A quest that was not in the previous list was just accepted, so it starts tracked.
Private Function ShouldTrackQuest(ByVal questIndex As Integer) As Boolean
    Dim questPosition As Long
    ShouldTrackQuest = True
    If Not hasReceivedQuests Then
        If LenB(savedQuestList) = 0 Then Exit Function
        ShouldTrackQuest = InStr(QUEST_LIST_SEPARATOR & savedQuestList & QUEST_LIST_SEPARATOR, QUEST_LIST_SEPARATOR & questIndex & QUEST_LIST_SEPARATOR) > 0
        Exit Function
    End If
    For questPosition = 1 To previousQuestCount
        If previousIndexes(questPosition) = questIndex Then
            ShouldTrackQuest = previousTracked(questPosition)
            Exit Function
        End If
    Next questPosition
End Function

Private Sub RebuildLines()
    On Error GoTo RebuildLines_Err
    Dim questPosition   As Long
    Dim trackedCount    As Long
    Dim firstTracked    As Long
    Dim visiblePosition As Long
    Dim visibleNumber   As Long
    Dim toggleSymbol    As String
    linesDirty = False
    lineCount = 0
    For questPosition = 1 To activeQuestCount
        If activeQuests(questPosition).IsTracked Then
            trackedCount = trackedCount + 1
            If firstTracked = 0 Then firstTracked = questPosition
            If activeQuests(questPosition).questIndex = visibleQuest Then
                visiblePosition = questPosition
                visibleNumber = trackedCount
            End If
        End If
    Next questPosition
    If trackedCount = 0 Then Exit Sub
    If visiblePosition = 0 Then
        visiblePosition = firstTracked
        visibleNumber = 1
        visibleQuest = activeQuests(firstTracked).questIndex
    End If
    hasPager = trackedCount > 1 And Not isMinimized
    pagerText = visibleNumber & "/" & trackedCount
    If isMinimized Then pagerText = vbNullString
    pagerOffset = (PAGER_COUNTER_LEFT + PAGER_NEXT_LEFT - Engine_Text_Width(pagerText)) \ 2
    toggleSymbol = "-"
    If isMinimized Then toggleSymbol = "+"
    Call AddLine(JsonLanguage.Item("MENSAJE_SEGUIDOR_TITULO"), toggleSymbol, eLineHeader, 0)
    If Not isMinimized Then Call AddQuestLines(visiblePosition)
    panelHeight = lineCount * TRACKER_LINE_HEIGHT + 2 * TRACKER_PADDING
    Call UpdatePanelPosition
    Exit Sub
RebuildLines_Err:
    Call RegistrarError(Err.Number, Err.Description, "modQuestTracker.RebuildLines", Erl)
End Sub

Private Sub AddQuestLines(ByVal questPosition As Long)
    On Error GoTo AddQuestLines_Err
    Dim objectivePosition As Long
    Dim objectiveStyle    As e_TrackerLineStyle
    Call RefreshOwnedObjectives(questPosition)
    With activeQuests(questPosition)
        If IsQuestReady(questPosition) Then
            Call AddLine(QuestList(.questIndex).nombre, vbNullString, eLineCompleted, 0)
            Call AddDeliveryLines(questPosition)
            Exit Sub
        End If
        Call AddLine(QuestList(.questIndex).nombre, vbNullString, eLineTitle, 0)
        For objectivePosition = 1 To .ObjectiveCount
            objectiveStyle = eLinePending
            If .Objectives(objectivePosition).currentAmount >= .Objectives(objectivePosition).requiredAmount Then objectiveStyle = eLineCompleted
            Call AddLine(GetObjectiveName(.Objectives(objectivePosition).Kind, .Objectives(objectivePosition).targetIndex), _
                    GetQuestProgressText(.Objectives(objectivePosition).currentAmount, .Objectives(objectivePosition).requiredAmount), _
                    objectiveStyle, TRACKER_INDENT)
            trackerLines(lineCount).ProgressColor = GetProgressColor(.Objectives(objectivePosition).currentAmount, _
                    .Objectives(objectivePosition).requiredAmount)
        Next objectivePosition
    End With
    Exit Sub
AddQuestLines_Err:
    Call RegistrarError(Err.Number, Err.Description, "modQuestTracker.AddQuestLines", Erl)
End Sub

' Same colors as GetNPCProgressColor in the server.
Private Function GetProgressColor(ByVal currentAmount As Long, ByVal requiredAmount As Long) As RGBA
    On Error GoTo GetProgressColor_Err
    Dim progress As Single
    If requiredAmount <= 0 Or currentAmount >= requiredAmount Then
        GetProgressColor = RGBA_From_Comp(143, 206, 106)
        Exit Function
    End If
    progress = currentAmount / requiredAmount
    If progress < 0.5 Then
        ' Soft red to golden yellow.
        progress = progress * 2
        GetProgressColor = RGBA_From_Comp(255, 90 + 110 * progress, 80 - 10 * progress)
    Else
        ' Golden yellow to yellowish green.
        progress = (progress - 0.5) * 2
        GetProgressColor = RGBA_From_Comp(255 - 65 * progress, 200 + 25 * progress, 70 + 20 * progress)
    End If
    Exit Function
GetProgressColor_Err:
    Call RegistrarError(Err.Number, Err.Description, "modQuestTracker.GetProgressColor", Erl)
End Function

Private Sub AddLine(ByVal leftText As String, ByVal rightText As String, ByVal lineStyle As e_TrackerLineStyle, ByVal indent As Long)
    On Error GoTo AddLine_Err
    Dim rightWidth As Long
    If lineCount = lineCapacity Then
        lineCapacity = lineCapacity + TRACKER_LINE_BLOCK
        If lineCount = 0 Then
            ReDim trackerLines(1 To lineCapacity)
        Else
            ReDim Preserve trackerLines(1 To lineCapacity)
        End If
    End If
    lineCount = lineCount + 1
    If LenB(rightText) > 0 Then rightWidth = Engine_Text_Width(rightText) + TRACKER_COLUMN_GAP
    With trackerLines(lineCount)
        .LeftOffset = TRACKER_PADDING + indent
        .RightOffset = TRACKER_WIDTH - TRACKER_PADDING - rightWidth + TRACKER_COLUMN_GAP
        .leftText = FitText(leftText, TRACKER_WIDTH - 2 * TRACKER_PADDING - indent - rightWidth)
        .rightText = rightText
        .Style = lineStyle
    End With
    Exit Sub
AddLine_Err:
    Call RegistrarError(Err.Number, Err.Description, "modQuestTracker.AddLine", Erl)
End Sub

' Engine_Text_Render breaks longer texts into two lines, so the length is limited too.
Private Function FitText(ByVal SourceText As String, ByVal MaxWidth As Long) As String
    Dim fittedText As String
    If Len(SourceText) <= TRACKER_MAX_LINE_CHARS Then
        If Engine_Text_Width(SourceText) <= MaxWidth Then
            FitText = SourceText
            Exit Function
        End If
    End If
    fittedText = Left$(SourceText, TRACKER_MAX_LINE_CHARS - Len(TRUNCATED_TEXT_MARK))
    Do While Len(fittedText) > 0
        If Engine_Text_Width(fittedText & TRUNCATED_TEXT_MARK) <= MaxWidth Then Exit Do
        fittedText = Left$(fittedText, Len(fittedText) - 1)
    Loop
    FitText = RTrim$(fittedText) & TRUNCATED_TEXT_MARK
End Function

Private Sub RefreshOwnedObjectives(ByVal questPosition As Long)
    Dim objectivePosition As Long
    With activeQuests(questPosition)
        For objectivePosition = 1 To .ObjectiveCount
            Select Case .Objectives(objectivePosition).Kind
                Case eObjectiveObject
                    .Objectives(objectivePosition).currentAmount = CountInventoryObject(.Objectives(objectivePosition).targetIndex, .Objectives(objectivePosition).requiredAmount)
                Case eObjectiveSpell
                    .Objectives(objectivePosition).currentAmount = 0
                    If KnowsSpell(.Objectives(objectivePosition).targetIndex) Then .Objectives(objectivePosition).currentAmount = 1
            End Select
        Next objectivePosition
    End With
End Sub

' Same rule as GetObjectProgress in the server.
Private Function CountInventoryObject(ByVal ObjIndex As Integer, ByVal requiredAmount As Long) As Long
    Dim inventorySlot As Long
    Dim totalAmount   As Long
    If ObjIndex = GOLD_OBJ_INDEX Then totalAmount = UserStats.GLD
    For inventorySlot = 1 To UBound(UserInventory.Slots)
        If totalAmount >= requiredAmount Then Exit For
        With UserInventory.Slots(inventorySlot)
            If .ObjIndex = ObjIndex And .ElementalTags = NORMAL_ELEMENTAL_TAG Then totalAmount = totalAmount + .Amount
        End With
    Next inventorySlot
    If totalAmount > requiredAmount Then totalAmount = requiredAmount
    CountInventoryObject = totalAmount
End Function

Private Function KnowsSpell(ByVal SpellIndex As Integer) As Boolean
    Dim spellSlot As Long
    For spellSlot = LBound(UserHechizos) To UBound(UserHechizos)
        If UserHechizos(spellSlot) = SpellIndex Then
            KnowsSpell = True
            Exit Function
        End If
    Next spellSlot
End Function

Private Function IsQuestReady(ByVal questPosition As Long) As Boolean
    Dim objectivePosition As Long
    With activeQuests(questPosition)
        For objectivePosition = 1 To .ObjectiveCount
            If .Objectives(objectivePosition).currentAmount < .Objectives(objectivePosition).requiredAmount Then Exit Function
        Next objectivePosition
    End With
    IsQuestReady = True
End Function

' Shows the same delivery data as the quest window: the map, the NPC or both.
Private Sub AddDeliveryLines(ByVal questPosition As Long)
    On Error GoTo AddDeliveryLines_Err
    Dim hasDeliveryNpc As Boolean
    With activeQuests(questPosition)
        hasDeliveryNpc = .talkToNpc > 0 And .talkToNpc <= UBound(NpcData)
        If .deliverMap > 0 Then
            Call AddLine(JsonLanguage.Item("MENSAJE_MAPA_ENTREGA") & .deliverMap, vbNullString, eLineCompleted, TRACKER_INDENT)
        End If
        If hasDeliveryNpc Then
            Call AddLine(JsonLanguage.Item("MENSAJE_ENTREGAR_A") & NpcData(.talkToNpc).name, vbNullString, eLineCompleted, TRACKER_INDENT)
        End If
        If .deliverMap <= 0 And Not hasDeliveryNpc Then
            Call AddLine(JsonLanguage.Item("MENSAJE_SEGUIDOR_LISTA"), vbNullString, eLineCompleted, TRACKER_INDENT)
        End If
    End With
    Exit Sub
AddDeliveryLines_Err:
    Call RegistrarError(Err.Number, Err.Description, "modQuestTracker.AddDeliveryLines", Erl)
End Sub

Private Function GetObjectiveName(ByVal objectiveKind As e_QuestObjectiveKind, ByVal targetIndex As Integer) As String
    If targetIndex <= 0 Then Exit Function
    Select Case objectiveKind
        Case eObjectiveKill
            If targetIndex <= UBound(NpcData) Then GetObjectiveName = NpcData(targetIndex).name
        Case eObjectiveVisit
            If targetIndex <= UBound(NpcData) Then GetObjectiveName = JsonLanguage.Item("MENSAJE_QUEST_VISITAR") & NpcData(targetIndex).name
        Case eObjectiveObject
            If targetIndex <= UBound(ObjData) Then GetObjectiveName = ObjData(targetIndex).name
        Case eObjectiveSpell
            If targetIndex <= UBound(HechizoData) Then GetObjectiveName = HechizoData(targetIndex).nombre
    End Select
End Function

' Keeps the panel inside the gameplay area. A tall panel moves up without losing the chosen position.
Private Sub UpdatePanelPosition()
    Dim lastX As Long
    Dim lastY As Long
    lastX = frmMain.renderer.ScaleWidth - TRACKER_WIDTH
    lastY = frmMain.renderer.ScaleHeight - panelHeight
    If panelX > lastX Then panelX = lastX
    If panelX < 0 Then panelX = 0
    displayY = panelY
    If displayY > lastY Then displayY = lastY
    If displayY < 0 Then displayY = 0
End Sub

Private Sub LoadTrackerSettings()
    On Error GoTo LoadTrackerSettings_Err
    Dim savedX As String
    Dim savedY As String
    panelX = TRACKER_DEFAULT_X
    panelY = TRACKER_DEFAULT_Y
    savedX = GetSetting(SETTINGS_PANEL, "PosX")
    savedY = GetSetting(SETTINGS_PANEL, "PosY")
    If LenB(savedX) > 0 And LenB(savedY) > 0 Then
        panelX = CLng(val(savedX))
        panelY = CLng(val(savedY))
    End If
    isMinimized = (GetSettingAsByte(SETTINGS_PANEL, "Minimizado", 0) = 1)
    characterName = vbNullString
    savedQuestList = vbNullString
    If UserCharIndex > 0 Then characterName = charlist(UserCharIndex).nombre
    If LenB(characterName) > 0 Then savedQuestList = GetSetting(SETTINGS_CHARACTERS, characterName)
    Exit Sub
LoadTrackerSettings_Err:
    Call RegistrarError(Err.Number, Err.Description, "modQuestTracker.LoadTrackerSettings", Erl)
End Sub

Private Sub SavePanelSettings()
    On Error GoTo SavePanelSettings_Err
    Dim minimizedValue As String
    minimizedValue = "0"
    If isMinimized Then minimizedValue = "1"
    Call SaveSetting(SETTINGS_PANEL, "PosX", CStr(panelX))
    Call SaveSetting(SETTINGS_PANEL, "PosY", CStr(panelY))
    Call SaveSetting(SETTINGS_PANEL, "Minimizado", minimizedValue)
    Exit Sub
SavePanelSettings_Err:
    Call RegistrarError(Err.Number, Err.Description, "modQuestTracker.SavePanelSettings", Erl)
End Sub

' Writes to disk only when the tracked quests changed.
Private Sub SaveTrackedQuests()
    On Error GoTo SaveTrackedQuests_Err
    Dim questPosition As Long
    Dim questNumbers  As String
    If LenB(characterName) = 0 Then Exit Sub
    For questPosition = 1 To activeQuestCount
        If activeQuests(questPosition).IsTracked Then
            If LenB(questNumbers) > 0 Then questNumbers = questNumbers & QUEST_LIST_SEPARATOR
            questNumbers = questNumbers & activeQuests(questPosition).questIndex
        End If
    Next questPosition
    If LenB(questNumbers) = 0 Then questNumbers = EMPTY_QUEST_LIST
    If questNumbers = savedQuestList Then Exit Sub
    savedQuestList = questNumbers
    Call SaveSetting(SETTINGS_CHARACTERS, characterName, questNumbers)
    Exit Sub
SaveTrackedQuests_Err:
    Call RegistrarError(Err.Number, Err.Description, "modQuestTracker.SaveTrackedQuests", Erl)
End Sub

