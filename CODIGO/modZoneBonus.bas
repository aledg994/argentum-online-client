Attribute VB_Name = "modZoneBonus"
Option Explicit

Private Const BANNER_POS_Y       As Integer = 28

Private m_BannerText      As String
Private m_BannerHalfWidth As Integer

Private Const MAX_BONUS_MAPS As Integer = 100

Private m_BonusMaps(1 To MAX_BONUS_MAPS) As Integer
Private m_BonusMapCount   As Integer

Public Sub SetZoneBonus(ByVal packedBonus As Long)
    On Error GoTo SetZoneBonus_Err
    Dim expBonus  As Long
    Dim goldBonus As Long
    expBonus = packedBonus \ ZONE_BONUS_PACK_FACTOR
    goldBonus = packedBonus Mod ZONE_BONUS_PACK_FACTOR
    If expBonus > 0 And goldBonus > 0 Then
        m_BannerText = JsonLanguage.Item("ZONA_BONUS_EXP_ORO")
    ElseIf expBonus > 0 Then
        m_BannerText = JsonLanguage.Item("ZONA_BONUS_EXP")
    ElseIf goldBonus > 0 Then
        m_BannerText = JsonLanguage.Item("ZONA_BONUS_ORO")
    Else
        m_BannerText = vbNullString
        Exit Sub
    End If
    m_BannerText = Replace$(m_BannerText, "¬1", CStr(expBonus))
    m_BannerText = Replace$(m_BannerText, "¬2", CStr(goldBonus))
    m_BannerHalfWidth = Engine_Text_Width(m_BannerText) \ 2
    Exit Sub
SetZoneBonus_Err:
    Call RegistrarError(Err.Number, Err.Description, "modZoneBonus.SetZoneBonus", Erl)
End Sub

Public Sub RenderZoneBonusBanner()
    On Error GoTo RenderZoneBonusBanner_Err
    Dim textColor(3) As RGBA
    Dim textX        As Integer
    If LenB(m_BannerText) = 0 Then Exit Sub
    With FontTypes(FontTypeNames.FONTTYPE_BONUS_ZONE)
        Call RGBAList(TextColor, CByte(.red), CByte(.green), CByte(.blue))
    End With
    textX = gameplay_render_offset.x + frmMain.renderer.ScaleWidth \ 2 - m_BannerHalfWidth
    Call simple_text_render(m_BannerText, textX, gameplay_render_offset.y + BANNER_POS_Y, textColor, 1, True)
    Exit Sub
RenderZoneBonusBanner_Err:
    Call RegistrarError(Err.Number, Err.Description, "modZoneBonus.RenderZoneBonusBanner", Erl)
End Sub

' Numero positivo: el mapa tiene bonus. Negativo: ya no
Public Sub UpdateBonusMap(ByVal markerValue As Long)
    On Error GoTo UpdateBonusMap_Err
    Dim mapNumber   As Integer
    Dim mapPosition As Integer
    mapNumber = Abs(markerValue)
    mapPosition = FindBonusMap(mapNumber)
    If markerValue > 0 Then
        If mapPosition > 0 Or m_BonusMapCount >= MAX_BONUS_MAPS Then Exit Sub
        m_BonusMapCount = m_BonusMapCount + 1
        m_BonusMaps(m_BonusMapCount) = mapNumber
    Else
        If mapPosition = 0 Then Exit Sub
        m_BonusMaps(mapPosition) = m_BonusMaps(m_BonusMapCount)
        m_BonusMapCount = m_BonusMapCount - 1
    End If
    If frmMapaGrande.visible Then Call frmMapaGrande.RedrawMapView
    Exit Sub
UpdateBonusMap_Err:
    Call RegistrarError(Err.Number, Err.Description, "modZoneBonus.UpdateBonusMap", Erl)
End Sub

Public Function IsBonusMap(ByVal mapNumber As Integer) As Boolean
    On Error GoTo IsBonusMap_Err
    If mapNumber > 0 Then IsBonusMap = (FindBonusMap(mapNumber) > 0)
    Exit Function
IsBonusMap_Err:
    Call RegistrarError(Err.Number, Err.Description, "modZoneBonus.IsBonusMap", Erl)
End Function

Public Function HasBonusMaps() As Boolean
    HasBonusMaps = (m_BonusMapCount > 0)
End Function

Public Sub ClearBonusMaps()
    m_BonusMapCount = 0
End Sub

Private Function FindBonusMap(ByVal mapNumber As Integer) As Integer
    On Error GoTo FindBonusMap_Err
    Dim mapPosition As Integer
    For mapPosition = 1 To m_BonusMapCount
        If m_BonusMaps(mapPosition) = mapNumber Then
            FindBonusMap = mapPosition
            Exit Function
        End If
    Next mapPosition
    Exit Function
FindBonusMap_Err:
    Call RegistrarError(Err.Number, Err.Description, "modZoneBonus.FindBonusMap", Erl)
End Function
