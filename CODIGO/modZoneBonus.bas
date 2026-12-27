Attribute VB_Name = "modZoneBonus"
Option Explicit

Private Const BANNER_POS_Y       As Integer = 28

Private m_BannerText      As String
Private m_BannerHalfWidth As Integer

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
