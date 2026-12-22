Attribute VB_Name = "modMailbox"
'    Argentum 20 - Game Client Program
'    Copyright (C) 2022 - Noland Studios
'
'    This program is free software: you can redistribute it and/or modify
'    it under the terms of the GNU Affero General Public License as published by
'    the Free Software Foundation, either version 3 of the License, or
'    (at your option) any later version.
'
'    This program is distributed in the hope that it will be useful,
'    but WITHOUT ANY WARRANTY; without even the implied warranty of
'    MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
'    GNU Affero General Public License for more details.
'    You should have received a copy of the GNU Affero General Public License
'    along with this program.  If not, see <https://www.gnu.org/licenses/>.
'
' Estado del buzón del lado del cliente. Los formularios solo dibujan lo que hay acá.
Option Explicit

Public Const MAILBOX_CHOICE_BACKGROUND   As String = "ventanacorreo.bmp"
Public Const MAILBOX_SEND_BACKGROUND     As String = "ventanacorreo-enviar.bmp"
Public Const MAILBOX_WITHDRAW_BACKGROUND As String = "ventanacorreo-retirar.bmp"
Public Const MAILBOX_NOTIFY_ICON         As String = "icono-correo.bmp"
Public Const MAILBOX_TITLE_FONT          As String = "Cardo"
Public Const MAILBOX_TEXT_FONT           As String = "Tahoma"
Public Const MAILBOX_SECTION_FONT_SIZE   As Integer = 9
Public Const MAILBOX_TEXT_FONT_SIZE      As Integer = 8
Public Const MAILBOX_SMALL_FONT_SIZE     As Integer = 7
Public Const MAILBOX_COLOR_WHITE         As Long = &HFFFFFF
Public Const MAILBOX_COLOR_GOLD          As Long = &HEA4EB
Public Const MAILBOX_COLOR_GRAY          As Long = &HC0C0C0
Public Const MAILBOX_COLOR_FIELD         As Long = &HD1312
Public Const MAILBOX_MESSAGE_MAX_LENGTH As Integer = 100
Public Const MAILBOX_NAME_MAX_LENGTH    As Integer = 30

Public Enum e_MailboxAction
    MailboxActionSend = 1
    MailboxActionWithdraw = 2
End Enum

Public Type t_MailboxEntry
    mailId        As Long
    ObjIndex      As Integer
    ItemName      As String
    grhIndex      As Long
    Amount        As Long
    ElementalTags As Long
    SenderName    As String
    messageText   As String
    DateCreated   As String
End Type

Public Const MAILBOX_GRID_BACKGROUND_GRH  As Long = 838
Public Const MAILBOX_GRID_WIDTH           As Integer = 210
Public Const MAILBOX_INBOX_GRID_WIDTH     As Integer = 175
Public Const MAILBOX_GRID_SPACING         As Integer = 3
Public Const MAILBOX_INBOX_SLOTS          As Integer = 20

Public MailboxPendingCount As Integer
Public MailboxSendCost     As Long
Public MailboxEntryCount   As Integer
Public MailboxEntries()    As t_MailboxEntry

Public MailboxChoicePanelOpen   As Boolean
Public MailboxSendPanelOpen     As Boolean
Public MailboxWithdrawPanelOpen As Boolean

Public MailboxSendInventory As clsGrapchicalInventory
Public MailboxInboxGrid     As clsGrapchicalInventory

Public Function IsFormOpen(ByVal formName As String) As Boolean
    Dim openForm As Form
    For Each openForm In Forms
        If openForm.name = formName Then
            IsFormOpen = openForm.visible
            Exit Function
        End If
    Next openForm
End Function

Public Sub UpdateMailNotifyIcon()
    On Error GoTo UpdateMailNotifyIcon_Err
    frmMain.PicCorreo.visible = (MailboxPendingCount > 0)
    Exit Sub
UpdateMailNotifyIcon_Err:
    Call RegistrarError(Err.Number, Err.Description, "modMailbox.UpdateMailNotifyIcon", Erl)
End Sub

Public Sub CloseMailboxPanels()
    On Error GoTo CloseMailboxPanels_Err
    If MailboxChoicePanelOpen Then Unload frmCorreo
    If MailboxSendPanelOpen Then Unload frmCorreoEnviar
    If MailboxWithdrawPanelOpen Then Unload frmCorreoRetirar
    Exit Sub
CloseMailboxPanels_Err:
    Call RegistrarError(Err.Number, Err.Description, "modMailbox.CloseMailboxPanels", Erl)
End Sub

Public Sub CopyMainInventoryTo(ByVal targetGrid As clsGrapchicalInventory)
    On Error GoTo CopyMainInventoryTo_Err
    Dim SlotIndex As Long
    For SlotIndex = 1 To MAX_INVENTORY_SLOTS
        With frmMain.Inventario
            Call targetGrid.SetItem(SlotIndex, .ObjIndex(SlotIndex), .Amount(SlotIndex), .Equipped(SlotIndex), .grhIndex(SlotIndex), .ObjType(SlotIndex), _
                    .MaxHit(SlotIndex), .MinHit(SlotIndex), .Def(SlotIndex), .Valor(SlotIndex), .ItemName(SlotIndex), .ElementalTags(SlotIndex), .PuedeUsar(SlotIndex))
        End With
    Next SlotIndex
    Exit Sub
CopyMainInventoryTo_Err:
    Call RegistrarError(Err.Number, Err.Description, "modMailbox.CopyMainInventoryTo", Erl)
End Sub

Public Sub ApplyMailboxStyle(ByVal targetControl As Control, ByVal fontName As String, ByVal fontSize As Integer, ByVal isBold As Boolean, ByVal textColor As Long)
    On Error GoTo ApplyMailboxStyle_Err
    targetControl.font.name = fontName
    targetControl.font.size = fontSize
    targetControl.font.bold = isBold
    targetControl.ForeColor = textColor
    Exit Sub
ApplyMailboxStyle_Err:
    Call RegistrarError(Err.Number, Err.Description, "modMailbox.ApplyMailboxStyle", Erl)
End Sub

Public Sub UpdateMainInventoryLock()
    On Error GoTo UpdateMainInventoryLock_Err
    frmMain.picInv.enabled = Not (MailboxChoicePanelOpen Or MailboxSendPanelOpen Or MailboxWithdrawPanelOpen)
    Exit Sub
UpdateMainInventoryLock_Err:
    Call RegistrarError(Err.Number, Err.Description, "modMailbox.UpdateMainInventoryLock", Erl)
End Sub

Public Function IsMailboxPanelOpen() As Boolean
    IsMailboxPanelOpen = MailboxChoicePanelOpen Or MailboxSendPanelOpen Or MailboxWithdrawPanelOpen
End Function
