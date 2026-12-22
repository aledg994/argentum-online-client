VERSION 5.00
Begin VB.Form frmCorreoRetirar 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "Correo"
   ClientHeight    =   7215
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   8160
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   481
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   544
   ShowInTaskbar   =   0   'False
   Begin VB.PictureBox interface 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      CausesValidation=   0   'False
      ClipControls    =   0   'False
      Height          =   2100
      Left            =   900
      MousePointer    =   99  'Custom
      ScaleHeight     =   140
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   175
      TabIndex        =   0
      Top             =   1875
      Width           =   2625
   End
   Begin VB.Image salir 
      Height          =   420
      Left            =   7695
      Top             =   0
      Width           =   465
   End
   Begin VB.Image cmdRetirar 
      Height          =   420
      Left            =   3165
      Top             =   6495
      Width           =   1830
   End
   Begin VB.Label lblMailcount 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Height          =   240
      Left            =   630
      TabIndex        =   3
      Top             =   4140
      Width           =   3150
   End
   Begin VB.Label lblHelp 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Height          =   450
      Left            =   630
      TabIndex        =   4
      Top             =   4440
      Width           =   3150
   End
   Begin VB.Label lblSender 
      BackStyle       =   0  'Transparent
      Height          =   240
      Left            =   4395
      TabIndex        =   5
      Top             =   1680
      UseMnemonic     =   0   'False
      Width           =   3135
   End
   Begin VB.Label lblDate 
      BackStyle       =   0  'Transparent
      Height          =   240
      Left            =   4395
      TabIndex        =   6
      Top             =   1980
      Width           =   3135
   End
   Begin VB.Label lblMessageTitle 
      BackStyle       =   0  'Transparent
      Height          =   255
      Left            =   4395
      TabIndex        =   7
      Top             =   2400
      Width           =   3135
   End
   Begin VB.Label lblMessage 
      BackStyle       =   0  'Transparent
      Height          =   2220
      Left            =   4485
      TabIndex        =   8
      Top             =   2790
      UseMnemonic     =   0   'False
      Width           =   2955
   End
   Begin VB.Label lblnombre 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Height          =   225
      Left            =   2520
      TabIndex        =   1
      Top             =   5535
      UseMnemonic     =   0   'False
      Width           =   3135
   End
   Begin VB.Label lbldesc 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Height          =   420
      Left            =   2520
      TabIndex        =   2
      Top             =   5850
      UseMnemonic     =   0   'False
      Width           =   3135
   End
End
Attribute VB_Name = "frmCorreoRetirar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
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
'
Option Explicit

Private hasBeenCentered As Boolean
Private cBotonRetirar   As clsGraphicalButton
Private cBotonCerrar    As clsGraphicalButton
Const WM_SYSCOMMAND     As Long = &H112&
Const MOUSE_MOVE        As Long = &HF012&
Private Declare Function ReleaseCapture Lib "user32" () As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Long) As Long

Public Sub ShowWithdrawPanel()
    On Error GoTo ShowWithdrawPanel_Err
    If Not MailboxWithdrawPanelOpen Then
        Set MailboxInboxGrid = New clsGrapchicalInventory
        Call MailboxInboxGrid.Initialize(interface, MAILBOX_INBOX_SLOTS, MAILBOX_INBOX_GRID_WIDTH, 0, 0, 0, MAILBOX_GRID_SPACING, MAILBOX_GRID_SPACING)
    End If
    MailboxWithdrawPanelOpen = True
    Call UpdateMainInventoryLock
    Me.Show vbModeless, GetGameplayForm()
    Me.Refresh
    Call FillInboxGrid
    Exit Sub
ShowWithdrawPanel_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreoRetirar.ShowWithdrawPanel", Erl)
    Resume Next
End Sub

Public Sub ShowEntryDetail(ByVal entryIndex As Integer)
    On Error GoTo ShowEntryDetail_Err
    If entryIndex < 1 Or entryIndex > MailboxEntryCount Then
        lblnombre.Caption = vbNullString
        lbldesc.Caption = vbNullString
        lblSender.Caption = vbNullString
        lblDate.Caption = vbNullString
        lblMessage.Caption = vbNullString
        Exit Sub
    End If
    With MailboxEntries(entryIndex)
        lblnombre.Caption = .ItemName & " (" & .Amount & ")"
        lbldesc.Caption = MailboxInboxGrid.GetInfo(.ObjIndex)
        lblSender.Caption = JsonLanguage.Item("CORREO_DE") & " " & .SenderName
        lblDate.Caption = JsonLanguage.Item("CORREO_FECHA") & " " & Left$(.DateCreated, 10)
        lblMessage.Caption = .messageText
    End With
    Exit Sub
ShowEntryDetail_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreoRetirar.ShowEntryDetail", Erl)
End Sub

Private Sub FillInboxGrid()
    Dim SlotIndex As Integer
    For SlotIndex = 1 To MAILBOX_INBOX_SLOTS
        Call MailboxInboxGrid.ClearSlot(SlotIndex)
    Next SlotIndex
    For SlotIndex = 1 To MailboxEntryCount
        If SlotIndex > MAILBOX_INBOX_SLOTS Then Exit For
        With MailboxEntries(SlotIndex)
            Call MailboxInboxGrid.SetItem(SlotIndex, .ObjIndex, CInt(.Amount), 0, .grhIndex, 0, 0, 0, 0, 0, .ItemName, .ElementalTags, 0)
        End With
    Next SlotIndex
    Call MailboxInboxGrid.SeleccionarItem(0)
    lblMailcount.Caption = MailboxEntryCount & "/" & MAILBOX_INBOX_SLOTS
    Call ShowEntryDetail(0)
End Sub

Private Sub MoverForm()
    On Error GoTo moverForm_Err
    Dim res As Long
    ReleaseCapture
    res = SendMessage(Me.hWnd, WM_SYSCOMMAND, MOUSE_MOVE, 0)
    Exit Sub
moverForm_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreoRetirar.MoverForm", Erl)
    Resume Next
End Sub

Private Sub Form_Load()
    On Error GoTo Form_Load_Err
    Me.Picture = LoadInterface(MAILBOX_WITHDRAW_BACKGROUND)
    Call FormParser.Parse_Form(Me)
    Call LoadLabels
    Call loadButtons
    Exit Sub
Form_Load_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreoRetirar.Form_Load", Erl)
    Resume Next
End Sub

Private Sub LoadLabels()
    On Error GoTo LoadLabels_Err
    Call ApplyMailboxStyle(lblMessageTitle, MAILBOX_TITLE_FONT, MAILBOX_SECTION_FONT_SIZE, True, MAILBOX_COLOR_WHITE)
    Call ApplyMailboxStyle(lblMailcount, MAILBOX_TEXT_FONT, MAILBOX_TEXT_FONT_SIZE, True, MAILBOX_COLOR_GOLD)
    Call ApplyMailboxStyle(lblHelp, MAILBOX_TEXT_FONT, MAILBOX_SMALL_FONT_SIZE, False, MAILBOX_COLOR_GRAY)
    Call ApplyMailboxStyle(lblSender, MAILBOX_TEXT_FONT, MAILBOX_TEXT_FONT_SIZE, True, MAILBOX_COLOR_WHITE)
    Call ApplyMailboxStyle(lblDate, MAILBOX_TEXT_FONT, MAILBOX_TEXT_FONT_SIZE, False, MAILBOX_COLOR_GRAY)
    Call ApplyMailboxStyle(lblMessage, MAILBOX_TEXT_FONT, MAILBOX_TEXT_FONT_SIZE, False, MAILBOX_COLOR_WHITE)
    Call ApplyMailboxStyle(lblnombre, MAILBOX_TEXT_FONT, MAILBOX_TEXT_FONT_SIZE, True, MAILBOX_COLOR_WHITE)
    Call ApplyMailboxStyle(lbldesc, MAILBOX_TEXT_FONT, MAILBOX_SMALL_FONT_SIZE, False, MAILBOX_COLOR_GRAY)
    lblMessageTitle.Caption = JsonLanguage.Item("CORREO_MENSAJE")
    lblHelp.Caption = JsonLanguage.Item("CORREO_AYUDA_RETIRAR")
    Exit Sub
LoadLabels_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreoRetirar.LoadLabels", Erl)
    Resume Next
End Sub

Private Sub Form_Activate()
    On Error GoTo Form_Activate_Err
    If hasBeenCentered Then Exit Sub
    Call CenterFormOnGameplay(Me)
    hasBeenCentered = True
    Exit Sub
Form_Activate_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreoRetirar.Form_Activate", Erl)
    Resume Next
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error GoTo Form_Unload_Err
    hasBeenCentered = False
    MailboxWithdrawPanelOpen = False
    Call UpdateMainInventoryLock
    Set MailboxInboxGrid = Nothing
    Exit Sub
Form_Unload_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreoRetirar.Form_Unload", Erl)
    Resume Next
End Sub

Private Sub Form_Deactivate()
    On Error GoTo Form_Deactivate_Err
    Unload Me
    Exit Sub
Form_Deactivate_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreoRetirar.Form_Deactivate", Erl)
End Sub

Private Sub loadButtons()
    Set cBotonRetirar = New clsGraphicalButton
    Set cBotonCerrar = New clsGraphicalButton
    Call cBotonCerrar.Initialize(salir, "boton-cerrar-default.bmp", "boton-cerrar-over.bmp", "boton-cerrar-off.bmp", Me)
    Call cBotonRetirar.Initialize(cmdRetirar, "boton-retirar-default.bmp", "boton-retirar-over.bmp", "boton-retirar-off.bmp", Me)
End Sub

Private Sub cmdRetirar_Click()
    On Error GoTo cmdRetirar_Click_Err
    Call WithdrawSelectedMail
    Exit Sub
cmdRetirar_Click_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreoRetirar.cmdRetirar_Click", Erl)
End Sub

Private Sub WithdrawSelectedMail()
    Dim SelectedSlot As Integer
    SelectedSlot = MailboxInboxGrid.SelectedItem
    If SelectedSlot < 1 Or SelectedSlot > MailboxEntryCount Then Exit Sub
    Call WriteMailboxWithdraw(MailboxEntries(SelectedSlot).mailId)
End Sub

Private Sub interface_DblClick()
    On Error GoTo interface_DblClick_Err
    If MailboxInboxGrid.ClickedInside And MailboxInboxGrid.IsItemSelected Then Call WithdrawSelectedMail
    Exit Sub
interface_DblClick_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreoRetirar.interface_DblClick", Erl)
    Resume Next
End Sub

Private Sub salir_Click()
    Unload Me
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    If KeyAscii <> vbKeyEscape Then Exit Sub
    KeyAscii = 0
    Unload Me
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MoverForm
End Sub

Private Sub interface_Paint()
    On Error GoTo interface_Paint_Err
    If Not MailboxInboxGrid Is Nothing Then Call MailboxInboxGrid.SeleccionarItem(MailboxInboxGrid.SelectedItem)
    Exit Sub
interface_Paint_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreoRetirar.interface_Paint", Erl)
End Sub
