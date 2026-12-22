VERSION 5.00
Begin VB.Form frmCorreoEnviar 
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
      Height          =   3660
      Left            =   630
      MousePointer    =   99  'Custom
      ScaleHeight     =   244
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   210
      TabIndex        =   0
      Top             =   1605
      Width           =   3150
   End
   Begin VB.TextBox txtRecipient 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H00FFFFFF&
      Height          =   225
      Left            =   4440
      MaxLength       =   30
      TabIndex        =   1
      Top             =   2040
      Width           =   3045
   End
   Begin VB.TextBox txtMessage 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H00FFFFFF&
      Height          =   1260
      Left            =   4440
      MaxLength       =   100
      MultiLine       =   -1  'True
      TabIndex        =   2
      Top             =   2805
      Width           =   3045
   End
   Begin VB.TextBox cantidad 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   3690
      TabIndex        =   3
      Text            =   "1"
      Top             =   6555
      Width           =   810
   End
   Begin VB.Timer tmrNumber 
      Enabled         =   0   'False
      Interval        =   30
      Left            =   0
      Top             =   0
   End
   Begin VB.Image salir 
      Height          =   420
      Left            =   7695
      Top             =   0
      Width           =   465
   End
   Begin VB.Image cmdMenos 
      Height          =   315
      Left            =   3195
      Top             =   6525
      Width           =   315
   End
   Begin VB.Image cmdMas 
      Height          =   315
      Left            =   4650
      Top             =   6510
      Width           =   315
   End
   Begin VB.Image cmdEnviar 
      Height          =   420
      Left            =   5445
      Top             =   6465
      Width           =   1980
   End
   Begin VB.Label lblRecipientTitle 
      BackStyle       =   0  'Transparent
      Height          =   255
      Left            =   4395
      TabIndex        =   6
      Top             =   1680
      Width           =   3135
   End
   Begin VB.Label lblMessageTitle 
      BackStyle       =   0  'Transparent
      Height          =   255
      Left            =   4395
      TabIndex        =   7
      Top             =   2445
      Width           =   3135
   End
   Begin VB.Label lblMessageCounter 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      Height          =   210
      Left            =   4395
      TabIndex        =   8
      Top             =   4170
      Width           =   3135
   End
   Begin VB.Label lblSendCost 
      BackStyle       =   0  'Transparent
      Height          =   255
      Left            =   4395
      TabIndex        =   9
      Top             =   4590
      Width           =   3135
   End
   Begin VB.Label lblnombre 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Height          =   225
      Left            =   2520
      TabIndex        =   4
      Top             =   5535
      UseMnemonic     =   0   'False
      Width           =   3135
   End
   Begin VB.Label lbldesc 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Height          =   420
      Left            =   2520
      TabIndex        =   5
      Top             =   5850
      UseMnemonic     =   0   'False
      Width           =   3135
   End
End
Attribute VB_Name = "frmCorreoEnviar"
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
Private cBotonEnviar    As clsGraphicalButton
Private cBotonMas       As clsGraphicalButton
Private cBotonMenos     As clsGraphicalButton
Private cBotonCerrar    As clsGraphicalButton
Private m_Increment     As Integer
Private m_Interval      As Integer
Const WM_SYSCOMMAND     As Long = &H112&
Const MOUSE_MOVE        As Long = &HF012&
Private Declare Function ReleaseCapture Lib "user32" () As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Long) As Long

Public Sub ShowSendPanel()
    On Error GoTo ShowSendPanel_Err
    Set MailboxSendInventory = New clsGrapchicalInventory
    Call MailboxSendInventory.Initialize(interface, MAX_INVENTORY_SLOTS, MAILBOX_GRID_WIDTH, 0, 0, 0, MAILBOX_GRID_SPACING, MAILBOX_GRID_SPACING, True)
    lblSendCost.Caption = JsonLanguage.Item("CORREO_COSTO_ENVIO") & " " & PonerPuntos(MailboxSendCost)
    MailboxSendPanelOpen = True
    Call UpdateMainInventoryLock
    Me.Show vbModeless, GetGameplayForm()
    Me.Refresh
    Call CopyMainInventoryTo(MailboxSendInventory)
    Call ClearSendFields
    Exit Sub
ShowSendPanel_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreoEnviar.ShowSendPanel", Erl)
    Resume Next
End Sub

Public Sub OnSendCompleted()
    On Error GoTo OnSendCompleted_Err
    Call ClearSendFields
    Exit Sub
OnSendCompleted_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreoEnviar.OnSendCompleted", Erl)
End Sub

Private Sub ClearSendFields()
    txtRecipient.Text = vbNullString
    txtMessage.Text = vbNullString
    cantidad.Text = "1"
    lblnombre.Caption = vbNullString
    lbldesc.Caption = vbNullString
    If Not MailboxSendInventory Is Nothing Then Call MailboxSendInventory.SeleccionarItem(0)
End Sub

Private Sub MoverForm()
    On Error GoTo moverForm_Err
    Dim res As Long
    ReleaseCapture
    res = SendMessage(Me.hWnd, WM_SYSCOMMAND, MOUSE_MOVE, 0)
    Exit Sub
moverForm_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreoEnviar.MoverForm", Erl)
    Resume Next
End Sub

Private Sub Form_Load()
    On Error GoTo Form_Load_Err
    Me.Picture = LoadInterface(MAILBOX_SEND_BACKGROUND)
    Call FormParser.Parse_Form(Me)
    Call LoadLabels
    Call loadButtons
    Exit Sub
Form_Load_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreoEnviar.Form_Load", Erl)
    Resume Next
End Sub

Private Sub LoadLabels()
    On Error GoTo LoadLabels_Err
    cantidad.BackColor = MAILBOX_COLOR_FIELD
    txtRecipient.BackColor = MAILBOX_COLOR_FIELD
    txtMessage.BackColor = MAILBOX_COLOR_FIELD
    Call ApplyMailboxStyle(lblRecipientTitle, MAILBOX_TITLE_FONT, MAILBOX_SECTION_FONT_SIZE, True, MAILBOX_COLOR_WHITE)
    Call ApplyMailboxStyle(lblMessageTitle, MAILBOX_TITLE_FONT, MAILBOX_SECTION_FONT_SIZE, True, MAILBOX_COLOR_WHITE)
    Call ApplyMailboxStyle(lblSendCost, MAILBOX_TITLE_FONT, MAILBOX_SECTION_FONT_SIZE, True, MAILBOX_COLOR_GOLD)
    Call ApplyMailboxStyle(lblMessageCounter, MAILBOX_TEXT_FONT, MAILBOX_SMALL_FONT_SIZE, False, MAILBOX_COLOR_GRAY)
    Call ApplyMailboxStyle(lblnombre, MAILBOX_TEXT_FONT, MAILBOX_TEXT_FONT_SIZE, True, MAILBOX_COLOR_WHITE)
    Call ApplyMailboxStyle(lbldesc, MAILBOX_TEXT_FONT, MAILBOX_SMALL_FONT_SIZE, False, MAILBOX_COLOR_GRAY)
    Call ApplyMailboxStyle(txtRecipient, MAILBOX_TEXT_FONT, MAILBOX_TEXT_FONT_SIZE, False, MAILBOX_COLOR_WHITE)
    Call ApplyMailboxStyle(txtMessage, MAILBOX_TEXT_FONT, MAILBOX_TEXT_FONT_SIZE, False, MAILBOX_COLOR_WHITE)
    Call ApplyMailboxStyle(cantidad, MAILBOX_TEXT_FONT, MAILBOX_TEXT_FONT_SIZE, True, MAILBOX_COLOR_WHITE)
    lblRecipientTitle.Caption = JsonLanguage.Item("CORREO_DESTINATARIO")
    lblMessageTitle.Caption = JsonLanguage.Item("CORREO_MENSAJE")
    Call UpdateMessageCounter
    Exit Sub
LoadLabels_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreoEnviar.LoadLabels", Erl)
    Resume Next
End Sub

Private Sub UpdateMessageCounter()
    lblMessageCounter.Caption = Len(txtMessage.Text) & "/" & MAILBOX_MESSAGE_MAX_LENGTH
End Sub

Private Sub txtMessage_Change()
    Call UpdateMessageCounter
End Sub

Private Sub txtMessage_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then KeyAscii = 0
End Sub

Private Sub Form_Activate()
    On Error GoTo Form_Activate_Err
    If hasBeenCentered Then Exit Sub
    Call CenterFormOnGameplay(Me)
    hasBeenCentered = True
    Exit Sub
Form_Activate_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreoEnviar.Form_Activate", Erl)
    Resume Next
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error GoTo Form_Unload_Err
    hasBeenCentered = False
    tmrNumber.enabled = False
    MailboxSendPanelOpen = False
    Call UpdateMainInventoryLock
    Set MailboxSendInventory = Nothing
    Exit Sub
Form_Unload_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreoEnviar.Form_Unload", Erl)
    Resume Next
End Sub

Private Sub Form_Deactivate()
    On Error GoTo Form_Deactivate_Err
    Unload Me
    Exit Sub
Form_Deactivate_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreoEnviar.Form_Deactivate", Erl)
End Sub

Private Sub loadButtons()
    Set cBotonEnviar = New clsGraphicalButton
    Set cBotonMas = New clsGraphicalButton
    Set cBotonMenos = New clsGraphicalButton
    Set cBotonCerrar = New clsGraphicalButton
    Call cBotonCerrar.Initialize(salir, "boton-cerrar-default.bmp", "boton-cerrar-over.bmp", "boton-cerrar-off.bmp", Me)
    Call cBotonMas.Initialize(cmdMas, "boton-sm-mas-default.bmp", "boton-sm-mas-over.bmp", "boton-sm-mas-off.bmp", Me)
    Call cBotonMenos.Initialize(cmdMenos, "boton-sm-menos-default.bmp", "boton-sm-menos-over.bmp", "boton-sm-menos-off.bmp", Me)
    Call cBotonEnviar.Initialize(cmdEnviar, "boton-enviar-default.bmp", "boton-enviar-over.bmp", "boton-enviar-off.bmp", Me)
End Sub

Private Sub cmdEnviar_Click()
    On Error GoTo cmdEnviar_Click_Err
    Dim SelectedSlot  As Integer
    Dim recipientName As String
    Dim sendAmount    As Long
    SelectedSlot = MailboxSendInventory.SelectedItem
    If SelectedSlot <= 0 Then
        lbldesc.Caption = JsonLanguage.Item("CORREO_ELEGI_ITEM")
        Exit Sub
    End If
    recipientName = Trim$(txtRecipient.Text)
    If LenB(recipientName) = 0 Then
        lbldesc.Caption = JsonLanguage.Item("CORREO_DESTINATARIO_VACIO")
        Exit Sub
    End If
    sendAmount = min(val(cantidad.Text), MailboxSendInventory.Amount(SelectedSlot))
    If sendAmount < 1 Then Exit Sub
    Call WriteMailboxSend(recipientName, SelectedSlot, CInt(sendAmount), txtMessage.Text)
    Exit Sub
cmdEnviar_Click_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreoEnviar.cmdEnviar_Click", Erl)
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

Private Sub txtRecipient_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyBack Then Exit Sub
    If InStr(" abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ", Chr(KeyAscii)) = 0 Then KeyAscii = 0
End Sub

Private Sub cantidad_KeyPress(KeyAscii As Integer)
    If KeyAscii <> vbKeyBack And (KeyAscii < 48 Or KeyAscii > 57) Then KeyAscii = 0
End Sub

Private Sub cantidad_Change()
    If val(cantidad.Text) < 1 Then cantidad.Text = "1"
    If val(cantidad.Text) > MAX_INVENTORY_OBJS Then
        cantidad.Text = CStr(MAX_INVENTORY_OBJS)
        cantidad.SelStart = Len(cantidad.Text)
    End If
End Sub

Private Sub cmdMas_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    cantidad.Text = CStr(val(cantidad.Text) + 1)
    m_Increment = 1
    tmrNumber.Interval = 30
    tmrNumber.enabled = True
End Sub

Private Sub cmdMas_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    tmrNumber.enabled = False
End Sub

Private Sub cmdMenos_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    cantidad.Text = CStr(val(cantidad.Text) - 1)
    m_Increment = -1
    tmrNumber.Interval = 30
    tmrNumber.enabled = True
End Sub

Private Sub cmdMenos_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    tmrNumber.enabled = False
End Sub

Private Sub tmrNumber_Timer()
    On Error GoTo tmrNumber_Timer_Err
    cantidad.Text = CStr(val(cantidad.Text) + m_Increment)
    If val(cantidad.Text) < 1 Then
        cantidad.Text = "1"
    ElseIf val(cantidad.Text) > MAX_INVENTORY_OBJS Then
        cantidad.Text = CStr(MAX_INVENTORY_OBJS)
    End If
    If m_Interval > 1 Then
        m_Interval = m_Interval - 1
        tmrNumber.Interval = m_Interval
    End If
    Exit Sub
tmrNumber_Timer_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreoEnviar.tmrNumber_Timer", Erl)
    Resume Next
End Sub

Private Sub interface_Paint()
    On Error GoTo interface_Paint_Err
    If Not MailboxSendInventory Is Nothing Then Call MailboxSendInventory.SeleccionarItem(MailboxSendInventory.SelectedItem)
    Exit Sub
interface_Paint_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreoEnviar.interface_Paint", Erl)
End Sub
