VERSION 5.00
Begin VB.Form frmCorreoEnviar 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "Cadena de finanzas Goliath"
   ClientHeight    =   7215
   ClientLeft      =   0
   ClientTop       =   -75
   ClientWidth     =   8160
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   481
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   544
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox txtRecipient 
      Height          =   735
      Left            =   5760
      MaxLength       =   30
      TabIndex        =   5
      Text            =   "Text1"
      Top             =   1440
      Width           =   1695
   End
   Begin VB.Timer tmrNumber 
      Enabled         =   0   'False
      Interval        =   30
      Left            =   0
      Top             =   0
   End
   Begin VB.TextBox cantidad 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   3690
      TabIndex        =   4
      Text            =   "1"
      Top             =   6555
      Width           =   810
   End
   Begin VB.PictureBox interface 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      CausesValidation=   0   'False
      ClipControls    =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   3660
      Left            =   630
      MousePointer    =   99  'Custom
      ScaleHeight     =   244
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   459
      TabIndex        =   0
      Top             =   1605
      Width           =   6885
      Begin VB.TextBox txtMessage 
         Height          =   735
         Left            =   5040
         MaxLength       =   100
         MultiLine       =   -1  'True
         TabIndex        =   6
         Text            =   "frmCorreoEnviar.frx":0000
         Top             =   1200
         Width           =   1695
      End
   End
   Begin VB.Image salir 
      Height          =   375
      Left            =   7680
      Top             =   0
      Width           =   495
   End
   Begin VB.Image cmdMenos 
      Height          =   315
      Left            =   3195
      Tag             =   "0"
      Top             =   6525
      Width           =   315
   End
   Begin VB.Image cmdMas 
      Height          =   315
      Left            =   4650
      Tag             =   "0"
      Top             =   6480
      Width           =   315
   End
   Begin VB.Label lblSendCost 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   6360
      TabIndex        =   3
      Top             =   5520
      Width           =   1215
   End
   Begin VB.Label lblnombre 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "(Vacio)"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   2520
      TabIndex        =   2
      Top             =   5700
      Width           =   3135
   End
   Begin VB.Label lbldesc 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "descripción"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   6
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0C0C0&
      Height          =   495
      Left            =   2520
      TabIndex        =   1
      Top             =   5910
      Width           =   3135
   End
   Begin VB.Image cmdEnviar 
      Height          =   420
      Left            =   5505
      Tag             =   "0"
      Top             =   6465
      Width           =   1830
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
    Me.Picture = LoadInterface(MAILBOX_PANEL_BACKGROUND)
    Call FormParser.Parse_Form(Me)
    cantidad.BackColor = RGB(18, 19, 13)
    txtRecipient.BackColor = RGB(18, 19, 13)
    txtMessage.BackColor = RGB(18, 19, 13)
    Call loadButtons
    Exit Sub
Form_Load_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreoEnviar.Form_Load", Erl)
    Resume Next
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

Private Sub loadButtons()
    Set cBotonEnviar = New clsGraphicalButton
    Set cBotonMas = New clsGraphicalButton
    Set cBotonMenos = New clsGraphicalButton
    Set cBotonCerrar = New clsGraphicalButton
    Call cBotonCerrar.Initialize(salir, "boton-cerrar-default.bmp", "boton-cerrar-over.bmp", "boton-cerrar-off.bmp", Me)
    Call cBotonMas.Initialize(cmdMas, "boton-sm-mas-default.bmp", "boton-sm-mas-over.bmp", "boton-sm-mas-off.bmp", Me)
    Call cBotonMenos.Initialize(cmdMenos, "boton-sm-menos-default.bmp", "boton-sm-menos-over.bmp", "boton-sm-menos-off.bmp", Me)
    Call cBotonEnviar.Initialize(cmdEnviar, "boton-transferir-default.bmp", "boton-transferir-over.bmp", "boton-transferir-off.bmp", Me)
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
    If KeyAscii = vbKeyEscape Then Unload Me
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MoverForm
End Sub

Private Sub txtRecipient_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyBack Then Exit Sub
    If KeyAscii = vbKeyEscape Then
        Unload Me
        Exit Sub
    End If
    If InStr(" abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ", Chr(KeyAscii)) = 0 Then KeyAscii = 0
End Sub

Private Sub cantidad_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyEscape Then
        Unload Me
        Exit Sub
    End If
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
