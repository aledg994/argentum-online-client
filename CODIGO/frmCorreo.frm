VERSION 5.00
Begin VB.Form frmCorreo 
   BackColor       =   &H00000000&
   BorderStyle     =   0  'None
   Caption         =   "Operación bancaria"
   ClientHeight    =   7215
   ClientLeft      =   0
   ClientTop       =   -75
   ClientWidth     =   8175
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   481
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   545
   ShowInTaskbar   =   0   'False
   Begin VB.Timer tmrNumber 
      Enabled         =   0   'False
      Interval        =   30
      Left            =   0
      Top             =   0
   End
   Begin VB.Image cmdCerrar 
      Height          =   420
      Left            =   7680
      Top             =   0
      Width           =   510
   End
   Begin VB.Image cmdTransferir 
      Height          =   420
      Left            =   5250
      Top             =   6220
      Width           =   1830
   End
   Begin VB.Image cmdBoveda 
      Height          =   420
      Left            =   4570
      Top             =   5010
      Width           =   1830
   End
   Begin VB.Image cmdEnviar 
      Height          =   420
      Left            =   3170
      Top             =   6230
      Width           =   1830
   End
   Begin VB.Image cmdRetirar 
      Height          =   420
      Left            =   1080
      Top             =   6230
      Width           =   1830
   End
   Begin VB.Label lblPending 
      BackStyle       =   0  'Transparent
      Caption         =   "0"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000080FF&
      Height          =   255
      Left            =   4440
      TabIndex        =   0
      Top             =   1300
      Width           =   1095
   End
End
Attribute VB_Name = "frmCorreo"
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
'Respective portions copyrighted by contributors listed below.
'
'This library is free software; you can redistribute it and/or
'modify it under the terms of the GNU Lesser General Public
'License as published by the Free Software Foundation version 2.1 of
'the License
'
'This library is distributed in the hope that it will be useful,
'but WITHOUT ANY WARRANTY; without even the implied warranty of
'MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the GNU
'Lesser General Public License for more details.
'
'You should have received a copy of the GNU Lesser General Public
'License along with this library; if not, write to the Free Software
'Foundation, Inc., 59 Temple Place, Suite 330, Boston, MA  02111-1307  USA
'Augusto José Rando (barrin@imperiumao.com.ar)
'   - First Relase
Option Explicit

Private hasBeenCentered As Boolean
Private cBotonEnviar    As clsGraphicalButton
Private cBotonRetirar   As clsGraphicalButton
Private cBotonCerrar    As clsGraphicalButton

Public Sub ShowMailbox()
    On Error GoTo ShowMailbox_Err
    Call RefreshPendingCount
    MailboxChoicePanelOpen = True
    Call UpdateMainInventoryLock
    Me.Show vbModeless, GetGameplayForm()
    Exit Sub
ShowMailbox_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreo.ShowMailbox", Erl)
    Resume Next
End Sub

Public Sub RefreshPendingCount()
    On Error GoTo RefreshPendingCount_Err
    lblPending.ForeColor = RGB(235, 164, 14)
    lblPending.Caption = JsonLanguage.Item("CORREO_EN_ESPERA") & " " & MailboxPendingCount
    Exit Sub
RefreshPendingCount_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreo.RefreshPendingCount", Erl)
    Resume Next
End Sub

Private Sub Form_Load()
    On Error GoTo Form_Load_Err
    Call Aplicar_Transparencia(Me.hWnd, 240)
    Call FormParser.Parse_Form(Me)
    Me.Picture = LoadInterface(MAILBOX_CHOICE_BACKGROUND)
    Call loadButtons
    Exit Sub
Form_Load_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreo.Form_Load", Erl)
    Resume Next
End Sub

Private Sub Form_Activate()
    On Error GoTo Form_Activate_Err
    If hasBeenCentered Then Exit Sub
    Call CenterFormOnGameplay(Me)
    hasBeenCentered = True
    Exit Sub
Form_Activate_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreo.Form_Activate", Erl)
    Resume Next
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error GoTo Form_Unload_Err
    hasBeenCentered = False
    MailboxChoicePanelOpen = False
    Call UpdateMainInventoryLock
    Exit Sub
Form_Unload_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreo.Form_Unload", Erl)
    Resume Next
End Sub

Private Sub loadButtons()
    Set cBotonEnviar = New clsGraphicalButton
    Set cBotonRetirar = New clsGraphicalButton
    Set cBotonCerrar = New clsGraphicalButton
    Call cBotonEnviar.Initialize(cmdEnviar, "boton-transferir-default.bmp", "boton-transferir-over.bmp", "boton-transferir-off.bmp", Me)
    Call cBotonRetirar.Initialize(cmdRetirar, "boton-retirar-default.bmp", "boton-retirar-over.bmp", "boton-retirar-off.bmp", Me)
    Call cBotonCerrar.Initialize(cmdCerrar, "boton-cerrar-default.bmp", "boton-cerrar-over.bmp", "boton-cerrar-off.bmp", Me)
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    On Error GoTo Form_KeyPress_Err
    If KeyAscii = vbKeyEscape Then Unload Me
    Exit Sub
Form_KeyPress_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreo.Form_KeyPress", Erl)
    Resume Next
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MoverForm Me.hWnd
End Sub

Private Sub cmdEnviar_Click()
    On Error GoTo cmdEnviar_Click_Err
    Unload Me
    Call frmCorreoEnviar.ShowSendPanel
    Exit Sub
cmdEnviar_Click_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreo.cmdEnviar_Click", Erl)
End Sub

Private Sub cmdRetirar_Click()
    On Error GoTo cmdRetirar_Click_Err
    Unload Me
    Call WriteMailboxRequestInbox
    Exit Sub
cmdRetirar_Click_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCorreo.cmdRetirar_Click", Erl)
End Sub

Private Sub cmdCerrar_Click()
    Unload Me
End Sub
