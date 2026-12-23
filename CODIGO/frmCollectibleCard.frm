VERSION 5.00
Begin VB.Form frmCollectibleCard 
   Appearance      =   0  'Flat
   AutoRedraw      =   -1  'True
   BackColor       =   &H80000005&
   BorderStyle     =   0  'None
   Caption         =   "Card Viewer"
   ClientHeight    =   10440
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   7395
   FillColor       =   &H00C0C0C0&
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   10440
   ScaleWidth      =   7395
   ShowInTaskbar   =   0   'False
   Begin VB.PictureBox picCollectibleCard 
      AutoRedraw      =   -1  'True
      AutoSize        =   -1  'True
      BackColor       =   &H80000008&
      BorderStyle     =   0  'None
      Height          =   9000
      Left            =   350
      ScaleHeight     =   9000
      ScaleWidth      =   6585
      TabIndex        =   0
      Top             =   240
      Width           =   6585
   End
   Begin VB.Image imgCerrar 
      Height          =   360
      Left            =   6935
      Top             =   10
      Width           =   435
   End
   Begin VB.Image imgAgregarCarta 
      Height          =   495
      Left            =   2080
      Top             =   9630
      Width           =   2775
   End
End
Attribute VB_Name = "frmCollectibleCard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private hasBeenCentered As Boolean

Private selectedCardSlot     As Integer
Private selectedCardObjIndex As Integer
Private cBotonAgregarCarta As clsGraphicalButton
Private cBotonCerrar As clsGraphicalButton

Public Property Get ShownCardObjIndex() As Integer
    ShownCardObjIndex = selectedCardObjIndex
End Property

Public Sub ShowCard(ByVal CardSlot As Integer, ByVal CardObjIndex As Integer)
    On Error GoTo ShowCard_Err
    selectedCardSlot = CardSlot
    selectedCardObjIndex = CardObjIndex
    ' The viewer is hidden, not unloaded, so it must be centered again every time it opens
    hasBeenCentered = False
    Me.visible = True
    Call Me.SetFocus
    Exit Sub
ShowCard_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCollectibleCard.ShowCard", Erl)
End Sub

Private Sub Form_Load()
    On Error GoTo Form_Load_Err
    frmCollectibleCard.Picture = LoadInterface("ventanacartas.bmp")
    Call LoadButtons
    Call Aplicar_Transparencia(Me.hWnd, 240)
    Exit Sub
Form_Load_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCollectibleCard.Form_Load", Erl)
End Sub

Private Sub Form_Activate()
    On Error GoTo Form_Activate_Err
    If hasBeenCentered Then Exit Sub
    Call CenterFormOnGameplay(Me)
    ' The viewer is taller than the gameplay area, so center it vertically on the whole window
    Me.Top = frmMain.Top + (frmMain.Height - Me.Height) \ 2
    hasBeenCentered = True
    Exit Sub
Form_Activate_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCollectibleCard.Form_Activate", Erl)
End Sub

Private Sub Form_Deactivate()
    On Error GoTo Form_Deactivate_Err
    Me.visible = False
    Exit Sub
Form_Deactivate_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCollectibleCard.Form_Deactivate", Erl)
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error GoTo Form_KeyDown_Err
    If KeyCode = vbKeyEscape Then Me.visible = False
    Exit Sub
Form_KeyDown_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCollectibleCard.Form_KeyDown", Erl)
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
    On Error GoTo Form_MouseMove_Err
    If Button = vbLeftButton Then Call MoverForm(Me.hWnd)
    Exit Sub
Form_MouseMove_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCollectibleCard.Form_MouseMove", Erl)
End Sub

Private Sub imgAgregarCarta_Click()
    On Error GoTo imgAgregarCarta_Click_Err
    Me.visible = False
    If selectedCardSlot < 1 Then Exit Sub

    ' The inventory may have changed while the viewer was open
    If frmMain.Inventario.ObjIndex(selectedCardSlot) <> selectedCardObjIndex Then Exit Sub

    Call WriteUseItem(selectedCardSlot)
    Exit Sub
imgAgregarCarta_Click_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCollectibleCard.imgAgregarCarta_Click", Erl)
End Sub

Private Sub imgCerrar_Click()
    On Error GoTo imgCerrar_Click_Err
    Me.visible = False
    Exit Sub
imgCerrar_Click_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCollectibleCard.imgCerrar_Click", Erl)
End Sub

Private Sub LoadButtons()
    Set cBotonCerrar = New clsGraphicalButton
    Call cBotonCerrar.Initialize(imgCerrar, "boton-cerrar-default.bmp", "boton-cerrar-over.bmp", "boton-cerrar-off.bmp", Me)
    Set cBotonAgregarCarta = New clsGraphicalButton
    Call cBotonAgregarCarta.Initialize(imgAgregarCarta, "boton-agregarcarta-default.bmp", "boton-agregarcarta-over.bmp", "boton-agregarcarta-off.bmp", Me)
End Sub

