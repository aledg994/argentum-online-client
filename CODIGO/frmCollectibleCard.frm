VERSION 5.00
Begin VB.Form frmCollectibleCard 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Card Viewer"
   ClientHeight    =   8970
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   6555
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8970
   ScaleWidth      =   6555
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox picCollectibleCard 
      AutoRedraw      =   -1  'True
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      ForeColor       =   &H80000008&
      Height          =   9000
      Left            =   0
      ScaleHeight     =   8940
      ScaleWidth      =   6525
      TabIndex        =   0
      Top             =   0
      Width           =   6585
      Begin VB.CommandButton cmdAccept 
         Caption         =   "Add to collection"
         Height          =   375
         Left            =   2160
         TabIndex        =   1
         Top             =   8520
         Width           =   2175
      End
   End
End
Attribute VB_Name = "frmCollectibleCard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private selectedCardSlot     As Integer
Private selectedCardObjIndex As Integer

Public Property Get ShownCardObjIndex() As Integer
    ShownCardObjIndex = selectedCardObjIndex
End Property

Public Sub ShowCard(ByVal CardSlot As Integer, ByVal CardObjIndex As Integer)
    On Error GoTo ShowCard_Err
    selectedCardSlot = CardSlot
    selectedCardObjIndex = CardObjIndex
    cmdAccept.visible = True
    Me.visible = True
    Exit Sub

ShowCard_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCollectibleCard.ShowCard", Erl)
End Sub

Private Sub cmdAccept_Click()
    On Error GoTo cmdAccept_Click_Err
    Me.visible = False
    If selectedCardSlot < 1 Then Exit Sub

    ' The inventory may have changed while the viewer was open
    If frmMain.Inventario.ObjIndex(selectedCardSlot) <> selectedCardObjIndex Then Exit Sub

    Call WriteUseItem(selectedCardSlot)
    Exit Sub

cmdAccept_Click_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCollectibleCard.cmdAccept_Click", Erl)
End Sub

Private Sub Form_Load()
    On Error GoTo Form_Load_Err
    Me.Move (screen.Width - Me.Width) \ 2, (screen.Height - Me.Height) \ 2
    cmdAccept.Caption = JsonLanguage.Item("MSG_ADD_TO_ALBUM_COLLECTION")
    frmCollectibleCard.Caption = JsonLanguage.Item("CAPTION_CARD_VIEWER")
    Exit Sub

Form_Load_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmCollectibleCard.Form_Load", Erl)
End Sub
