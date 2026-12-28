VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmMapaGrande 
   Appearance      =   0  'Flat
   BackColor       =   &H80000006&
   BorderStyle     =   0  'None
   ClientHeight    =   10785
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11565
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   719
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   771
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox txtSearchMap 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   9330
      TabIndex        =   16
      Top             =   465
      Width           =   615
   End
   Begin VB.PictureBox PlayerView 
      Appearance      =   0  'Flat
      BackColor       =   &H000A0A0A&
      BorderStyle     =   0  'None
      ClipControls    =   0   'False
      ForeColor       =   &H80000008&
      Height          =   2940
      Left            =   8520
      ScaleHeight     =   196
      ScaleMode       =   0  'User
      ScaleWidth      =   180
      TabIndex        =   10
      Top             =   5355
      Width           =   2700
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   480
      Left            =   8685
      ScaleHeight     =   33.032
      ScaleMode       =   0  'User
      ScaleWidth      =   32
      TabIndex        =   9
      Top             =   9750
      Width           =   480
   End
   Begin MSComctlLib.ListView ListView1 
      Height          =   960
      Left            =   8520
      TabIndex        =   3
      Top             =   3900
      Width           =   2700
      _ExtentX        =   4763
      _ExtentY        =   1693
      View            =   3
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      HideColumnHeaders=   -1  'True
      FullRowSelect   =   -1  'True
      _Version        =   393217
      ForeColor       =   16777215
      BackColor       =   657930
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      NumItems        =   3
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Text            =   "Criatura"
         Object.Width           =   3575
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Alignment       =   1
         SubItemIndex    =   1
         Text            =   "Cantidad"
         Object.Width           =   818
      EndProperty
      BeginProperty ColumnHeader(3) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Alignment       =   1
         SubItemIndex    =   2
         Text            =   "Index"
         Object.Width           =   0
      EndProperty
   End
   Begin MSComctlLib.ListView listdrop 
      Height          =   780
      Left            =   9360
      TabIndex        =   8
      Top             =   9600
      Width           =   1800
      _ExtentX        =   3175
      _ExtentY        =   1376
      View            =   3
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   -1  'True
      HideColumnHeaders=   -1  'True
      FlatScrollBar   =   -1  'True
      FullRowSelect   =   -1  'True
      _Version        =   393217
      ForeColor       =   16777215
      BackColor       =   657930
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      NumItems        =   2
      BeginProperty ColumnHeader(1) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         Text            =   "item"
         Object.Width           =   3177
      EndProperty
      BeginProperty ColumnHeader(2) {BDD1F052-858B-11D1-B16A-00C0F0283628} 
         SubItemIndex    =   1
         Text            =   "grhindex"
         Object.Width           =   0
      EndProperty
   End
   Begin VB.PictureBox picMap 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      AutoSize        =   -1  'True
      BackColor       =   &H00000000&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   8910
      Left            =   480
      ScaleHeight     =   594
      ScaleMode       =   3  'Pixel
      ScaleWidth      =   512
      TabIndex        =   0
      Top             =   1410
      Width           =   7680
      Begin VB.Shape Shape2 
         BackColor       =   &H00FF0000&
         BorderColor     =   &H00C00000&
         FillColor       =   &H0000FFFF&
         Height          =   405
         Left            =   600
         Top             =   600
         Visible         =   0   'False
         Width           =   405
      End
      Begin VB.Shape llamadadeclan 
         BackColor       =   &H00FF0000&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H00FF0000&
         BorderWidth     =   2
         Height          =   75
         Left            =   240
         Shape           =   1  'Square
         Tag             =   "0"
         Top             =   120
         Visible         =   0   'False
         Width           =   75
      End
      Begin VB.Shape Shape1 
         BackColor       =   &H000000FF&
         BackStyle       =   1  'Opaque
         BorderColor     =   &H000000FF&
         BorderWidth     =   2
         Height          =   75
         Left            =   4800
         Shape           =   1  'Square
         Top             =   4800
         Width           =   75
      End
      Begin VB.Shape lblAllies 
         BorderColor     =   &H000000C0&
         FillColor       =   &H0000FFFF&
         Height          =   405
         Left            =   1920
         Top             =   2880
         Visible         =   0   'False
         Width           =   405
      End
      Begin VB.Label lblPos 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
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
         Left            =   180
         TabIndex        =   1
         Top             =   8220
         Width           =   60
      End
      Begin VB.Image imgSwitchWorld 
         Height          =   435
         Index           =   1
         Left            =   8790
         Tag             =   "0"
         Top             =   0
         Width           =   435
      End
   End
   Begin VB.Timer tmrPreview 
      Enabled         =   0   'False
      Interval        =   240
      Left            =   120
      Top             =   120
   End
   Begin VB.Label lblPercentageDrop 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "100%"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   8730
      TabIndex        =   17
      Top             =   9570
      Width           =   420
   End
   Begin VB.Shape Shape3 
      BorderColor     =   &H000000C0&
      FillColor       =   &H0000FFFF&
      Height          =   405
      Left            =   0
      Top             =   0
      Visible         =   0   'False
      Width           =   405
   End
   Begin VB.Image cmdSearch 
      Height          =   375
      Left            =   9960
      Top             =   450
      Width           =   375
   End
   Begin VB.Label Label9 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   8580
      TabIndex        =   15
      Top             =   8775
      Visible         =   0   'False
      Width           =   2595
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   8550
      TabIndex        =   14
      Top             =   7350
      Visible         =   0   'False
      Width           =   2655
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Height          =   255
      Left            =   9000
      TabIndex        =   13
      Top             =   2160
      Width           =   975
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Height          =   255
      Left            =   8760
      TabIndex        =   12
      Top             =   2160
      Width           =   975
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackColor       =   &H0000FFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "La informacion del mapa esta aquí."
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   210
      Left            =   8520
      TabIndex        =   11
      Top             =   1800
      Width           =   2670
      WordWrap        =   -1  'True
   End
   Begin VB.Image Image3 
      Height          =   255
      Left            =   9795
      Top             =   2385
      Width           =   255
   End
   Begin VB.Image Image2 
      Height          =   255
      Left            =   8565
      Top             =   2385
      Width           =   255
   End
   Begin VB.Image Image1 
      Height          =   420
      Left            =   11100
      Tag             =   "0"
      Top             =   0
      Width           =   465
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   8550
      TabIndex        =   7
      Top             =   8745
      Width           =   1500
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   9780
      TabIndex        =   6
      Top             =   8745
      UseMnemonic     =   0   'False
      Width           =   1500
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   9780
      TabIndex        =   5
      Top             =   8355
      Width           =   1500
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H0000FFFF&
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   225
      Left            =   8550
      TabIndex        =   4
      Top             =   8355
      Width           =   1500
   End
   Begin VB.Label lblMapInfo 
      Alignment       =   2  'Center
      BackColor       =   &H00000000&
      BackStyle       =   0  'Transparent
      Caption         =   "Mapa Desconocido"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000040C0&
      Height          =   555
      Index           =   0
      Left            =   8490
      TabIndex        =   2
      Top             =   1320
      Width           =   2715
   End
End
Attribute VB_Name = "frmMapaGrande"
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
'=== PREVIEW NPC: estado interno (auto-inyectado) ===
Private Const PREVIEW_INTERVAL_MS As Integer = 120   ' ~8 fps
Private Const DIR_TICKS           As Integer = 18               ' cada 6 frames, rota dirección
Private pvBody                    As Integer
Private pvHead                    As Integer
Private pvHeading                 As Integer                          ' 1..4
Private pvFrame                   As Integer                            ' 1..N
Private pvDirTick                 As Integer
Private pvBaseBody(1 To 4)        As Long
Private pvBaseHead(1 To 4)        As Long
Private pvNumFramesBody(1 To 4)   As Integer
Private pvNumFramesHead(1 To 4)   As Integer
Public bmoving                    As Boolean
Public dx                         As Integer
Public dy                         As Integer
Public Referencias                As Boolean
Private Const TILE_SIZE = 27
Private Const MAPAS_ANCHO = 19
Private Const MAPAS_ALTO = 22
Private Const MAP_ZOOM_MIN       As Long = 1
Private Const MAP_ZOOM_MAX       As Long = 4
Private Const MAP_DRAG_THRESHOLD As Long = 4    ' píxeles para distinguir click de arrastre
Private Const MAP_WHEEL_STEP     As Long = 120  ' una muesca de la rueda
Private Const BONUS_BORDER_WIDTH As Integer = 2

Private Type POINTAPI
    x As Long
    y As Long
End Type

Private Declare Function ScreenToClient Lib "user32" (ByVal hWnd As Long, lpPoint As POINTAPI) As Long
Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function DeleteDC Lib "gdi32" (ByVal hDC As Long) As Long
Private Declare Function SelectObject Lib "gdi32" (ByVal hDC As Long, ByVal hObject As Long) As Long
Private Declare Function SetStretchBltMode Lib "gdi32" (ByVal hDC As Long, ByVal nStretchMode As Long) As Long
Private Declare Function SetBrushOrgEx Lib "gdi32" (ByVal hDC As Long, ByVal nXOrg As Long, ByVal nYOrg As Long, lpPoint As POINTAPI) As Long
Private Declare Function StretchBlt Lib "gdi32" (ByVal hDestDC As Long, ByVal x As Long, ByVal y As Long, ByVal nWidth As Long, ByVal nHeight As Long, ByVal hSrcDC As Long, ByVal xSrc As Long, ByVal ySrc As Long, ByVal nSrcWidth As Long, ByVal nSrcHeight As Long, ByVal dwRop As Long) As Long

Private Const HALFTONE_MODE     As Long = 4  ' StretchBlt con suavizado
Private Const HIGH_RES_SCALE    As Long = 4  ' mapaN_x4.jpg es 4 veces mapaN.bmp
Private highResPicture          As StdPicture
Private highResWorld            As Long      ' mundo ya cargado (0 = ninguno)

Private mapZoom          As Long
Private mapOffsetX       As Long
Private mapOffsetY       As Long
Private wheelAccumulator As Long
Private isMapPressed     As Boolean
Private isMapDragging    As Boolean
Private dragStartX       As Long
Private dragStartY       As Long
Private dragOffsetX      As Long
Private dragOffsetY      As Long
Private selectedGridX    As Long
Private selectedGridY    As Long
Private playerMapX       As Single
Private playerMapY       As Single
Private clanCallGridX    As Long
Private clanCallGridY    As Long
Private clanCallMapX     As Single
Private clanCallMapY     As Single

Private Sub Form_Activate()
    If Not hasBeenCentered Then
        Call CenterFormOnGameplay(Me)
        hasBeenCentered = True
    End If
    Call CargarDatosMapa(ResourceMap)
    If ListView1.ListItems.count > 0 Then
        Call ListView1_ItemClick(ListView1.ListItems.Item(1))
    Else
        Call PreviewNPC_Clear
    End If
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    On Error GoTo Form_KeyDown_Err
    If KeyCode = 27 Then
        Me.visible = False
    End If
    Exit Sub
Form_KeyDown_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.Form_KeyDown", Erl)
    Resume Next
End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
    On Error GoTo Form_KeyUp_Err
    If Me.ActiveControl Is txtSearchMap Then Exit Sub
    If KeyCode = BindKeys(eOpenMap).KeyCode Then
        Me.visible = False
    End If
    Exit Sub
Form_KeyUp_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.Form_KeyUp", Erl)
    Resume Next
End Sub

Private Sub Form_Load()
    On Error Resume Next
    tmrPreview.Interval = PREVIEW_INTERVAL_MS
    tmrPreview.enabled = False
    On Error GoTo Form_Load_Err
    ListView1.BackColor = RGB(7, 7, 7)
    listdrop.BackColor = RGB(7, 7, 7)
    lblMapInfo(0).ForeColor = RGB(235, 164, 14)
    Call FormParser.Parse_Form(Me)
    Call Aplicar_Transparencia(Me.hWnd, 240)
    cmdSearch.Picture = LoadInterface("boton-buscar-default.bmp")
    Call AddMapWheelSubclass(Me.hWnd)
    Call AddMapWheelSubclass(picMap.hWnd)
    Call AddMapWheelSubclass(ListView1.hWnd)
    Call AddMapWheelSubclass(listdrop.hWnd)
    ' picMap.Picture = LoadInterface("mapa.bmp")
    Exit Sub
Form_Load_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.Form_Load", Erl)
    Resume Next
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    On Error GoTo Form_MouseMove_Err
    MoverForm Me.hWnd
    Image1 = Nothing
    If Image1.Tag = "1" Then
        Image1.Picture = Nothing
        Image1.Tag = "0"
    End If
    Exit Sub
Form_MouseMove_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.Form_MouseMove", Erl)
    Resume Next
End Sub

Sub DibujarHead(ByVal MyHead As Integer, ByVal yoff As Integer, Optional ByVal Heading As Byte = 3)
    On Error GoTo DibujarHead_Err
    Dim Grh As Grh
    Grh = HeadData(MyHead).Head(3)
    Dim x As Long
    Dim y As Long
    x = PlayerView.ScaleWidth / 2 - GrhData(Grh.GrhIndex).pixelWidth / 2
    y = PlayerView.ScaleHeight / 2 - GrhData(Grh.GrhIndex).pixelHeight + yoff / 2
    Call Grh_Render_To_Hdc(PlayerView, Grh.GrhIndex, x - 1, y, False)
    Exit Sub
DibujarHead_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.DibujarHead", Erl)
    Resume Next
End Sub

Private Sub Image1_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    Image1.Picture = LoadInterface("boton-cerrar-off.bmp")
    Image1.Tag = "1"
End Sub

Private Sub Image1_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Image1.Tag = "0" Then
        Image1.Picture = LoadInterface("boton-cerrar-over.bmp")
        Image1.Tag = "1"
    End If
End Sub

Private Sub ListView1_beforeEdit(ByVal Columna As Integer, Cancel As Boolean)
    On Error GoTo ListView1_beforeEdit_Err
    If Columna > 5 Then
        Cancel = True
    End If
    Exit Sub
ListView1_beforeEdit_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.ListView1_beforeEdit", Erl)
    Resume Next
End Sub

Private Sub Image1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    On Error GoTo Image1_MouseUp_Err
    Me.visible = False
    Exit Sub
Image1_MouseUp_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.Image1_MouseUp", Erl)
    Resume Next
End Sub

Private Sub Image2_Click()
    On Error GoTo Image2_Click_Err
    Call ToggleDungeonView
    Exit Sub
Image2_Click_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.Image2_Click", Erl)
    Resume Next
End Sub

Private Sub Image3_Click()
    On Error GoTo Image3_Click_Err
    If Dungeon Then Exit Sub
    If Referencias Then
        picMap.Picture = LoadInterface("mapa" & WorldActual & ".bmp")
        Image3.Picture = Nothing
        Referencias = False
    Else
        Referencias = True
        picMap.Picture = LoadInterface("mapa" & WorldActual & "_referencias.bmp")
        Image3.Picture = LoadInterface("check-amarillo.bmp")
    End If
    Call RefreshMapView
    Exit Sub
Image3_Click_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.Image3_Click", Erl)
    Resume Next
End Sub

Private Sub Label6_Click()
    On Error GoTo Label6_Click_Err
    Call Image2_Click
    Exit Sub
Label6_Click_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.Label6_Click", Erl)
    Resume Next
End Sub

Private Sub Label7_Click()
    On Error GoTo Label7_Click_Err
    Call Image3_Click
    Exit Sub
Label7_Click_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.Label7_Click", Erl)
    Resume Next
End Sub

Private Sub listdrop_Click()
    On Error GoTo listdrop_Click_Err
    picture1.BackColor = vbBlack
    picture1.Refresh
    If listdrop.ListItems.count <= 0 Then Exit Sub
    Call Grh_Render_To_Hdc(picture1, listdrop.SelectedItem.SubItems(1), 0, 0, False)
    
    lblPercentageDrop.visible = True
    lblPercentageDrop.Caption = listdrop.SelectedItem.Tag & "%"

    Exit Sub
listdrop_Click_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.listdrop_Click", Erl)
    Resume Next
End Sub

Private Sub ListView1_ItemClick(ByVal Item As MSComctlLib.ListItem)
    On Error GoTo ListView1_Click_Err
    
    ' --- Lista vacía o item inválido: limpiar preview y salir ---
    If ListView1.ListItems.count = 0 Then
        PreviewNPC_Clear
        Exit Sub
    End If
    If Item Is Nothing Then
        PreviewNPC_Clear
        Exit Sub
    End If

    If Item Is Nothing Then
        PreviewNPC_Clear
        Exit Sub
    End If
    If LenB(Item.SubItems(2)) = 0 Then
        PreviewNPC_Clear
        Exit Sub
    End If
    
    ' --- Caso: lista vacía, limpiar ---
    If ListView1.ListItems.count = 0 Then
        Label8.Caption = vbNullString
        Label2.Caption = vbNullString
        Label3.Caption = vbNullString
        Label4.Caption = vbNullString
        Label5.Caption = vbNullString
        Label9.Caption = vbNullString
        listdrop.ListItems.Clear
        picture1.Refresh
        PlayerView.Cls
        tmrPreview.enabled = False
        Exit Sub
    End If

    ' --- Validar item ---
    If Item Is Nothing Then Exit Sub
    If LenB(Item.SubItems(2)) = 0 Then Exit Sub

    Dim npcIdx As Long
    npcIdx = CLng(Item.SubItems(2))
    
    ' --- Limpiamos antes de mostrar el nuevo ---
    picture1.Refresh
    PlayerView.Cls
    listdrop.ListItems.Clear
    lblPercentageDrop.Caption = vbNullString
    
    ' --- Activar preview animado ---
    PreviewNPC_Setup_ByIndex npcIdx
    
    ' --- Datos en labels ---
    With NpcData(npcIdx)
        Label8.Caption = .Name
        ListView1.ToolTipText = .Name
        Label2.Caption = CStr(.Hp)
        Label3.Caption = CStr(.exp)
        Label4.Caption = CStr(.oro)
        Label5.Caption = CStr(.MinHit) & "/" & CStr(.MaxHit)
        Label9.Caption = "EXPERIENCIA DE CLAN: " & CStr(.ExpClan) & " puntos"
        
        ' Snapshot inicial (opcional, además de la animación)
        Call DibujarNPC(Me.PlayerView, .Head, .Body)
        
        ' --- Drops ---
        If .DropCount > 0 Or .NpcType = 0 And (.NroItems > 0 And .Comercia < 1) Then
            Dim i As Integer, objIdx As Long
            Dim subelemento As ListItem
        
            If .DropCount > 0 Then
                For i = 1 To .DropCount
                    objIdx = .DropObj(i)
                    If objIdx > 0 Then
                        Set subelemento = listdrop.ListItems.Add(, , ObjData(objIdx).Name)
                        subelemento.SubItems(1) = CStr(ObjData(objIdx).GrhIndex)
                        subelemento.Tag = GetNpcDropPercentageFromDenominator(.DropChance(i))
                    End If
                Next i
            End If
        
            ' --- Si tiene drop 100% (NroItems > 0 y NO es vendedor) ---
            If .NpcType = 0 And (.NroItems > 0 And .Comercia < 1) Then
                For i = 1 To .NroItems
                    objIdx = .Obj(i)
                    If objIdx > 0 Then
                        Set subelemento = listdrop.ListItems.Add(, , ObjData(objIdx).Name)
                        subelemento.SubItems(1) = CStr(ObjData(objIdx).GrhIndex)
                        subelemento.Tag = 100
                    End If
                Next i
            End If
            
            If listdrop.ListItems.count > 0 Then Call listdrop_Click
        End If
    End With
    Exit Sub
ListView1_Click_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.ListView1_Click", Erl)
    Resume Next
End Sub

Private Sub PreviewNPC_Clear()
    On Error Resume Next
    ' parar animación
    tmrPreview.enabled = False
    ' resetear estado interno
    pvBody = 0: pvHead = 0
    pvHeading = 0: pvFrame = 0: pvDirTick = 0
    ' limpiar UI
    PlayerView.Cls
    picture1.Refresh
    Label8.Caption = vbNullString
    Label2.Caption = vbNullString
    Label3.Caption = vbNullString
    Label4.Caption = vbNullString
    Label5.Caption = vbNullString
    Label9.Caption = vbNullString
    lblPercentageDrop.Caption = vbNullString
    listdrop.ListItems.Clear
End Sub

Private Sub ListView1_KeyDown(KeyCode As Integer, Shift As Integer)
    KeyCode = 0
End Sub

Private Sub ListView1_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub picMap_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    On Error GoTo picMap_MouseDown_Err
    If mapZoom > MAP_ZOOM_MIN And Button = vbLeftButton Then
        isMapPressed = True
        isMapDragging = False
        dragStartX = x
        dragStartY = y
        dragOffsetX = mapOffsetX
        dragOffsetY = mapOffsetY
        Exit Sub
    End If
    Call SelectMapAt(Button, x, y)
    Exit Sub
picMap_MouseDown_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.picMap_MouseDown", Erl)
End Sub

Private Sub SelectMapAt(ByVal Button As Integer, ByVal x As Single, ByVal y As Single)
    On Error GoTo SelectMapAt_Err
    lblAllies.visible = True
    Dim PosX As Integer
    Dim PosY As Integer
    Dim Mapa As Integer
    'lblAllies.top = Y * 18 / 32
    'lblAllies.left = X * 14 / 32
    If x >= llamadadeclan.Left And x <= llamadadeclan.Left + llamadadeclan.Width And y >= llamadadeclan.Top And y <= llamadadeclan.Top + llamadadeclan.Height Then
        AddtoRichTextBox frmMain.RecTxt, JsonLanguage.Item("MENSAJE_UBICACION_DE_COMPANERO") & LLamadaDeclanMapa & "-" & LLamadaDeclanX & "-" & LLamadaDeclanY & ").", 2, 51, _
                223, 1, 1
    End If
    ' Para obtener las coordenadas (x, y) del "slot" divido la posición del cursor
    ' por el tamaño de los tiles y me quedo solo con la parte entera
    PosX = Int((mapOffsetX + x) / (TILE_SIZE * mapZoom)) ' PosX = Valor entero entre 0 y (MAPAS_ANCHO - 1)
    PosY = Int((mapOffsetY + y) / (TILE_SIZE * mapZoom)) ' PosY = Valor entero entre 0 y (MAPAS_ALTO - 1)
    ' Uso estas coordenadas para calcular el índice del mapa
    Mapa = PosX + PosY * MAPAS_ANCHO + 1 ' +1 porque los mapas empiezan en 1
    If Mundo(WorldActual).MapIndice(Mapa) = 0 Then Exit Sub
    Call CargarDatosMapa(Mundo(WorldActual).MapIndice(Mapa))
    lblMapInfo(0) = WorldMapPreviewName & "(" & Mundo(WorldActual).MapIndice(Mapa) & ")"
    If Button = vbRightButton Then
        Call ParseUserCommand("/TELEP YO " & Mundo(WorldActual).MapIndice(Mapa) & " " & 50 & " " & 50)
    End If
    Label2.Caption = ""
    Label3.Caption = ""
    Label4.Caption = ""
    Label5.Caption = ""
    Label9.Caption = ""
    Me.PlayerView.Cls 'Limpia el PictureBox que muestra al npc
    listdrop.ListItems.Clear
    ListView1.SetFocus
    'listdrop.SetFocus
    If ListView1.ListItems.count > 0 Then
        Call ListView1_ItemClick(ListView1.ListItems.Item(1))
    Else
        Call PreviewNPC_Clear
    End If
    Call listdrop_Click
    selectedGridX = PosX
    selectedGridY = PosY
    Call PositionMapMarkers
    Exit Sub
SelectMapAt_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.SelectMapAt", Erl)
    Resume Next
End Sub

Private Sub picMap_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    On Error GoTo picMap_MouseMove_Err
    If mapZoom <= MAP_ZOOM_MIN Then
        Call MoverForm(Me.hWnd)
        Exit Sub
    End If
    If Not isMapPressed Then Exit Sub
    If (Button And vbLeftButton) = 0 Then
        isMapPressed = False
        isMapDragging = False
        Exit Sub
    End If
    If Not isMapDragging Then
        If Abs(x - dragStartX) < MAP_DRAG_THRESHOLD And Abs(y - dragStartY) < MAP_DRAG_THRESHOLD Then Exit Sub
        isMapDragging = True
    End If
    Dim previousOffsetX As Long
    Dim previousOffsetY As Long
    previousOffsetX = mapOffsetX
    previousOffsetY = mapOffsetY
    mapOffsetX = dragOffsetX - (x - dragStartX)
    mapOffsetY = dragOffsetY - (y - dragStartY)
    Call ClampMapOffset
    If mapOffsetX <> previousOffsetX Or mapOffsetY <> previousOffsetY Then Call RefreshMapView
    Exit Sub
picMap_MouseMove_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.picMap_MouseMove", Erl)
End Sub

Private Sub picMap_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    On Error GoTo picMap_MouseUp_Err
    Dim wasClick As Boolean
    If Button <> vbLeftButton Or Not isMapPressed Then Exit Sub
    wasClick = Not isMapDragging
    isMapPressed = False
    isMapDragging = False
    If wasClick Then Call SelectMapAt(Button, x, y)
    Exit Sub
picMap_MouseUp_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.picMap_MouseUp", Erl)
End Sub

' Devuelve True si el cursor está sobre el mapa y la rueda ya fue procesada
Public Function HandleMapWheel(ByVal wParam As Long, ByVal lParam As Long) As Boolean
    On Error GoTo HandleMapWheel_Err
    Dim cursorPoint As POINTAPI
    Dim wheelSteps  As Long
    cursorPoint.x = lParam And &HFFFF&
    If cursorPoint.x >= &H8000& Then cursorPoint.x = cursorPoint.x - &H10000
    cursorPoint.y = (lParam And &HFFFF0000) \ &H10000
    Call ScreenToClient(picMap.hWnd, cursorPoint)
    If cursorPoint.x < 0 Or cursorPoint.x >= picMap.ScaleWidth Then Exit Function
    If cursorPoint.y < 0 Or cursorPoint.y >= picMap.ScaleHeight Then Exit Function
    HandleMapWheel = True
    If isMapPressed Then Exit Function
    wheelAccumulator = wheelAccumulator + (wParam And &HFFFF0000) \ &H10000
    wheelSteps = wheelAccumulator \ MAP_WHEEL_STEP
    If wheelSteps = 0 Then Exit Function
    wheelAccumulator = wheelAccumulator - wheelSteps * MAP_WHEEL_STEP
    Call SetMapZoom(mapZoom + wheelSteps, cursorPoint.x, cursorPoint.y)
    Exit Function
HandleMapWheel_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.HandleMapWheel", Erl)
End Function

' Cambia el zoom dejando fijo el punto que está bajo el cursor
Private Sub SetMapZoom(ByVal newZoom As Long, ByVal anchorX As Long, ByVal anchorY As Long)
    On Error GoTo SetMapZoom_Err
    If newZoom < MAP_ZOOM_MIN Then newZoom = MAP_ZOOM_MIN
    If newZoom > MAP_ZOOM_MAX Then newZoom = MAP_ZOOM_MAX
    If newZoom = mapZoom Then Exit Sub
    mapOffsetX = (mapOffsetX + anchorX) * newZoom / mapZoom - anchorX
    mapOffsetY = (mapOffsetY + anchorY) * newZoom / mapZoom - anchorY
    mapZoom = newZoom
    Call RefreshMapView
    Exit Sub
SetMapZoom_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.SetMapZoom", Erl)
End Sub

' Centra la vista en un punto del mapa expresado sin zoom
Private Sub CenterMapView(ByVal mapX As Single, ByVal mapY As Single)
    On Error GoTo CenterMapView_Err
    If mapZoom < MAP_ZOOM_MIN Then mapZoom = MAP_ZOOM_MIN
    mapOffsetX = mapX * mapZoom - picMap.ScaleWidth / 2
    mapOffsetY = mapY * mapZoom - picMap.ScaleHeight / 2
    Call RefreshMapView
    Exit Sub
CenterMapView_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.CenterMapView", Erl)
End Sub

Private Sub ClampMapOffset()
    On Error GoTo ClampMapOffset_Err
    Dim maxOffsetX As Long
    Dim maxOffsetY As Long
    If mapZoom < MAP_ZOOM_MIN Then mapZoom = MAP_ZOOM_MIN
    maxOffsetX = picMap.ScaleWidth * (mapZoom - 1)
    maxOffsetY = picMap.ScaleHeight * (mapZoom - 1)
    If mapOffsetX > maxOffsetX Then mapOffsetX = maxOffsetX
    If mapOffsetY > maxOffsetY Then mapOffsetY = maxOffsetY
    If mapOffsetX < 0 Then mapOffsetX = 0
    If mapOffsetY < 0 Then mapOffsetY = 0
    Exit Sub
ClampMapOffset_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.ClampMapOffset", Erl)
End Sub

' Dibuja solo la parte visible; picMap.Picture conserva siempre la imagen original
Private Sub RefreshMapView()
    On Error GoTo RefreshMapView_Err
    Dim sourceX      As Long
    Dim sourceY      As Long
    Dim sourceWidth  As Long
    Dim sourceHeight As Long
    Dim remainderX   As Long
    Dim remainderY   As Long
    Call ClampMapOffset
    If mapZoom = MAP_ZOOM_MIN Then
        picMap.Cls
    ElseIf Not DrawHighResMap() Then
        sourceX = mapOffsetX \ mapZoom
        sourceY = mapOffsetY \ mapZoom
        remainderX = mapOffsetX Mod mapZoom
        remainderY = mapOffsetY Mod mapZoom
        sourceWidth = (picMap.ScaleWidth + remainderX + mapZoom - 1) \ mapZoom
        sourceHeight = (picMap.ScaleHeight + remainderY + mapZoom - 1) \ mapZoom
        Call picMap.PaintPicture(picMap.Picture, -remainderX, -remainderY, sourceWidth * mapZoom, sourceHeight * mapZoom, sourceX, sourceY, sourceWidth, sourceHeight, vbSrcCopy)
    End If
    Call DrawBonusMaps
    Call PositionMapMarkers
    Call picMap.Refresh
    Exit Sub
RefreshMapView_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.RefreshMapView", Erl)
End Sub

Public Sub RedrawMapView()
    Call RefreshMapView
End Sub

Private Sub DrawBonusMaps()
    On Error GoTo DrawBonusMaps_Err
    Dim gridIndex         As Long
    Dim squareLeft        As Long
    Dim squareTop         As Long
    Dim zoomedTileSize    As Long
    Dim borderColor       As Long
    Dim previousDrawWidth As Integer
    If WorldActual < 1 Or Not HasBonusMaps() Then Exit Sub
    zoomedTileSize = TILE_SIZE * mapZoom
    With FontTypes(FontTypeNames.FONTTYPE_BONUS_ZONE)
        borderColor = RGB(.red, .green, .blue)
    End With
    previousDrawWidth = picMap.DrawWidth
    picMap.DrawWidth = BONUS_BORDER_WIDTH
    For gridIndex = 1 To Mundo(WorldActual).Ancho * Mundo(WorldActual).Alto
        If IsBonusMap(Mundo(WorldActual).MapIndice(gridIndex)) Then
            squareLeft = ((gridIndex - 1) Mod MAPAS_ANCHO) * zoomedTileSize - mapOffsetX
            squareTop = ((gridIndex - 1) \ MAPAS_ANCHO) * zoomedTileSize - mapOffsetY
            picMap.Line (squareLeft + 1, squareTop + 1)-(squareLeft + zoomedTileSize - 2, squareTop + zoomedTileSize - 2), borderColor, B
        End If
    Next gridIndex
    picMap.DrawWidth = previousDrawWidth
    Exit Sub
DrawBonusMaps_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.DrawBonusMaps", Erl)
End Sub

' Devuelve False si no hay imagen grande disponible para la vista actual
Private Function DrawHighResMap() As Boolean
    On Error GoTo DrawHighResMap_Err
    Dim sourceDC       As Long
    Dim previousBitmap As Long
    Dim brushOrigin    As POINTAPI
    If Referencias Then Exit Function
    If highResWorld <> WorldActual Then
        Set highResPicture = Nothing
        highResWorld = WorldActual ' también si falla, para no reintentar en cada redibujado
        Set highResPicture = LoadInterface("mapa" & WorldActual & "_x4.jpg", False)
    End If
    If highResPicture Is Nothing Then Exit Function
    sourceDC = CreateCompatibleDC(picMap.hDC)
    If sourceDC = 0 Then Exit Function
    previousBitmap = SelectObject(sourceDC, highResPicture.handle)
    If previousBitmap <> 0 Then
        Call SetStretchBltMode(picMap.hDC, HALFTONE_MODE)
        Call SetBrushOrgEx(picMap.hDC, 0, 0, brushOrigin)
        DrawHighResMap = (StretchBlt(picMap.hDC, 0, 0, picMap.ScaleWidth, picMap.ScaleHeight, sourceDC, mapOffsetX * HIGH_RES_SCALE \ mapZoom, mapOffsetY * HIGH_RES_SCALE \ mapZoom, picMap.ScaleWidth * HIGH_RES_SCALE \ mapZoom, picMap.ScaleHeight * HIGH_RES_SCALE \ mapZoom, vbSrcCopy) <> 0)
        Call SelectObject(sourceDC, previousBitmap)
    End If
    Call DeleteDC(sourceDC)
    Exit Function
DrawHighResMap_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.DrawHighResMap", Erl)
    If previousBitmap <> 0 Then Call SelectObject(sourceDC, previousBitmap)
    If sourceDC <> 0 Then Call DeleteDC(sourceDC)
    DrawHighResMap = False
End Function

Private Sub ClearReferences()
    On Error GoTo ClearReferences_Err
    Referencias = False
    Image3.Picture = Nothing
    Exit Sub
ClearReferences_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.ClearReferences", Erl)
End Sub

Private Sub PositionPlayerMarker()
    On Error GoTo PositionPlayerMarker_Err
    If mapZoom < MAP_ZOOM_MIN Then mapZoom = MAP_ZOOM_MIN
    Shape1.Left = playerMapX * mapZoom - mapOffsetX - Shape1.Width \ 2
    Shape1.Top = playerMapY * mapZoom - mapOffsetY - Shape1.Height \ 2
    Exit Sub
PositionPlayerMarker_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.PositionPlayerMarker", Erl)
End Sub

Private Sub PositionMapMarkers()
    On Error GoTo PositionMapMarkers_Err
    Dim zoomedTileSize As Long
    Call PositionPlayerMarker
    zoomedTileSize = TILE_SIZE * mapZoom
    Call lblAllies.Move(selectedGridX * zoomedTileSize - mapOffsetX, selectedGridY * zoomedTileSize - mapOffsetY, zoomedTileSize, zoomedTileSize)
    Call Shape2.Move(clanCallGridX * zoomedTileSize - mapOffsetX, clanCallGridY * zoomedTileSize - mapOffsetY, zoomedTileSize, zoomedTileSize)
    Call llamadadeclan.Move(clanCallMapX * mapZoom - mapOffsetX, clanCallMapY * mapZoom - mapOffsetY)
    Exit Sub
PositionMapMarkers_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.PositionMapMarkers", Erl)
End Sub

Private Sub ActualizarPosicion(ByVal map As Integer)
    Dim x As Long, y As Long
    x = (map - 1) Mod MAPAS_ANCHO
    y = Int((map - 1) / MAPAS_ANCHO)
    playerMapX = x * TILE_SIZE + (UserPos.x * TILE_SIZE / 100)
    playerMapY = y * TILE_SIZE + (UserPos.y * TILE_SIZE / 100)
    Call PositionPlayerMarker
    Shape1.visible = True
End Sub

Public Sub ActualizarPosicionMapa()
    Dim Index As Integer
    For Index = 1 To Mundo(WorldActual).Ancho * Mundo(WorldActual).Alto
        If Mundo(WorldActual).MapIndice(Index) = UserMap Then
            Call ActualizarPosicion(Index)
            Exit Sub
        End If
    Next
    Shape1.visible = False
End Sub

Public Sub CalcularPosicionMAPA()
    On Error GoTo CalcularPosicionMAPA_Err
    Call CargarDatosMapa(UserMap)
    frmMapaGrande.lblMapInfo(0) = WorldMapPreviewName & "(" & UserMap & ")"
    If NameMaps(ResourceMap).desc <> "" Then
        frmMapaGrande.Label1.Caption = NameMaps(ResourceMap).desc
    Else
        frmMapaGrande.Label1.Caption = "Sin información relevante."
    End If
    Dim i        As Integer
    Dim J        As Byte
    Dim Encontre As Boolean
    For J = 1 To TotalWorlds
        For i = 1 To Mundo(J).Ancho * Mundo(J).Alto
            If Mundo(J).MapIndice(i) = UserMap Then
                idmap = i
                Encontre = True
                Call ClearReferences
                frmMapaGrande.picMap.Picture = LoadInterface("mapa" & J & ".bmp")
                WorldActual = J
                If J = 1 Then
                    frmMapaGrande.Image2.Picture = Nothing
                Else
                    frmMapaGrande.Image2.Picture = LoadInterface("check-amarillo.bmp")
                End If
                Call ActualizarPosicion(idmap)
                selectedGridX = (idmap - 1) Mod MAPAS_ANCHO
                selectedGridY = (idmap - 1) \ MAPAS_ANCHO
                lblAllies.visible = True
                Call CenterMapView(playerMapX, playerMapY)
                Exit For
            End If
        Next i
        If Encontre Then
            Exit For
        End If
    Next J
    If Encontre = False Then
        If Not frmMapaGrande.visible Then
            WorldActual = 1
            Call ClearReferences
            frmMapaGrande.picMap.Picture = LoadInterface("mapa1.bmp")
            frmMapaGrande.Image2.Picture = Nothing
            Call RefreshMapView
        End If
    End If
    Exit Sub
CalcularPosicionMAPA_Err:
    Call RegistrarError(Err.Number, Err.Description, "ModUtils.CalcularPosicionMAPA", Erl)
    Resume Next
End Sub

Public Sub ShowClanCall(ByVal map As Integer, ByVal PosX As Integer, ByVal PosY As Integer)
    Dim idmap As Integer
    LLamadaDeclanMapa = map
    idmap = ObtenerIdMapaDeLlamadaDeClan(map)
    Dim x As Long
    Dim y As Long
    x = (idmap - 1) Mod 19
    y = Int((idmap - 1) / 19)
    clanCallGridX = x
    clanCallGridY = y
    clanCallMapX = x * TILE_SIZE + (PosX / 4.5)
    clanCallMapY = y * TILE_SIZE + (PosY / 4.5)
    Call PositionMapMarkers
    llamadadeclan.visible = True
    frmMain.LlamaDeclan.enabled = True
    Shape2.visible = True
End Sub

Private Sub PreviewNPC_Setup_ByIndex(ByVal npcIdx As Long)
    On Error GoTo EH
    pvBody = NpcData(npcIdx).Body
    pvHead = NpcData(npcIdx).Head
    Call PreviewNPC_Setup_Grhs(pvBody, pvHead)
    pvHeading = 3
    pvFrame = 1
    pvDirTick = 0
    tmrPreview.enabled = True
    Call PreviewNPC_RenderFrame(True)
    Exit Sub
EH:
    tmrPreview.enabled = False
End Sub

Private Sub PreviewNPC_Setup_Grhs(ByVal bodyId As Integer, ByVal headId As Integer)
    Dim h As Integer
    For h = 1 To 4
        pvBaseBody(h) = 0
        pvBaseHead(h) = 0
        pvNumFramesBody(h) = 1
        pvNumFramesHead(h) = 1
    Next h
    If bodyId <> 0 Then
        For h = 1 To 4
            pvBaseBody(h) = BodyData(bodyId).Walk(h).GrhIndex
            If pvBaseBody(h) <> 0 Then
                pvNumFramesBody(h) = IIf(GrhData(pvBaseBody(h)).NumFrames > 0, GrhData(pvBaseBody(h)).NumFrames, 1)
            End If
        Next h
    End If
    If headId <> 0 Then
        For h = 1 To 4
            pvBaseHead(h) = HeadData(headId).Head(h).GrhIndex
            If pvBaseHead(h) <> 0 Then
                pvNumFramesHead(h) = IIf(GrhData(pvBaseHead(h)).NumFrames > 0, GrhData(pvBaseHead(h)).NumFrames, 1)
            End If
        Next h
    End If
End Sub

Private Sub tmrPreview_Timer()
    On Error GoTo EH
    If ListView1.ListItems.count = 0 Then
        PreviewNPC_Clear
        Exit Sub
    End If
    If pvBody = 0 And pvHead = 0 Then Exit Sub
    If pvHeading < 1 Or pvHeading > 4 Then pvHeading = 1
    ' Avanzar frame
    pvFrame = pvFrame + 1
    Dim maxFrames As Integer
    maxFrames = pvNumFramesBody(pvHeading)
    If pvNumFramesHead(pvHeading) > maxFrames Then maxFrames = pvNumFramesHead(pvHeading)
    If maxFrames <= 0 Then maxFrames = 1
    If pvFrame > maxFrames Then pvFrame = 1
    ' Cada DIR_TICKS, rotar dirección (N?E?S?O?N)
    pvDirTick = pvDirTick + 1
    If pvDirTick >= DIR_TICKS Then
        pvDirTick = 0
        pvHeading = pvHeading + 1
        If pvHeading > 4 Then pvHeading = 1
        ' Reiniciar frame al cambiar de dirección (opcional)
        pvFrame = 1
    End If
    Call PreviewNPC_RenderFrame(False)
    Exit Sub
EH:
    ' En errores, no frenamos por ahora
End Sub

Private Sub PreviewNPC_RenderFrame(ByVal forceClear As Boolean)
    On Error GoTo EH
    Dim pic As PictureBox
    Set pic = Me.PlayerView
    ' Limpiar fondo
    If forceClear Then
        pic.Refresh
    End If
    Dim bodyFrameGrh As Long, headFrameGrh As Long
    Dim bBase        As Long, hBase As Long
    Dim bNF          As Integer, hNF As Integer
    Dim frameB       As Integer, frameH As Integer
    Dim x            As Integer, y As Integer
    bBase = pvBaseBody(pvHeading)
    hBase = pvBaseHead(pvHeading)
    bNF = pvNumFramesBody(pvHeading)
    hNF = pvNumFramesHead(pvHeading)
    ' Seleccionar frame válido (1..NumFrames)
    frameB = IIf(bNF > 0, ((pvFrame - 1) Mod bNF) + 1, 1)
    frameH = IIf(hNF > 0, ((pvFrame - 1) Mod hNF) + 1, 1)
    ' Expandir a grh de frame concreto
    If bBase <> 0 Then
        If GrhData(bBase).NumFrames > 0 Then
            bodyFrameGrh = GrhData(bBase).Frames(frameB)
        Else
            bodyFrameGrh = bBase
        End If
    End If
    If hBase <> 0 Then
        If GrhData(hBase).NumFrames > 0 Then
            headFrameGrh = GrhData(hBase).Frames(frameH)
        Else
            headFrameGrh = hBase
        End If
    End If
    ' Centrar cuerpo
    If bodyFrameGrh <> 0 Then
        x = (pic.ScaleWidth - GrhData(bodyFrameGrh).pixelWidth) \ 2
        y = (pic.ScaleHeight - GrhData(bodyFrameGrh).pixelHeight) \ 2
        ' Dibujo cuerpo (limpia el backbuffer del PictureBox)
        Call Grh_Render_To_Hdc(pic, bodyFrameGrh, x, y, False, RGB(30, 30, 30))
        ' Superponer cabeza con mismo criterio que DibujarNPC
        If headFrameGrh <> 0 And pvBody <> 0 Then
            Dim hx As Integer, hy As Integer
            hx = (pic.ScaleWidth - GrhData(headFrameGrh).pixelWidth) \ 2 + 1
            hy = y + GrhData(bodyFrameGrh).pixelHeight - GrhData(headFrameGrh).pixelHeight + BodyData(pvBody).HeadOffset.y
            Call Grh_Render_To_HdcSinBorrar(pic, headFrameGrh, hx, hy, False)
        End If
    ElseIf headFrameGrh <> 0 Then
        ' Si no hay cuerpo, mostramos solo la cabeza centrada
        x = (pic.ScaleWidth - GrhData(headFrameGrh).pixelWidth) \ 2
        y = (pic.ScaleHeight - GrhData(headFrameGrh).pixelHeight) \ 2
        Call Grh_Render_To_Hdc(pic, headFrameGrh, x, y, False, RGB(30, 30, 30))
    Else
        ' Nada que dibujar
        pic.Refresh
    End If
    Exit Sub
EH:
    ' Evitar romper preview ante algún grh inválido
End Sub

Private Sub Form_Unload(Cancel As Integer)
    hasBeenCentered = False
    tmrPreview.enabled = False
    Call RemoveMapWheelSubclass(Me.hWnd)
    Call RemoveMapWheelSubclass(picMap.hWnd)
    Call RemoveMapWheelSubclass(ListView1.hWnd)
    Call RemoveMapWheelSubclass(listdrop.hWnd)
    Set highResPicture = Nothing
    highResWorld = 0
End Sub

Private Sub cmdSearch_Click()

On Error GoTo cmdSearch_Click_Err
    Dim numMap As Integer
    Dim world As Byte
    Dim gridID As Long
    numMap = val(txtSearchMap.Text)
    If numMap <= 0 Then
        txtSearchMap = ""
        Exit Sub
    End If

    If SearchMap(numMap, world, gridID) Then
        
        'Si el mapa buscado pertenece a un world distinto, cambiar world
        If world <> WorldActual Then
            Call frmMapaGrande.ToggleDungeonView
        Else
            Call ClearReferences
            frmMapaGrande.picMap.Picture = LoadInterface("mapa" & world & ".bmp")
        End If

        ' Calcular coordenadas dentro del mundo
        selectedGridX = (gridID - 1) Mod MAPAS_ANCHO
        selectedGridY = (gridID - 1) \ MAPAS_ANCHO

        ' Mover cuadrado y centrar la vista
        lblAllies.visible = True
        Call CenterMapView((selectedGridX + 0.5) * TILE_SIZE, (selectedGridY + 0.5) * TILE_SIZE)

        ' Cargar datos del mapa buscado (WorldMapPreviewName se actualiza acá)
        Call CargarDatosMapa(numMap)
        ' Mostrar info
        frmMapaGrande.lblMapInfo(0).Caption = WorldMapPreviewName & " (" & numMap & ")"
        
        txtSearchMap = ""
        Call PreviewNPC_Clear
    End If
    Exit Sub
cmdSearch_Click_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.cmdSearch_Click", Erl)
    Resume Next
End Sub
Public Function SearchMap(ByVal numMapa As Integer, _
                           ByRef worldOut As Byte, _
                           ByRef gridIDOut As Long) As Boolean
On Error GoTo SearchMap_Err
    Dim J As Byte
    Dim i As Long

    For J = 1 To TotalWorlds
        For i = 1 To Mundo(J).Ancho * Mundo(J).Alto
            If Mundo(J).MapIndice(i) = numMapa Then
                worldOut = J
                gridIDOut = i
                SearchMap = True
                Exit Function
            End If
        Next i
    Next J

    SearchMap = False
    Exit Function
SearchMap_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.SearchMap", Erl)
    Resume Next
End Function

Public Sub ToggleDungeonView()
On Error GoTo ToggleDungeonView_Err
    If WorldActual = 1 And Referencias = False Then
        WorldActual = 2
        Image2.Picture = LoadInterface("check-amarillo.bmp")
        picMap.Picture = LoadInterface("mapa" & WorldActual & ".bmp")
    ElseIf WorldActual = 2 And Referencias = False Then
        WorldActual = 1
        Image2.Picture = Nothing
        picMap.Picture = LoadInterface("mapa" & WorldActual & ".bmp")
    ElseIf WorldActual = 1 And Referencias = True Then
        WorldActual = 2
        Image2.Picture = LoadInterface("check-amarillo.bmp")
        picMap.Picture = LoadInterface("mapa" & WorldActual & "_referencias.bmp")
    ElseIf WorldActual = 2 And Referencias = True Then
        WorldActual = 1
        Image2.Picture = Nothing
        picMap.Picture = LoadInterface("mapa" & WorldActual & "_referencias.bmp")
    End If
    Call ActualizarPosicionMapa
    Call RefreshMapView
    Exit Sub
ToggleDungeonView_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.ToggleDungeonView", Erl)
    Resume Next
End Sub

Private Sub txtSearchMap_KeyPress(KeyAscii As Integer)
    On Error GoTo txtSearchMap_KeyPress_Err
    ' Permitir solo números y backspace
    If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> vbKeyBack Then
        KeyAscii = 0
    End If
    Exit Sub
txtSearchMap_KeyPress_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.txtSearchMap_KeyPress", Erl)
    Resume Next
End Sub


Private Function GetNpcDropPercentageFromDenominator(ByVal Denominator As Integer) As Double
On Error GoTo GetNpcDropPercentageFromDenominator_Err
    If Denominator <= 0 Then
        GetNpcDropPercentageFromDenominator = 0
        Exit Function
    End If
    
    GetNpcDropPercentageFromDenominator = Round(100# / Denominator, 2)
    Exit Function
GetNpcDropPercentageFromDenominator_Err:
    Call RegistrarError(Err.Number, Err.Description, "frmMapaGrande.GetNpcDropPercentageFromDenominator", Erl)
    Resume Next
End Function
