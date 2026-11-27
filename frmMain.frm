VERSION 5.00
Begin VB.Form frmMain 
   Caption         =   "VB6 Code Colors Palette"
   ClientHeight    =   7260
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9600
   Icon            =   "frmMain.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   7260
   ScaleWidth      =   9600
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSave 
      Caption         =   "Save"
      Height          =   375
      Left            =   8400
      TabIndex        =   9
      Top             =   6780
      Width           =   1095
   End
   Begin VB.CommandButton cmdReset 
      Caption         =   "Reset to defaults"
      Height          =   375
      Left            =   6840
      TabIndex        =   8
      Top             =   6780
      Width           =   1455
   End
   Begin VB.TextBox txtHex 
      Height          =   285
      Index           =   0
      Left            =   5150
      MaxLength       =   7
      TabIndex        =   6
      Top             =   1250
      Width           =   1000
   End
   Begin VB.TextBox txtB 
      Height          =   285
      Index           =   0
      Left            =   4350
      MaxLength       =   3
      TabIndex        =   7
      Top             =   1250
      Width           =   700
   End
   Begin VB.TextBox txtG 
      Height          =   285
      Index           =   0
      Left            =   3550
      MaxLength       =   3
      TabIndex        =   14
      Top             =   1250
      Width           =   700
   End
   Begin VB.TextBox txtR 
      Height          =   285
      Index           =   0
      Left            =   2750
      MaxLength       =   3
      TabIndex        =   13
      Top             =   1250
      Width           =   700
   End
   Begin VB.PictureBox picSwatch 
      Height          =   285
      Index           =   0
      Left            =   2100
      ScaleHeight     =   225
      ScaleWidth      =   465
      TabIndex        =   12
      TabStop         =   0   'False
      ToolTipText     =   "Double-click to choose a colour"
      Top             =   1250
      Width           =   525
   End
   Begin VB.CommandButton cmdLoad 
      Caption         =   "Load"
      Height          =   315
      Left            =   8400
      TabIndex        =   4
      Top             =   100
      Width           =   1095
   End
   Begin VB.CommandButton cmdBrowse 
      Caption         =   "Browse..."
      Height          =   315
      Left            =   7200
      TabIndex        =   3
      Top             =   100
      Width           =   1095
   End
   Begin VB.TextBox txtPath 
      Height          =   315
      Left            =   1200
      TabIndex        =   2
      Top             =   100
      Width           =   5895
   End
   Begin VB.Label lblStatus 
      Height          =   375
      Left            =   120
      TabIndex        =   0
      Top             =   6840
      Width           =   6615
   End
   Begin VB.Label lblErr 
      ForeColor       =   &H000000FF&
      Height          =   255
      Index           =   0
      Left            =   6300
      TabIndex        =   5
      Top             =   1290
      Width           =   3200
   End
   Begin VB.Label lblName 
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   11
      Top             =   1290
      Width           =   1900
   End
   Begin VB.Label lblHelp 
      Caption         =   "Help"
      Height          =   615
      Left            =   120
      TabIndex        =   10
      Top             =   520
      Width           =   9375
   End
   Begin VB.Label lblPath 
      Caption         =   "Palette file:"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   150
      Width           =   1000
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const ROWS As Long = 16

Private mRgb(0 To 15) As Long       ' -1 when the row has an invalid value
Private mFieldErr(0 To 15) As String
Private mSyncing As Boolean
Private mLoading As Boolean

Private Sub Form_Load()
    Dim i As Long, found As String
    Dim palette(0 To 15) As Long

    lblHelp.Caption = "Edit the 16 palette entries (double-click a swatch for the colour dialog). " & _
        "The VB6 colour dropdown keeps its original names, but its swatches and your selections " & _
        "use these colours. Restart VB6 after saving."

    mLoading = True
    For i = 0 To ROWS - 1
        If i > 0 Then
            Load lblName(i)
            Load picSwatch(i)
            Load txtR(i)
            Load txtG(i)
            Load txtB(i)
            Load txtHex(i)
            Load lblErr(i)
        End If
        PlaceRow i
        lblName(i).FontName = "Consolas"
        lblName(i).Caption = Right$(" " & (i + 1), 2) & "  " & PaletteName(i)
        txtR(i).text = "0"
        txtG(i).text = "0"
        txtB(i).text = "0"
        txtHex(i).text = "000000"
        mRgb(i) = 0
        lblName(i).Visible = True
        picSwatch(i).Visible = True
        txtR(i).Visible = True
        txtG(i).Visible = True
        txtB(i).Visible = True
        txtHex(i).Visible = True
        lblErr(i).Visible = True
    Next i
    mLoading = False

    found = FindNear(App.path)
    If Len(found) > 0 Then
        txtPath.text = found
        LoadFile found
    Else
        ApplyDefaults
        SetStatus "No VBColors.txt found near the app. Browse to one, or type a path and Save to create it.", False
    End If
End Sub

Private Sub PlaceRow(ByVal i As Long)
    Dim t As Long
    t = 1250 + i * 330
    lblName(i).Top = t + 40
    picSwatch(i).Top = t
    txtR(i).Top = t
    txtG(i).Top = t
    txtB(i).Top = t
    txtHex(i).Top = t
    lblErr(i).Top = t + 40
End Sub

Private Sub SetStatus(ByVal msg As String, ByVal good As Boolean)
    lblStatus.Caption = msg
    If good Then
        lblStatus.ForeColor = RGB(0, 128, 0)
    Else
        lblStatus.ForeColor = RGB(255, 0, 0)
    End If
End Sub

Private Sub ApplyDefaults()
    Dim colors(0 To 15) As Long, i As Long
    For i = 0 To 15
        colors(i) = DefaultColor(i)
    Next i
    ApplyColors colors
End Sub

Private Sub ApplyColors(colors() As Long)
    Dim i As Long
    mLoading = True
    For i = 0 To 15
        SetRowRgb i, colors(i)
    Next i
    mLoading = False
    Revalidate
End Sub

Private Sub SetRowRgb(ByVal i As Long, ByVal rgbVal As Long)
    mSyncing = True
    txtR(i).text = CStr(RedOf(rgbVal))
    txtG(i).text = CStr(GreenOf(rgbVal))
    txtB(i).text = CStr(BlueOf(rgbVal))
    txtHex(i).text = Hex2(RedOf(rgbVal)) & Hex2(GreenOf(rgbVal)) & Hex2(BlueOf(rgbVal))
    mSyncing = False
    FromChannels i
End Sub

Private Sub LoadFile(ByVal path As String)
    Dim colors(0 To 15) As Long, errMsg As String, text As String
    On Error GoTo Fail

    If FileSize(path) > MAX_BYTES Then
        ApplyDefaults
        SetStatus "File is larger than " & MAX_BYTES & " bytes; VB6 would ignore it. Showing defaults.", False
        Exit Sub
    End If
    text = ReadTextFile(path)
    If TryParse(text, colors, errMsg) Then
        ApplyColors colors
        SetStatus "Loaded " & path, True
    Else
        ApplyDefaults
        SetStatus errMsg & " VB6 would ignore this file. Showing defaults.", False
    End If
    Exit Sub
Fail:
    SetStatus "Could not read file: " & Err.Description, False
End Sub

' ---- Row editing -------------------------------------------------------

Private Function IsChannel(ByVal s As String, v As Long) As Boolean
    s = Trim$(s)
    If Len(s) = 0 Or Len(s) > 3 Then Exit Function
    If s Like "*[!0-9]*" Then Exit Function
    v = CLng(s)
    IsChannel = (v >= 0 And v <= 255)
End Function

Private Sub FromChannels(ByVal i As Long)
    Dim r As Long, g As Long, b As Long
    If mSyncing Then Exit Sub
    If IsChannel(txtR(i).text, r) And IsChannel(txtG(i).text, g) And IsChannel(txtB(i).text, b) Then
        mSyncing = True
        txtHex(i).text = Hex2(r) & Hex2(g) & Hex2(b)
        mSyncing = False
        ApplyRow i, MakeRgb(r, g, b), ""
    Else
        ApplyRow i, -1, "R, G, B must each be 0-255"
    End If
End Sub

Private Sub FromHex(ByVal i As Long)
    Dim h As String, v As Long
    If mSyncing Then Exit Sub
    h = Trim$(txtHex(i).text)
    If Left$(h, 1) = "#" Then h = Mid$(h, 2)
    If Len(h) = 6 And Not (h Like "*[!0-9A-Fa-f]*") Then
        v = CLng("&H" & h)
        mSyncing = True
        txtR(i).text = CStr(RedOf(v))
        txtG(i).text = CStr(GreenOf(v))
        txtB(i).text = CStr(BlueOf(v))
        mSyncing = False
        ApplyRow i, v, ""
    Else
        ApplyRow i, -1, "Hex must be 6 digits, RRGGBB"
    End If
End Sub

Private Sub ApplyRow(ByVal i As Long, ByVal rgbVal As Long, ByVal errMsg As String)
    mRgb(i) = rgbVal
    mFieldErr(i) = errMsg
    If rgbVal >= 0 Then
        picSwatch(i).BackColor = RGB(RedOf(rgbVal), GreenOf(rgbVal), BlueOf(rgbVal))
    Else
        picSwatch(i).BackColor = vbButtonFace
    End If
    If Not mLoading Then Revalidate
End Sub

Private Sub Revalidate()
    Dim i As Long, j As Long, ok As Boolean, dup As Boolean

    ok = True
    For i = 0 To ROWS - 1
        dup = False
        If mRgb(i) >= 0 Then
            For j = 0 To ROWS - 1
                If j <> i And mRgb(j) = mRgb(i) Then dup = True
            Next j
        End If
        If Len(mFieldErr(i)) > 0 Then
            lblErr(i).Caption = mFieldErr(i)
            ok = False
        ElseIf dup Then
            lblErr(i).Caption = "Duplicate colour"
        Else
            lblErr(i).Caption = ""
        End If
        If mRgb(i) < 0 Or Len(lblErr(i).Caption) > 0 Then ok = False
    Next i

    cmdSave.Enabled = ok
    If Not ok Then
        SetStatus "Fix the highlighted rows before saving.", False
    ElseIf Left$(lblStatus.Caption, 3) = "Fix" Then
        SetStatus "", True
    End If
End Sub

Private Sub txtR_Change(Index As Integer)
    FromChannels Index
End Sub

Private Sub txtG_Change(Index As Integer)
    FromChannels Index
End Sub

Private Sub txtB_Change(Index As Integer)
    FromChannels Index
End Sub

Private Sub txtHex_Change(Index As Integer)
    FromHex Index
End Sub

Private Sub picSwatch_DblClick(Index As Integer)
    Dim palette(0 To 15) As Long, i As Long, cur As Long, picked As Long
    For i = 0 To 15
        If mRgb(i) >= 0 Then palette(i) = mRgb(i) Else palette(i) = &HFFFFFF
    Next i
    If mRgb(Index) >= 0 Then cur = mRgb(Index) Else cur = 0
    picked = PickColor(Me.hWnd, cur, palette)
    If picked >= 0 Then SetRowRgb Index, picked
End Sub

' ---- Buttons ---------------------------------------------------------

Private Function CleanPath() As String
    Dim p As String
    p = Trim$(txtPath.text)
    If Len(p) >= 2 Then
        If Left$(p, 1) = """" And Right$(p, 1) = """" Then p = Mid$(p, 2, Len(p) - 2)
    End If
    CleanPath = Trim$(p)
End Function

Private Sub cmdBrowse_Click()
    Dim p As String
    p = BrowseForFile(Me.hWnd)
    If Len(p) = 0 Then Exit Sub
    txtPath.text = p
    LoadFile p
End Sub

Private Sub cmdLoad_Click()
    Dim p As String
    p = CleanPath()
    If Len(p) = 0 Or Not FileExists(p) Then
        SetStatus "File not found.", False
        Exit Sub
    End If
    LoadFile p
End Sub

Private Sub cmdReset_Click()
    ApplyDefaults
    SetStatus "Reset to the original palette (not saved yet).", True
End Sub

Private Sub cmdSave_Click()
    Dim p As String, colors(0 To 15) As Long, i As Long
    Dim text As String, parsed(0 To 15) As Long, errMsg As String

    p = CleanPath()
    If Len(p) = 0 Then
        SetStatus "Enter the path of VBColors.txt first.", False
        Exit Sub
    End If
    If DirExists(p) Then
        If Right$(p, 1) <> "\" Then p = p & "\"
        p = p & PALETTE_FILE
    End If

    For i = 0 To 15
        colors(i) = mRgb(i)
    Next i
    text = FormatPalette(colors)
    ' Verify exactly what VB6 will read before writing it.
    If Not TryParse(text, parsed, errMsg) Or Len(text) > MAX_BYTES Then
        If Len(errMsg) = 0 Then errMsg = "file too large"
        SetStatus "Refusing to save: " & errMsg, False
        Exit Sub
    End If

    On Error GoTo Fail
    If FileExists(p) And Not FileExists(p & ".bak") Then FileCopy p, p & ".bak"
    WriteTextFile p, text
    txtPath.text = p
    SetStatus "Saved " & p & ". Restart VB6 to apply.", True
    Exit Sub
Fail:
    SetStatus "Could not save: " & Err.Description, False
End Sub
