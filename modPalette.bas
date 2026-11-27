Attribute VB_Name = "modPalette"
Option Explicit

' Palette file logic (mirrors the validation done by the patched VBA6.DLL loader)
' plus the Win32 colour / open-file dialogs. Colours are Long values 0xRRGGBB.

Public Const PALETTE_FILE As String = "VBColors.txt"
Public Const MAX_BYTES As Long = 2047

Private Const CC_RGBINIT As Long = &H1
Private Const CC_FULLOPEN As Long = &H2
Private Const OFN_FILEMUSTEXIST As Long = &H1000
Private Const OFN_PATHMUSTEXIST As Long = &H800
Private Const OFN_HIDEREADONLY As Long = &H4

Private Type CHOOSECOLOR
    lStructSize As Long
    hwndOwner As Long
    hInstance As Long
    rgbResult As Long
    lpCustColors As Long
    Flags As Long
    lCustData As Long
    lpfnHook As Long
    lpTemplateName As Long
End Type

Private Type OPENFILENAME
    lStructSize As Long
    hwndOwner As Long
    hInstance As Long
    lpstrFilter As String
    lpstrCustomFilter As String
    nMaxCustFilter As Long
    nFilterIndex As Long
    lpstrFile As String
    nMaxFile As Long
    lpstrFileTitle As String
    nMaxFileTitle As Long
    lpstrInitialDir As String
    lpstrTitle As String
    Flags As Long
    nFileOffset As Integer
    nFileExtension As Integer
    lpstrDefExt As String
    lCustData As Long
    lpfnHook As Long
    lpTemplateName As String
End Type

Private Declare Function ChooseColor Lib "comdlg32.dll" Alias "ChooseColorA" (pChoosecolor As CHOOSECOLOR) As Long
Private Declare Function GetOpenFileName Lib "comdlg32.dll" Alias "GetOpenFileNameA" (pOpenfilename As OPENFILENAME) As Long

Public Function PaletteName(ByVal i As Long) As String
    PaletteName = Choose(i + 1, "White", "Silver", "Gray", "Black", "Red", "Maroon", _
        "Yellow", "Olive", "Lime", "Green", "Cyan", "Teal", "Blue", "Navy", "Magenta", "Purple")
End Function

Public Function DefaultColor(ByVal i As Long) As Long
    DefaultColor = Choose(i + 1, _
        MakeRgb(255, 255, 255), MakeRgb(192, 192, 192), MakeRgb(128, 128, 128), MakeRgb(0, 0, 0), _
        MakeRgb(255, 0, 0), MakeRgb(128, 0, 0), MakeRgb(255, 255, 0), MakeRgb(128, 128, 0), _
        MakeRgb(0, 255, 0), MakeRgb(0, 128, 0), MakeRgb(0, 255, 255), MakeRgb(0, 128, 128), _
        MakeRgb(0, 0, 255), MakeRgb(0, 0, 128), MakeRgb(255, 0, 255), MakeRgb(128, 0, 128))
End Function

Public Function MakeRgb(ByVal r As Long, ByVal g As Long, ByVal b As Long) As Long
    MakeRgb = r * 65536 + g * 256 + b
End Function

Public Function RedOf(ByVal rgbVal As Long) As Long
    RedOf = (rgbVal \ 65536) And 255
End Function

Public Function GreenOf(ByVal rgbVal As Long) As Long
    GreenOf = (rgbVal \ 256) And 255
End Function

Public Function BlueOf(ByVal rgbVal As Long) As Long
    BlueOf = rgbVal And 255
End Function

Public Function Hex2(ByVal v As Long) As String
    Hex2 = Right$("0" & Hex$(v), 2)
End Function

Private Function ToColorRef(ByVal rgbVal As Long) As Long
    ToColorRef = RGB(RedOf(rgbVal), GreenOf(rgbVal), BlueOf(rgbVal))
End Function

' Parses palette text into colors(0 To 15). Returns False and sets errMsg on failure.
Public Function TryParse(ByVal text As String, colors() As Long, errMsg As String) As Boolean
    Dim nums(0 To 1023) As Long
    Dim count As Long, i As Long, j As Long, v As Long
    Dim c As String

    i = 1
    Do While i <= Len(text)
        c = Mid$(text, i, 1)
        If c = " " Or c = vbTab Or c = vbCr Or c = vbLf Or c = "," Then
            i = i + 1
        ElseIf c = ";" Or c = "#" Then
            Do While i <= Len(text)
                If Mid$(text, i, 1) = vbLf Then Exit Do
                i = i + 1
            Loop
        ElseIf c < "0" Or c > "9" Then
            errMsg = "Unexpected character '" & c & "'."
            Exit Function
        Else
            v = 0
            Do While i <= Len(text)
                c = Mid$(text, i, 1)
                If c < "0" Or c > "9" Then Exit Do
                v = v * 10 + (Asc(c) - 48)
                If v > 255 Then
                    errMsg = "A value is above 255."
                    Exit Function
                End If
                i = i + 1
            Loop
            If count > UBound(nums) Then
                errMsg = "Expected 48 numbers (16 R G B triplets), found too many."
                Exit Function
            End If
            nums(count) = v
            count = count + 1
        End If
    Loop

    If count <> 48 Then
        errMsg = "Expected 48 numbers (16 R G B triplets), found " & count & "."
        Exit Function
    End If
    For i = 0 To 15
        colors(i) = MakeRgb(nums(i * 3), nums(i * 3 + 1), nums(i * 3 + 2))
    Next i
    For i = 0 To 14
        For j = i + 1 To 15
            If colors(i) = colors(j) Then
                errMsg = "The 16 colours must all be different."
                Exit Function
            End If
        Next j
    Next i
    errMsg = ""
    TryParse = True
End Function

Private Function Pad3(ByVal n As Long) As String
    Pad3 = Right$("   " & CStr(n), 3)
End Function

Public Function FormatPalette(colors() As Long) As String
    Dim s As String, k As Long
    s = "; Code Colors palette for the VB6 editor (read by the patched VBA6.DLL at startup)." & vbCrLf
    s = s & "; 16 lines of ""R G B"", each value 0-255, for palette entries 1-16 in order." & vbCrLf
    s = s & "; Entry 0 (""Auto"") is fixed. Blank lines, commas, and ; or # comments are allowed." & vbCrLf
    s = s & "; If this file is missing or invalid (not exactly 48 numbers, a value above 255," & vbCrLf
    s = s & "; or a duplicate colour), it is ignored and the built-in palette is used." & vbCrLf
    s = s & "; Note: palette entries already chosen in the registry keep their number, so" & vbCrLf
    s = s & "; changing a line here changes every setting that uses that entry." & vbCrLf
    For k = 0 To 15
        s = s & Pad3(RedOf(colors(k))) & " " & Pad3(GreenOf(colors(k))) & " " & Pad3(BlueOf(colors(k))) _
            & "   ; " & Left$((k + 1) & "  ", 2) & " " & PaletteName(k) & vbCrLf
    Next k
    FormatPalette = s
End Function

' Walks up from startDir (max 8 levels) looking for VBColors.txt. Returns "" if not found.
Public Function FindNear(ByVal startDir As String) As String
    Dim n As Long, p As String, pos As Long
    If Right$(startDir, 1) = "\" Then startDir = Left$(startDir, Len(startDir) - 1)
    For n = 1 To 8
        p = startDir & "\" & PALETTE_FILE
        If FileExists(p) Then
            FindNear = p
            Exit Function
        End If
        pos = InStrRev(startDir, "\")
        If pos <= 1 Then Exit For
        startDir = Left$(startDir, pos - 1)
    Next n
End Function

Public Function FileExists(ByVal path As String) As Boolean
    Dim a As Long
    On Error Resume Next
    a = GetAttr(path)
    If Err.Number <> 0 Then Exit Function
    FileExists = ((a And vbDirectory) = 0)
End Function

Public Function DirExists(ByVal path As String) As Boolean
    Dim a As Long
    On Error Resume Next
    a = GetAttr(path)
    If Err.Number <> 0 Then Exit Function
    DirExists = ((a And vbDirectory) <> 0)
End Function

Public Function FileSize(ByVal path As String) As Long
    FileSize = FileLen(path)
End Function

' Reads a whole file as text (a UTF-8 BOM is skipped).
Public Function ReadTextFile(ByVal path As String) As String
    Dim f As Integer, b() As Byte, t() As Byte
    Dim start As Long, i As Long, size As Long

    f = FreeFile
    Open path For Binary Access Read As #f
    size = LOF(f)
    If size > 0 Then
        ReDim b(0 To size - 1)
        Get #f, , b
    End If
    Close #f
    If size = 0 Then Exit Function

    If size >= 3 Then
        If b(0) = &HEF And b(1) = &HBB And b(2) = &HBF Then start = 3
    End If
    If size - start <= 0 Then Exit Function
    ReDim t(0 To size - start - 1)
    For i = start To size - 1
        t(i - start) = b(i)
    Next i
    ReadTextFile = StrConv(t, vbUnicode)
End Function

' Writes ASCII text (no BOM), replacing any existing file.
Public Sub WriteTextFile(ByVal path As String, ByVal text As String)
    Dim f As Integer, b() As Byte
    If FileExists(path) Then Kill path
    b = StrConv(text, vbFromUnicode)
    f = FreeFile
    Open path For Binary Access Write As #f
    Put #f, , b
    Close #f
End Sub

' Shows the standard colour dialog. Returns the chosen 0xRRGGBB, or -1 if cancelled.
Public Function PickColor(ByVal owner As Long, ByVal current As Long, palette() As Long) As Long
    Dim custom(0 To 15) As Long
    Dim cc As CHOOSECOLOR
    Dim i As Long, c As Long

    For i = 0 To 15
        custom(i) = ToColorRef(palette(i))
    Next i
    cc.lStructSize = Len(cc)
    cc.hwndOwner = owner
    cc.rgbResult = ToColorRef(current)
    cc.lpCustColors = VarPtr(custom(0))
    cc.Flags = CC_RGBINIT Or CC_FULLOPEN
    If ChooseColor(cc) = 0 Then
        PickColor = -1
        Exit Function
    End If
    c = cc.rgbResult
    PickColor = MakeRgb(c And 255, (c \ 256) And 255, (c \ 65536) And 255)
End Function

' Shows the Open dialog for a .txt file. Returns "" if cancelled.
Public Function BrowseForFile(ByVal owner As Long) As String
    Dim ofn As OPENFILENAME
    ofn.lStructSize = Len(ofn)
    ofn.hwndOwner = owner
    ofn.lpstrFilter = "Text files (*.txt)" & vbNullChar & "*.txt" & vbNullChar & "All files (*.*)" & vbNullChar & "*.*" & vbNullChar & vbNullChar
    ofn.nFilterIndex = 1
    ofn.lpstrFile = String$(260, vbNullChar)
    ofn.nMaxFile = 260
    ofn.lpstrTitle = "Select VBColors.txt"
    ofn.Flags = OFN_FILEMUSTEXIST Or OFN_PATHMUSTEXIST Or OFN_HIDEREADONLY
    If GetOpenFileName(ofn) <> 0 Then
        BrowseForFile = Left$(ofn.lpstrFile, InStr(ofn.lpstrFile, vbNullChar) - 1)
    End If
End Function
