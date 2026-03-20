Attribute VB_Name = "ChannelTextCodec"
Option Explicit

' =========================================================
' Channel Text Codec
' File <-> Text (Base64 or Hex) - STREAMING / CHUNKED
'
' Features:
' - EncodeFileToText / DecodeTextToFile
' - Optional ZIP helpers via Windows Shell
' - Pure VBA (no MSXML dependency)
'
' Intended for Excel/VBA environments.
' =========================================================

' ---------- Tuning ----------
Private Const ENCODE_BIN_CHUNK As Long = 1024& * 1024&       ' 1 MB binary per read step
Private Const DECODE_TXT_CHUNK As Long = 1536& * 1024&       ' ~1.5 MB text per read step

' ===================== Public demos =====================

Public Sub FileToText_Base64()
    Dim inPath As String, outTxt As String

    inPath = ThisWorkbook.path & "\input.zip"
    outTxt = ThisWorkbook.path & "\Work2Personal.txt"

    EncodeFileToText inPath, outTxt, "base64"
    MsgBox "Done: " & outTxt, vbInformation
End Sub

Public Sub TextToFile_Base64()
    Dim inTxt As String, outPath As String

    inTxt = ThisWorkbook.path & "\Personal2Work.txt"
    outPath = ThisWorkbook.path & "\output.zip"

    DecodeTextToFile inTxt, outPath, "base64"
    MsgBox "Reconstructed: " & outPath, vbInformation
End Sub

Public Sub Demo_ZipExcel_ToText_And_Back()
    ' 1) ZIP the Excel file
    Dim srcFile As String, tmpZip As String, outTxt As String
    srcFile = ThisWorkbook.path & "\SourceFile.xlsx"         ' .xlsm / .xlsb also possible
    tmpZip = TempPath() & "onefile_" & CStr(Timer * 1000) & ".zip"

    CreateEmptyZip tmpZip
    ZipAddFile tmpZip, srcFile
    WaitForFileInZip tmpZip, VBA.Dir(srcFile)

    ' 2) ZIP -> Base64 -> .txt
    outTxt = ThisWorkbook.path & "\excel_base64.txt"
    EncodeFileToText tmpZip, outTxt, "base64"

    ' 3) .txt -> ZIP
    Dim roundZip As String
    roundZip = ThisWorkbook.path & "\excel_roundtrip.zip"
    DecodeTextToFile outTxt, roundZip, "base64"

    ' 4) Extract ZIP
    Dim outFolder As String
    outFolder = ThisWorkbook.path & "\extracted"

    If LenB(Dir$(outFolder, vbDirectory)) = 0 Then MkDir outFolder
    UnzipToFolder roundZip, outFolder

    ' 5) Cleanup
    On Error Resume Next
    Kill tmpZip
    On Error GoTo 0

    MsgBox "Done." & vbCrLf & _
           "TXT: " & outTxt & vbCrLf & _
           "ZIP: " & roundZip & vbCrLf & _
           "Extracted to: " & outFolder, vbInformation
End Sub

' ===================== Public API =====================

' mode: "base64" or "hex"
' Streams the transformation without loading the entire file into memory.
Public Sub EncodeFileToText(ByVal inPath As String, ByVal outTxt As String, Optional ByVal mode As String = "base64")
    If Dir$(inPath) = "" Then Err.Raise 5, , "File not found: " & inPath

    Dim fin As Integer, fout As Integer
    fin = FreeFile
    Open inPath For Binary Access Read As #fin

    fout = FreeFile
    Open outTxt For Binary Access Write As #fout   ' overwrites target file

    Select Case LCase$(mode)
        Case "base64"
            Encode_Base64_Stream fin, fout
        Case "hex"
            Encode_Hex_Stream fin, fout
        Case Else
            Close #fin
            Close #fout
            Err.Raise 5, , "Unknown mode: " & mode
    End Select

    Close #fin
    Close #fout
End Sub

' Reconstructs the original binary file from a text representation (Base64 or Hex).
Public Sub DecodeTextToFile(ByVal inTxt As String, ByVal outPath As String, Optional ByVal mode As String = "base64")
    If Dir$(inTxt) = "" Then Err.Raise 5, , "Text file not found: " & inTxt

    Dim fin As Integer, fout As Integer
    fin = FreeFile
    Open inTxt For Binary Access Read As #fin

    fout = FreeFile
    Open outPath For Binary Access Write As #fout  ' overwrites target file

    Select Case LCase$(mode)
        Case "base64"
            Decode_Base64_Stream fin, fout
        Case "hex"
            Decode_Hex_Stream fin, fout
        Case Else
            Close #fin
            Close #fout
            Err.Raise 5, , "Unknown mode: " & mode
    End Select

    Close #fin
    Close #fout
End Sub

' ===================== Base64 - Streaming =====================

Private Sub Encode_Base64_Stream(ByVal fin As Integer, ByVal fout As Integer)
    Static alphabet As String
    If alphabet = "" Then alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"

    Dim carry(0 To 2) As Byte
    Dim carryLen As Long

    Dim buf() As Byte, toRead As Long
    Dim remain As Long, fileLen As Long
    fileLen = LOF(fin)

    Do While Seek(fin) <= fileLen
        remain = fileLen - Seek(fin) + 1
        If remain <= 0 Then Exit Do

        toRead = IIf(remain > ENCODE_BIN_CHUNK, ENCODE_BIN_CHUNK, remain)
        ReDim buf(0 To toRead - 1)
        Get #fin, , buf

        ' Combine carry + current buffer into a working buffer.
        Dim work() As Byte, workLen As Long
        If carryLen > 0 Then
            ReDim work(0 To carryLen + toRead - 1)

            CopyBytes work, 0, carry, 0, carryLen
            If toRead > 0 Then CopyBytes work, carryLen, buf, 0, toRead

            workLen = carryLen + toRead
        Else
            work = buf
            workLen = toRead
        End If

        ' Encode full groups of 3 bytes without padding.
        Dim full3 As Long
        full3 = (workLen \ 3) * 3

        If full3 > 0 Then
            Dim chunk As String
            chunk = B64_EncodeTriples(work, 0, full3, alphabet)
            AppendAscii fout, chunk
        End If

        ' Preserve the remaining 0..2 bytes as carry.
        carryLen = workLen - full3
        If carryLen > 0 Then
            carry(0) = work(full3)
            If carryLen = 2 Then carry(1) = work(full3 + 1)
        End If
    Loop

    ' Encode the final remainder with standard Base64 padding.
    If carryLen > 0 Then
        Dim last As String
        last = B64_EncodeRemainder(carry, carryLen, alphabet)
        AppendAscii fout, last
    End If
End Sub

Private Function B64_EncodeTriples(ByRef data() As Byte, ByVal off As Long, ByVal count As Long, ByVal alphabet As String) As String
    ' count must be a multiple of 3
    Dim outLen As Long
    outLen = (count \ 3) * 4
    If outLen <= 0 Then Exit Function

    Dim s As String
    s = String$(outLen, " ")

    Dim i As Long, o As Long
    Dim b0 As Long, b1 As Long, b2 As Long, v As Long

    o = 1
    For i = 0 To count - 1 Step 3
        b0 = data(off + i)
        b1 = data(off + i + 1)
        b2 = data(off + i + 2)

        v = (b0 * &H10000) Or (b1 * &H100) Or b2

        Mid$(s, o, 1) = Mid$(alphabet, ((v \ &H40000) And &H3F) + 1, 1)
        Mid$(s, o + 1, 1) = Mid$(alphabet, ((v \ &H1000) And &H3F) + 1, 1)
        Mid$(s, o + 2, 1) = Mid$(alphabet, ((v \ &H40) And &H3F) + 1, 1)
        Mid$(s, o + 3, 1) = Mid$(alphabet, (v And &H3F) + 1, 1)

        o = o + 4
    Next

    B64_EncodeTriples = s
End Function

Private Function B64_EncodeRemainder(ByRef carry() As Byte, ByVal n As Long, ByVal alphabet As String) As String
    Dim s As String, b0 As Long

    If n = 1 Then
        b0 = carry(0)

        s = String$(4, "=")
        Mid$(s, 1, 1) = Mid$(alphabet, ((b0 \ &H4) And &H3F) + 1, 1)
        Mid$(s, 2, 1) = Mid$(alphabet, ((b0 And &H3) * &H10) + 1, 1)

    ElseIf n = 2 Then
        Dim b1 As Long
        b0 = carry(0)
        b1 = carry(1)

        s = String$(4, "=")
        Mid$(s, 1, 1) = Mid$(alphabet, ((b0 \ &H4) And &H3F) + 1, 1)
        Mid$(s, 2, 1) = Mid$(alphabet, (((b0 And &H3) * &H10) Or ((b1 \ &H10) And &HF)) + 1, 1)
        Mid$(s, 3, 1) = Mid$(alphabet, ((b1 And &HF) * &H4) + 1, 1)
    End If

    B64_EncodeRemainder = s
End Function

Private Sub Decode_Base64_Stream(ByVal fin As Integer, ByVal fout As Integer)
    ' Lookup table:
    ' ASCII(0..255) -> -1 (skip), 0..63 (value), 64 (= padding)
    Static map(0 To 255) As Integer
    Static inited As Boolean

    If Not inited Then
        Dim i As Long

        For i = 0 To 255
            map(i) = -1
        Next

        For i = 0 To 25
            map(Asc("A") + i) = i
            map(Asc("a") + i) = 26 + i
        Next

        For i = 0 To 9
            map(Asc("0") + i) = 52 + i
        Next

        map(Asc("+")) = 62
        map(Asc("/")) = 63
        map(Asc("-")) = 62    ' tolerate URL-safe Base64
        map(Asc("_")) = 63
        map(Asc("=")) = 64    ' padding

        ' Whitespace and unrelated characters remain -1 and are skipped.
        inited = True
    End If

    Dim fileLen As Long
    fileLen = LOF(fin)

    Dim toRead As Long, remain As Long
    Dim b() As Byte
    Dim q(0 To 3) As Long, qLen As Long         ' collects 4 Base64 sextets
    Dim out() As Byte, o As Long
    Dim loops As Long

    Do While Seek(fin) <= fileLen
        remain = fileLen - Seek(fin) + 1
        If remain <= 0 Then Exit Do

        toRead = IIf(remain > DECODE_TXT_CHUNK, DECODE_TXT_CHUNK, remain)
        ReDim b(0 To toRead - 1)
        Get #fin, , b

        ' Conservative pre-allocation: valid Base64 decodes to roughly 3/4 output size.
        ReDim out(0 To ((UBound(b) + 1) * 3 \ 4) + 3)
        o = 0

        Dim j As Long, code As Long
        For j = 0 To UBound(b)
            code = map(b(j))
            If code < 0 Then GoTo NextChar

            q(qLen) = code
            qLen = qLen + 1

            If qLen = 4 Then
                If q(2) = 64 Then
                    ' xx== -> 1 byte
                    out(o) = CByte(((q(0) * 4) Or (q(1) \ 16)) And &HFF)
                    o = o + 1

                ElseIf q(3) = 64 Then
                    ' xxx= -> 2 bytes
                    out(o) = CByte(((q(0) * 4) Or (q(1) \ 16)) And &HFF)
                    o = o + 1

                    out(o) = CByte((((q(1) And &HF) * 16) Or (q(2) \ 4)) And &HFF)
                    o = o + 1

                Else
                    ' xxxx -> 3 bytes
                    out(o) = CByte(((q(0) * 4) Or (q(1) \ 16)) And &HFF)
                    o = o + 1

                    out(o) = CByte((((q(1) And &HF) * 16) Or (q(2) \ 4)) And &HFF)
                    o = o + 1

                    out(o) = CByte((((q(2) And &H3) * 64) Or q(3)) And &HFF)
                    o = o + 1
                End If

                qLen = 0
            End If
NextChar:
        Next

        If o > 0 Then
            If o - 1 < UBound(out) Then ReDim Preserve out(0 To o - 1)
            Put #fout, , out
        End If

        loops = loops + 1
        If (loops And 7) = 0 Then DoEvents      ' keep UI responsive
    Loop

    ' Handle trailing Base64 without "=" padding (2 or 3 values remaining).
    If qLen = 1 Then
        Err.Raise 5, , "Invalid Base64 tail (1 character remaining)."

    ElseIf qLen = 2 Then
        Dim x As Long
        x = (q(0) * 64) Or q(1)                 ' 12 bits

        Dim last(0 To 0) As Byte
        last(0) = CByte((x \ 4) And &HFF)
        Put #fout, , last

    ElseIf qLen = 3 Then
        Dim y As Long
        y = (q(0) * 4096) Or (q(1) * 64) Or q(2) ' 18 bits

        Dim last2(0 To 1) As Byte
        last2(0) = CByte((y \ 10) And &HFF)
        last2(1) = CByte((y \ 2) And &HFF)
        Put #fout, , last2
    End If
End Sub

Private Function B64_DecodeQuartets(ByVal s As String, ByRef map() As Integer) As Byte()
    Dim L As Long
    L = Len(s)

    If (L And 3) <> 0 Then Err.Raise 5, , "Base64 block length is not divisible by 4."
    If L = 0 Then Exit Function

    Dim out() As Byte
    ReDim out(0 To (L \ 4) * 3 - 1)

    Dim o As Long
    o = 0

    Dim i As Long
    Dim a As Long, b As Long, c As Long, d As Long
    Dim ch As Long
    Dim c3 As String, c4 As String

    For i = 1 To L Step 4
        a = CLng(map(Asc(Mid$(s, i, 1))))
        b = CLng(map(Asc(Mid$(s, i + 1, 1))))

        If a < 0 Or b < 0 Then Err.Raise 5, , "Invalid Base64 block."

        c3 = Mid$(s, i + 2, 1)
        c4 = Mid$(s, i + 3, 1)

        If c3 = "=" Then
            ' xx== -> 1 byte
            ch = (a * &H40000) Or (b * &H1000)
            out(o) = CByte((ch \ &H10000) And &HFF)
            o = o + 1

        ElseIf c4 = "=" Then
            ' xxx= -> 2 bytes
            c = CLng(map(Asc(c3)))
            If c < 0 Then Err.Raise 5, , "Invalid Base64 block."

            ch = (a * &H40000) Or (b * &H1000) Or (c * &H40)
            out(o) = CByte((ch \ &H10000) And &HFF)
            o = o + 1
            out(o) = CByte((ch \ &H100) And &HFF)
            o = o + 1

        Else
            ' xxxx -> 3 bytes
            c = CLng(map(Asc(c3)))
            d = CLng(map(Asc(c4)))

            If c < 0 Or d < 0 Then Err.Raise 5, , "Invalid Base64 block."

            ch = (a * &H40000) Or (b * &H1000) Or (c * &H40) Or d
            out(o) = CByte((ch \ &H10000) And &HFF)
            o = o + 1
            out(o) = CByte((ch \ &H100) And &HFF)
            o = o + 1
            out(o) = CByte(ch And &HFF)
            o = o + 1
        End If
    Next

    If o < UBound(out) + 1 Then ReDim Preserve out(0 To o - 1)
    B64_DecodeQuartets = out
End Function

Private Function B64_DecodeFinal(ByVal s As String, ByRef map() As Integer) As Byte()
    ' Allows remainder lengths of 2, 3, or 4 (with '=' padding).
    s = CleanBase64(s)

    Dim L As Long
    L = Len(s)

    If L = 0 Then Exit Function
    If L = 1 Then Err.Raise 5, , "Invalid Base64 tail."

    If (L Mod 4) = 0 Then
        B64_DecodeFinal = B64_DecodeQuartets(s, map)
    Else
        Dim out() As Byte
        Dim a As Integer, b As Integer, c As Integer, x As Long

        If L = 2 Then
            ' Two characters -> 12 bits -> 1 byte
            a = map(Asc(Mid$(s, 1, 1)))
            b = map(Asc(Mid$(s, 2, 1)))

            x = (a * 64&) Or b
            ReDim out(0 To 0)
            out(0) = CByte((x \ 4) And &HFF)

        ElseIf L = 3 Then
            ' Three characters -> 18 bits -> 2 bytes
            a = map(Asc(Mid$(s, 1, 1)))
            b = map(Asc(Mid$(s, 2, 1)))
            c = map(Asc(Mid$(s, 3, 1)))

            x = (a * 4096&) Or (b * 64&) Or c

            ReDim out(0 To 1)
            out(0) = CByte((x \ 10) And &HFF)
            out(1) = CByte((x \ 2) And &HFF)

        Else
            Err.Raise 5, , "Invalid Base64 remainder."
        End If

        B64_DecodeFinal = out
    End If
End Function

Private Function CleanBase64(ByVal s As String) As String
    Dim i As Long, c As Integer, ch As String, out As String

    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        c = AscW(ch)

        If (c >= 48 And c <= 57) Or _
           (c >= 65 And c <= 90) Or _
           (c >= 97 And c <= 122) Or _
           c = 43 Or c = 47 Or c = 61 Or c = 45 Or c = 95 Then
            out = out & ch
        End If
    Next

    CleanBase64 = out
End Function

' ===================== Hex - Streaming =====================

Private Sub Encode_Hex_Stream(ByVal fin As Integer, ByVal fout As Integer)
    Dim buf() As Byte, fileLen As Long, remain As Long, toRead As Long
    fileLen = LOF(fin)

    Do While Seek(fin) <= fileLen
        remain = fileLen - Seek(fin) + 1
        If remain <= 0 Then Exit Do

        toRead = IIf(remain > ENCODE_BIN_CHUNK, ENCODE_BIN_CHUNK, remain)
        ReDim buf(0 To toRead - 1)
        Get #fin, , buf

        Dim s As String
        s = BytesToHexChunk(buf)
        AppendAscii fout, s
    Loop
End Sub

Private Function BytesToHexChunk(ByRef data() As Byte) As String
    If (Not Not data) = 0 Then Exit Function

    Dim hexChars As String
    hexChars = "0123456789ABCDEF"

    Dim n As Long
    n = UBound(data) - LBound(data) + 1

    Dim s As String
    s = String$(n * 2, " ")

    Dim i As Long, p As Long
    p = 1

    For i = LBound(data) To UBound(data)
        Dim b As Integer
        b = data(i)

        Mid$(s, p, 1) = Mid$(hexChars, (b \ 16) + 1, 1)
        Mid$(s, p + 1, 1) = Mid$(hexChars, (b And &HF) + 1, 1)

        p = p + 2
    Next

    BytesToHexChunk = s
End Function

Private Sub Decode_Hex_Stream(ByVal fin As Integer, ByVal fout As Integer)
    Dim carry As String
    carry = ""                                    ' may hold one dangling nibble

    Dim b() As Byte, fileLen As Long, remain As Long, toRead As Long
    fileLen = LOF(fin)

    Do While Seek(fin) <= fileLen
        remain = fileLen - Seek(fin) + 1
        If remain <= 0 Then Exit Do

        toRead = IIf(remain > DECODE_TXT_CHUNK, DECODE_TXT_CHUNK, remain)
        ReDim b(0 To toRead - 1)
        Get #fin, , b

        Dim s As String
        s = StrConv(b, vbUnicode)
        s = FilterHexChars(carry & s)             ' keep only 0-9A-Fa-f

        Dim L As Long
        L = Len(s)

        Dim proc As Long
        proc = (L \ 2) * 2

        If proc > 0 Then
            Dim out() As Byte
            out = HexToBytesBlock(Left$(s, proc))
            If (Not Not out) <> 0 Then Put #fout, , out
        End If

        carry = Mid$(s, proc + 1)                ' "" or one hex character
    Loop

    If Len(carry) <> 0 Then
        Err.Raise 5, , "Odd hex length detected (last nibble missing)."
    End If
End Sub

Private Function HexToBytesBlock(ByVal hexStr As String) As Byte()
    Dim n As Long
    n = Len(hexStr) \ 2

    Dim result() As Byte
    Dim i As Long

    If n <= 0 Then
        HexToBytesBlock = result
        Exit Function
    End If

    ReDim result(0 To n - 1) As Byte

    For i = 0 To n - 1
        result(i) = CByte(CLng("&H" & Mid$(hexStr, i * 2 + 1, 2)))
    Next i

    HexToBytesBlock = result
End Function

Private Function FilterHexChars(ByVal s As String) As String
    Dim i As Long, ch As Integer, out As String

    For i = 1 To Len(s)
        ch = AscW(Mid$(s, i, 1))

        If (ch >= 48 And ch <= 57) Or _
           (ch >= 65 And ch <= 70) Or _
           (ch >= 97 And ch <= 102) Then
            out = out & Mid$(s, i, 1)
        End If
    Next

    FilterHexChars = out
End Function

' ===================== I/O utilities =====================

Private Sub AppendAscii(ByVal fout As Integer, ByVal textChunk As String)
    ' Writes ASCII/ANSI without BOM and without inserting line breaks.
    Dim bytes() As Byte
    bytes = StrConv(textChunk, vbFromUnicode)

    If (Not Not bytes) <> 0 Then Put #fout, , bytes
End Sub

Private Sub CopyBytes(ByRef dst() As Byte, ByVal dp As Long, ByRef src() As Byte, ByVal sp As Long, ByVal n As Long)
    Dim i As Long
    For i = 0 To n - 1
        dst(dp + i) = src(sp + i)
    Next i
End Sub

' ===================== Optional Windows ZIP helpers =====================

Private Sub CreateEmptyZip(ByVal zipPath As String)
    Dim f As Integer
    f = FreeFile

    Dim hdr(0 To 21) As Byte
    hdr(0) = Asc("P")
    hdr(1) = Asc("K")
    hdr(2) = 5
    hdr(3) = 6

    Open zipPath For Binary Access Write As #f
    Put #f, , hdr
    Close #f
End Sub

Private Sub ZipAddFile(ByVal zipPath As String, ByVal filePath As String)
    Dim sh As Object, zipNs As Object, fNs As Object

    Set sh = CreateObject("Shell.Application")
    Set zipNs = sh.Namespace(zipPath)
    Set fNs = sh.Namespace(Left$(filePath, InStrRev(filePath, "\") - 1))

    If zipNs Is Nothing Or fNs Is Nothing Then
        Err.Raise 2001, , "Shell.NameSpace failed."
    End If

    zipNs.CopyHere fNs.ParseName(Dir$(filePath))
End Sub

Private Sub UnzipToFolder(ByVal zipPath As String, ByVal destFolder As String)
    Dim sh As Object, zipNs As Object, dstNs As Object

    Set sh = CreateObject("Shell.Application")
    Set zipNs = sh.Namespace(zipPath)
    Set dstNs = sh.Namespace(destFolder)

    If zipNs Is Nothing Or dstNs Is Nothing Then
        Err.Raise 2002, , "Shell.NameSpace failed."
    End If

    dstNs.CopyHere zipNs.Items
    DoEvents
    Application.Wait Now + TimeSerial(0, 0, 1)
End Sub

Private Sub WaitForFileInZip(ByVal zipPath As String, ByVal fileNameOnly As String)
    Dim sh As Object, zipNs As Object, it As Object, ok As Boolean

    Set sh = CreateObject("Shell.Application")
    Set zipNs = sh.Namespace(zipPath)

    Dim t As Single
    t = Timer

    Do
        ok = False

        For Each it In zipNs.Items
            If LCase$(it.Name) = LCase$(fileNameOnly) Then
                ok = True
                Exit For
            End If
        Next it

        If ok Then Exit Do

        DoEvents
        If Timer - t > 10 Then Exit Do
    Loop
End Sub

Private Function TempPath() As String
    Dim p As String

    p = Environ$("TEMP")
    If p = "" Then p = Environ$("TMP")
    If p = "" Then p = ThisWorkbook.path
    If Right$(p, 1) <> "\" Then p = p & "\"

    TempPath = p
End Function

