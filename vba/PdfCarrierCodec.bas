Attribute VB_Name = "PdfCarrierCodec"
Option Explicit

' =========================================================
' PDF Carrier Codec
' ZIP <-> PDF payload appender / extractor
'
' Features:
' - Appends an existing ZIP payload to a PDF
' - Extracts the ZIP payload from a carrier PDF
' - Stores payload length and CRC32 for integrity checking
' - No external dependencies
' - No ZIP creation or extraction logic included
'
' Intended as a lightweight carrier-file experiment for
' controlled lab and interoperability workflows.
' =========================================================

Private Const MARKER As String = "%%MYZIP%%"

' ===================== Public demos =====================

Public Sub Demo_Embed()
    Dim pdfIn As String
    Dim zipPath As String
    Dim pdfOut As String

    pdfIn = ThisWorkbook.path & "\test_pdf.pdf"
    zipPath = ThisWorkbook.path & "\test_zip.zip"
    pdfOut = ThisWorkbook.path & "\carrier.pdf"

    EmbedZipIntoPdf pdfIn, zipPath, pdfOut
    MsgBox "Embedded successfully: " & pdfOut, vbInformation
End Sub

Public Sub Demo_Extract()
    Dim pdfPath As String
    Dim dest As String
    Dim outZip As String

    pdfPath = ThisWorkbook.path & "\carrier.pdf"
    dest = ThisWorkbook.path & "\extracted"

    outZip = ExtractZipFromPdf(pdfPath, dest)
    MsgBox "ZIP extracted: " & outZip, vbInformation
End Sub

' ===================== Public API =====================

Public Sub EmbedZipIntoPdf(ByVal pdfPath As String, _
                           ByVal zipPath As String, _
                           ByVal outPdfPath As String)
    Dim pdf() As Byte
    Dim zipBytes() As Byte
    Dim hdr() As Byte
    Dim crc As Long
    Dim crcUnsigned As Double

    If Dir$(pdfPath) = "" Then Err.Raise 5, , "PDF not found: " & pdfPath
    If Dir$(zipPath) = "" Then Err.Raise 5, , "ZIP not found: " & zipPath

    pdf = ReadAllBytes(pdfPath)
    zipBytes = ReadAllBytes(zipPath)

    If ByteLen(zipBytes) = 0 Then
        Err.Raise 1005, , "ZIP payload is empty."
    End If

    ' CRC32 is computed over the stored payload bytes.
    crc = CRC32(zipBytes)
    crcUnsigned = UnsignedLongToDouble(crc)

    ' Header layout: [MARKER][LEN][CRC32]
    hdr = BuildHeader(zipBytes, crcUnsigned)

    ' Append header + payload to the original PDF bytes.
    WriteAllBytes outPdfPath, ConcatArrays(ConcatArrays(pdf, hdr), zipBytes)
End Sub

Public Function ExtractZipFromPdf(ByVal pdfPath As String, _
                                  ByVal destFolder As String) As String
    Dim content() As Byte
    Dim payload() As Byte

    Dim pos As Long
    Dim headerPos As Long
    Dim payloadPos As Long
    Dim totalLen As Long

    Dim lenData As Long
    Dim lenDataDbl As Double
    Dim crcStored As Double
    Dim crcNow As Double

    Dim outZip As String

    If Dir$(pdfPath) = "" Then Err.Raise 5, , "PDF not found: " & pdfPath
    If LenB(Dir$(destFolder, vbDirectory)) = 0 Then MkDir destFolder

    content = ReadAllBytes(pdfPath)
    totalLen = ByteLen(content)

    If totalLen <= 0 Then
        Err.Raise 1006, , "PDF file is empty."
    End If

    ' Locate the last marker occurrence in the file.
    pos = FindLastMarker(content, MARKER)
    If pos < 0 Then Err.Raise 1001, , "Marker not found."

    headerPos = pos + Len(MARKER)

    ' Ensure the fixed-size header still fits inside the file.
    If headerPos + 7 >= totalLen Then
        Err.Raise 1007, , "Carrier header is incomplete."
    End If

    ' Read payload length and stored CRC32.
    lenDataDbl = ReadUInt32LE(content, headerPos)

    If lenDataDbl < 0# Or lenDataDbl > 2147483647# Then
        Err.Raise 1003, , "Embedded payload length is invalid or too large."
    End If

    lenData = CLng(lenDataDbl)
    crcStored = ReadUInt32LE(content, headerPos + 4)

    payloadPos = headerPos + 8

    ' Validate payload boundaries before slicing.
    If lenData <= 0 Then
        Err.Raise 1008, , "Embedded payload length is zero or invalid."
    End If

    If payloadPos < 0 Or payloadPos > totalLen Then
        Err.Raise 1009, , "Payload offset is invalid."
    End If

    If CDbl(payloadPos) + CDbl(lenData) > CDbl(totalLen) Then
        Err.Raise 1010, , "Embedded payload exceeds file boundary."
    End If

    ' Extract and verify the stored payload.
    payload = SliceBytes(content, payloadPos, lenData)

    crcNow = UnsignedLongToDouble(CRC32(payload))
    If crcNow <> crcStored Then
        Err.Raise 1002, , "CRC check failed (data corrupted or carrier malformed)."
    End If

    ' Write recovered ZIP file to disk.
    outZip = destFolder & IIf(Right$(destFolder, 1) = "\", "", "\") & _
             "extracted_" & Format(Now, "yyyymmdd_hhnnss") & ".zip"

    WriteAllBytes outZip, payload
    ExtractZipFromPdf = outZip
End Function

' ===================== Header / marker helpers =====================

' Data layout:
' [MARKER ASCII][Length (4 bytes, little-endian)][CRC32 (4 bytes, little-endian)][Payload...]

Private Function BuildHeader(ByRef payload() As Byte, ByVal crcUnsigned As Double) As Byte()
    Dim hdr() As Byte
    Dim markerBytes() As Byte
    Dim lenLe() As Byte
    Dim crcLe() As Byte
    Dim n As Long

    markerBytes = StrConv(MARKER, vbFromUnicode)
    n = ByteLen(payload)

    If n <= 0 Then
        Err.Raise 1011, , "Cannot build header for an empty payload."
    End If

    lenLe = LongToBytesLE(n)
    crcLe = UInt32ToBytesLE(crcUnsigned)

    hdr = ConcatArrays(markerBytes, lenLe)
    hdr = ConcatArrays(hdr, crcLe)

    BuildHeader = hdr
End Function

Private Function FindLastMarker(ByRef content() As Byte, ByVal markerText As String) As Long
    Dim m() As Byte
    Dim contentLen As Long
    Dim markerLen As Long
    Dim i As Long, j As Long
    Dim lastPos As Long

    m = StrConv(markerText, vbFromUnicode)
    contentLen = ByteLen(content)
    markerLen = ByteLen(m)

    If contentLen <= 0 Or markerLen <= 0 Or contentLen < markerLen Then
        FindLastMarker = -1
        Exit Function
    End If

    lastPos = -1

    For i = 0 To contentLen - markerLen
        For j = 0 To markerLen - 1
            If content(i + j) <> m(j) Then GoTo NextPos
        Next j
        lastPos = i
NextPos:
    Next i

    FindLastMarker = lastPos
End Function

Private Function ReadUInt32LE(ByRef buf() As Byte, ByVal pos As Long) As Double
    ReadUInt32LE = CDbl(buf(pos)) + _
                   CDbl(buf(pos + 1)) * 256# + _
                   CDbl(buf(pos + 2)) * 65536# + _
                   CDbl(buf(pos + 3)) * 16777216#
End Function

Private Function LongToBytesLE(ByVal value As Long) As Byte()
    Dim b(0 To 3) As Byte
    Dim v As Double

    If value < 0 Then
        Err.Raise 1012, , "Negative length cannot be serialized."
    End If

    v = CDbl(value)

    b(0) = CByte(v - 256# * Int(v / 256#))
    v = Int(v / 256#)

    b(1) = CByte(v - 256# * Int(v / 256#))
    v = Int(v / 256#)

    b(2) = CByte(v - 256# * Int(v / 256#))
    v = Int(v / 256#)

    b(3) = CByte(v)

    LongToBytesLE = b
End Function

Private Function UInt32ToBytesLE(ByVal value As Double) As Byte()
    Dim b(0 To 3) As Byte
    Dim v As Double

    If value < 0# Or value > 4294967295# Then
        Err.Raise 1013, , "UInt32 value out of range."
    End If

    v = value

    b(0) = CByte(v - 256# * Int(v / 256#))
    v = Int(v / 256#)

    b(1) = CByte(v - 256# * Int(v / 256#))
    v = Int(v / 256#)

    b(2) = CByte(v - 256# * Int(v / 256#))
    v = Int(v / 256#)

    b(3) = CByte(v)

    UInt32ToBytesLE = b
End Function

Private Function UnsignedLongToDouble(ByVal value As Long) As Double
    If value < 0 Then
        UnsignedLongToDouble = 4294967296# + value
    Else
        UnsignedLongToDouble = value
    End If
End Function

' ===================== Byte / I/O utilities =====================

Private Function ReadAllBytes(ByVal path As String) As Byte()
    Dim f As Integer
    Dim b() As Byte
    Dim fileLen As Long

    f = FreeFile
    Open path For Binary Access Read As #f

    fileLen = LOF(f)
    If fileLen <= 0 Then
        Close #f
        ReadAllBytes = b
        Exit Function
    End If

    ReDim b(0 To fileLen - 1)
    Get #f, , b

    Close #f
    ReadAllBytes = b
End Function

Private Sub WriteAllBytes(ByVal path As String, ByRef data() As Byte)
    Dim f As Integer

    f = FreeFile
    Open path For Binary Access Write As #f
    Put #f, , data
    Close #f
End Sub

Private Function ConcatArrays(ByRef a() As Byte, ByRef b() As Byte) As Byte()
    Dim r() As Byte
    Dim la As Long
    Dim lb As Long

    la = ByteLen(a)
    lb = ByteLen(b)

    If la = 0 And lb = 0 Then
        ConcatArrays = r
        Exit Function
    End If

    ReDim r(0 To la + lb - 1)

    If la > 0 Then CopyMemoryBytes r, 0, a, 0, la
    If lb > 0 Then CopyMemoryBytes r, la, b, 0, lb

    ConcatArrays = r
End Function

Private Function SliceBytes(ByRef src() As Byte, ByVal startPos As Long, ByVal count As Long) As Byte()
    Dim r() As Byte
    Dim i As Long

    If count <= 0 Then
        SliceBytes = r
        Exit Function
    End If

    ReDim r(0 To count - 1)

    For i = 0 To count - 1
        r(i) = src(startPos + i)
    Next i

    SliceBytes = r
End Function

Private Sub CopyMemoryBytes(ByRef dst() As Byte, ByVal dstPos As Long, _
                            ByRef src() As Byte, ByVal srcPos As Long, ByVal count As Long)
    Dim i As Long

    For i = 0 To count - 1
        dst(dstPos + i) = src(srcPos + i)
    Next i
End Sub

Private Function ByteLen(ByRef a() As Byte) As Long
    If (Not Not a) = 0 Then
        ByteLen = 0
    Else
        ByteLen = UBound(a) - LBound(a) + 1
    End If
End Function

' ===================== CRC32 =====================

Private Function CRC32(ByRef data() As Byte) As Long
    Static table() As Long
    Dim crc As Long
    Dim i As Long
    Dim idx As Long

    If (Not Not table) = 0 Then table = BuildCRC32Table()

    If ByteLen(data) <= 0 Then
        CRC32 = 0
        Exit Function
    End If

    crc = &HFFFFFFFF

    For i = LBound(data) To UBound(data)
        idx = (crc Xor data(i)) And &HFF
        crc = ((crc And &HFFFFFF00) \ &H100) And &HFFFFFF
        crc = crc Xor table(idx)
    Next i

    CRC32 = (Not crc)
End Function

Private Function BuildCRC32Table() As Long()
    Dim poly As Long
    Dim tbl(0 To 255) As Long
    Dim i As Long
    Dim j As Long
    Dim c As Long

    poly = &HEDB88320

    For i = 0 To 255
        c = i

        For j = 0 To 7
            If (c And 1) <> 0 Then
                c = (c And &HFFFFFFFE) \ 2
                c = c Xor poly
            Else
                c = (c And &HFFFFFFFE) \ 2
            End If
        Next j

        tbl(i) = c
    Next i

    BuildCRC32Table = tbl
End Function

' =========================================================
' End of module
' =========================================================

