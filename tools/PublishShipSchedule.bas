﻿'=========================================================================
' ส่งตัวเลขขนถ่ายล่าสุดขึ้นเว็บตารางเรือ (GitHub Pages)
'
' วิธีใช้: เรียก PublishActualVolume จากท้าย CreateUnloadingOperationsEmail
'   Call PublishActualVolume
'
' ตัวนี้ "ไม่" ส่งไฟล์ Excel ขึ้นไป ส่งแค่ตัวเลขของเรือไม่กี่ลำล่าสุด
' (เลข cargo, ปริมาณ, เวลา, surveyor, agent) ซึ่งเป็นข้อมูลที่ขึ้นเว็บอยู่แล้ว
'
' TOKEN ที่ใช้มีสิทธิ์ "Actions: read and write" อย่างเดียว
' เขียนไฟล์ใน repo ไม่ได้แม้แต่ไฟล์เดียว คนที่ก๊อป token ออกไปทำได้แค่
' สั่งให้เว็บ build ใหม่พร้อมตัวเลขที่เขาแต่งเอง ซึ่งเขาแก้ใน CO Card
' ได้อยู่แล้ว และฝั่ง GitHub ยังตรวจกรอบค่าทุกตัวก่อนเผยแพร่อีกชั้น
'=========================================================================
Option Explicit

' --- ตั้งค่า ------------------------------------------------------------
Private Const GH_OWNER   As String = "chytq"
Private Const GH_REPO    As String = "lmpt1-ship-schedule"
Private Const GH_FLOW    As String = "update-site.yml"
Private Const GH_BRANCH  As String = "main"

' token ไม่ได้อยู่ในโค้ด เก็บไว้ในตัวไฟล์ Excel - ตั้งค่าด้วย Sub SetToken
Private Const TOKEN_NAME As String = "_gh_token"

Private Const SHEET_RAW  As String = "Raw data"
Private Const FIRST_ROW  As Long = 4       ' แถว 1-3 เป็นหัวตาราง
Private Const SEND_LAST  As Long = 25      ' ส่งเรือกี่ลำล่าสุด
' -------------------------------------------------------------------------

Private m_diag As String      ' ข้อความวินิจฉัยสำหรับ TestPublishNow


Public Sub PublishActualVolume()
    On Error GoTo Fail                     ' ห้ามทำให้ขั้นตอนสร้างอีเมลพัง

    If Len(GetToken()) = 0 Then
        Application.StatusBar = "ยังไม่ได้ตั้ง token - ไม่ได้ส่งขึ้นเว็บ"
        Exit Sub
    End If

    Dim payload As String
    payload = BuildFigures()
    If Len(payload) = 0 Then
        Application.StatusBar = "ไม่พบข้อมูลเรือที่จะส่งขึ้นเว็บ"
        Exit Sub
    End If

    Dim body As String
    body = "{""ref"":""" & GH_BRANCH & """,""inputs"":{""cocard"":""" _
         & JsonEsc(payload) & """}}"

    Dim url As String
    url = "https://api.github.com/repos/" & GH_OWNER & "/" & GH_REPO & _
          "/actions/workflows/" & GH_FLOW & "/dispatches"

    Dim http As Object
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    http.setTimeouts 5000, 5000, 10000, 15000   ' อย่าให้ค้างนานถ้า proxy บล็อก
    http.Open "POST", url, False
    http.setRequestHeader "Authorization", "Bearer " & GetToken()
    http.setRequestHeader "Accept", "application/vnd.github+json"
    http.setRequestHeader "X-GitHub-Api-Version", "2022-11-28"
    http.setRequestHeader "Content-Type", "application/json"
    http.setRequestHeader "User-Agent", "LMPT1-ShipSchedule"
    http.send body

    If http.Status = 204 Then
        Application.StatusBar = "ส่งตัวเลขขึ้นเว็บแล้ว - เว็บจะอัปเดตใน 1-2 นาที"
    Else
        MsgBox "สร้างอีเมลเรียบร้อยแล้ว" & vbCrLf & vbCrLf & _
               "แต่ส่งตัวเลขขึ้นเว็บไม่สำเร็จ (HTTP " & http.Status & ")" & vbCrLf & _
               Left$(http.responseText, 300) & vbCrLf & vbCrLf & _
               "เว็บจะอัปเดตเองรอบหน้า ไม่ต้องทำอะไรเพิ่ม", _
               vbExclamation, "เว็บตารางเรือ"
    End If
    Exit Sub

Fail:
    ' เน็ตล่ม / proxy บล็อก / อะไรก็ตาม - แจ้งแล้วปล่อยผ่าน
    Application.StatusBar = "ส่งขึ้นเว็บไม่สำเร็จ: " & Err.Description
End Sub


'--- รวบตัวเลขของเรือไม่กี่ลำล่าสุดจากชีต Raw data เป็น JSON -------------
' ระวัง: คอลัมน์มีสูตรลากยาวลงไปเป็นหมื่นแถวที่คืนค่าว่าง End(xlUp) จึงใช้
' ชี้แถวสุดท้ายไม่ได้ ต้องไล่หาแถวที่มีเลข cargo จริงเอง
Private Function BuildFigures() As String
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SHEET_RAW)
    On Error GoTo 0
    If ws Is Nothing Then Exit Function

    Dim lastG As Long, lastH As Long, scanTo As Long
    lastG = ws.Cells(ws.Rows.Count, "G").End(xlUp).Row
    lastH = ws.Cells(ws.Rows.Count, "H").End(xlUp).Row
    scanTo = lastG
    If lastH > scanTo Then scanTo = lastH
    If scanTo > ws.Rows.Count Then scanTo = ws.Rows.Count
    If scanTo < FIRST_ROW Then Exit Function

    ' อ่าน G กับ H ทีเดียวทั้งก้อน เร็วกว่าไล่ทีละเซลล์เป็นหมื่นรอบ
    Dim gh As Variant
    gh = ws.Range(ws.Cells(FIRST_ROW, "G"), ws.Cells(scanTo, "H")).Value

    ' ไล่จากล่างขึ้นบน เก็บแถวที่มีทั้งเลข cargo และชื่อเรือ
    Dim rows_() As Long, cnt As Long, i As Long
    ReDim rows_(0 To SEND_LAST - 1)
    For i = UBound(gh, 1) To 1 Step -1
        If CargoNo(SafeStr(gh(i, 1))) > 0 Then
            If Len(Trim$(SafeStr(gh(i, 2)))) > 0 Then
                rows_(cnt) = i + FIRST_ROW - 1
                cnt = cnt + 1
                If cnt >= SEND_LAST Then Exit For
            End If
        End If
    Next i

    m_diag = "G สุดท้าย=" & lastG & "  H สุดท้าย=" & lastH & _
             "  แถวข้อมูลสุดท้าย=" & IIf(cnt > 0, rows_(0), 0) & _
             "  เก็บได้=" & cnt & " ลำ"
    If cnt = 0 Then Exit Function

    Dim parts() As String, r As Long, k As Long
    ReDim parts(0 To cnt - 1)
    For k = 0 To cnt - 1
        r = rows_(cnt - 1 - k)                 ' เรียงจากเก่าไปใหม่
        Dim s As String
        s = "{""no"":" & CargoNo(SafeStr(ws.Cells(r, "G").Value))
        s = s & NumField("qty", ws.Cells(r, "AL").Value)   ' Unloading Quantity
        s = s & NumField("act", ws.Cells(r, "DY").Value)   ' Total Unloaded Quantity
        s = s & NumField("tua", ws.Cells(r, "EU").Value)   ' TUA
        s = s & NumField("pl", ws.Cells(r, "EP").Value)    ' Plan Laytime
        s = s & NumField("al", ws.Cells(r, "EQ").Value)    ' Actual Laytime
        s = s & NumField("ru", ws.Cells(r, "EV").Value)    ' All Fast - Start Ramp Up
        s = s & NumField("rd", ws.Cells(r, "EW").Value)    ' Ramp Down - Disconnect
        s = s & TxtField("sv", ws.Cells(r, "FS").Value)    ' Surveyor
        s = s & TxtField("ag", ws.Cells(r, "FT").Value)    ' Agent
        ' POB - ส่งเฉพาะตอนมีค่า ไม่สั่งล้าง เพราะ ETA บนเว็บมีค่าจาก Work plan อยู่
        Dim pobs As String
        pobs = IsoStr(ws.Cells(r, "AN").Value)
        If Len(pobs) > 0 Then s = s & ",""pob"":""" & pobs & """"
        parts(k) = s & "}"
    Next k

    BuildFigures = "[" & Join(parts, ",") & "]"
End Function


' แปลงเป็นข้อความแบบไม่พังถ้าเซลล์เป็น #N/A หรือค่าผิดพลาดอื่น
Private Function SafeStr(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If IsNull(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    SafeStr = CStr(v)
End Function


'--- ตัวช่วย ------------------------------------------------------------
Private Function CargoNo(ByVal s As String) As Long
    Dim i As Long, d As String
    For i = 1 To Len(s)
        If Mid$(s, i, 1) Like "#" Then
            d = d & Mid$(s, i, 1)
        ElseIf Len(d) > 0 Then
            Exit For
        End If
    Next i
    If Len(d) > 0 And Len(d) <= 9 Then CargoNo = CLng(d)
End Function

Private Function NumField(ByVal key As String, ByVal v As Variant) As String
    ' ค่า error (#N/A ฯลฯ) = CO Card ยังบอกไม่ได้ ไม่ส่งฟิลด์นี้ เว็บคงค่าเดิมไว้
    If IsError(v) Then Exit Function

    ' ว่าง / 0 = ช่องนั้นว่างจริง ส่ง null ไปสั่งให้เว็บล้างค่าเดิมทิ้ง
    Dim isBlank As Boolean
    If IsEmpty(v) Or IsNull(v) Then
        isBlank = True
    ElseIf Not IsNumeric(v) Then
        If Len(Trim$(CStr(v))) > 0 Then Exit Function   ' ข้อความอื่น = บอกไม่ได้
        isBlank = True
    ElseIf CDbl(v) <= 0 Then
        isBlank = True
    End If
    If isBlank Then
        NumField = ",""" & key & """:null"
        Exit Function
    End If

    Dim t As String
    t = Format$(Round(CDbl(v), 3), "0.###")
    t = Replace(t, ",", ".")                        ' กันเครื่องที่ใช้ , เป็นจุดทศนิยม
    ' Format$ ใส่จุดทิ้งท้ายให้จำนวนเต็ม 30 -> "30." ซึ่งทำให้ JSON พังทั้งก้อน
    Do While Right$(t, 1) = "."
        t = Left$(t, Len(t) - 1)
    Loop
    If Len(t) = 0 Then Exit Function
    NumField = ",""" & key & """:" & t
End Function

Private Function TxtField(ByVal key As String, ByVal v As Variant) As String
    If IsError(v) Then Exit Function                ' บอกไม่ได้ อย่าแตะค่าเดิม
    Dim t As String
    If IsEmpty(v) Or IsNull(v) Then
        t = ""
    Else
        t = Trim$(CStr(v))
    End If
    If Len(t) = 0 Or t = "0" Then                   ' ว่างจริง สั่งล้างค่าเดิม
        TxtField = ",""" & key & """:null"
        Exit Function
    End If
    If Len(t) > 60 Then t = Left$(t, 60)
    TxtField = ",""" & key & """:""" & JsonEsc(t) & """"
End Function

Private Function IsoStr(ByVal v As Variant) As String
    If IsError(v) Then Exit Function
    If Not IsDate(v) Then Exit Function
    If CDbl(CDate(v)) <= 1 Then Exit Function       ' เวลา 00:00 ลอย ๆ = ยังไม่มีข้อมูล
    IsoStr = Format$(v, "yyyy-mm-dd") & "T" & Format$(v, "hh:nn:ss")
End Function

Private Function JsonEsc(ByVal s As String) As String
    Dim i As Long, ch As String, sb As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        Select Case ch
            Case """": sb = sb & "\"""
            Case "\":  sb = sb & "\\"
            Case vbCr: sb = sb & "\r"
            Case vbLf: sb = sb & "\n"
            Case vbTab: sb = sb & "\t"
            Case Else
                If AscW(ch) < 32 Then
                    sb = sb & "\u" & Right$("000" & Hex$(AscW(ch)), 4)
                Else
                    sb = sb & ch
                End If
        End Select
    Next i
    JsonEsc = sb
End Function


'=========================================================================
' ตัวทดสอบ - รายงานเป็นกล่องข้อความ ไม่ใช่แถบสถานะ
' กด Alt+F8 ใน Excel แล้วเลือก TestPublishNow
'=========================================================================
Public Sub TestPublishNow()
    Dim msg As String, ws As Worksheet, lastRow As Long, payload As String

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SHEET_RAW)
    On Error GoTo 0
    If ws Is Nothing Then
        MsgBox "ไม่พบชีตชื่อ '" & SHEET_RAW & "' ในไฟล์นี้" & vbCrLf & vbCrLf & _
               "ไฟล์ที่เปิดอยู่: " & ThisWorkbook.Name, vbCritical, "ทดสอบ"
        Exit Sub
    End If

    msg = "ไฟล์: " & ThisWorkbook.Name & "   ชีต: " & ws.Name & vbCrLf & vbCrLf

    payload = BuildFigures()
    msg = msg & m_diag & vbCrLf & vbCrLf
    If Len(payload) = 0 Then
        MsgBox msg & "สร้างข้อมูลไม่ได้เลย - ไปดูคอลัมน์ G (เลข cargo) กับ H (ชื่อเรือ)", _
               vbExclamation, "ทดสอบ - ไม่ผ่าน"
        Exit Sub
    End If
    msg = msg & "ข้อมูลที่จะส่ง: " & Len(payload) & " ตัวอักษร" & vbCrLf & _
          Left$(payload, 260) & "..." & vbCrLf & vbCrLf

    If Len(GetToken()) = 0 Then
        MsgBox msg & "ยังไม่มี token ในโมดูลนี้" & vbCrLf & vbCrLf & _
               "แปลว่า import ไฟล์ผิดตัว ต้องเป็น" & vbCrLf & _
               "PublishShipSchedule.local.bas", vbExclamation, "ทดสอบ - ไม่ผ่าน"
        Exit Sub
    End If
    msg = msg & "token: มีแล้ว (" & Len(GetToken()) & " ตัวอักษร)" & vbCrLf & vbCrLf

    Dim http As Object, body As String
    body = "{""ref"":""" & GH_BRANCH & """,""inputs"":{""cocard"":""" & JsonEsc(payload) & """}}"

    On Error GoTo Oops
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    http.setTimeouts 5000, 5000, 15000, 30000
    http.Open "POST", "https://api.github.com/repos/" & GH_OWNER & "/" & GH_REPO & _
              "/actions/workflows/" & GH_FLOW & "/dispatches", False
    http.setRequestHeader "Authorization", "Bearer " & GetToken()
    http.setRequestHeader "Accept", "application/vnd.github+json"
    http.setRequestHeader "X-GitHub-Api-Version", "2022-11-28"
    http.setRequestHeader "Content-Type", "application/json"
    http.setRequestHeader "User-Agent", "LMPT1-ShipSchedule"
    http.send body

    If http.Status = 204 Then
        MsgBox msg & "ส่งสำเร็จ (HTTP 204)", vbInformation, "ทดสอบ - ผ่าน"
    Else
        MsgBox msg & "ส่งไม่สำเร็จ HTTP " & http.Status & vbCrLf & _
               Left$(http.responseText, 260), vbCritical, "ทดสอบ - ไม่ผ่าน"
    End If
    Exit Sub

Oops:
    MsgBox msg & "เกิดข้อผิดพลาดตอนส่ง:" & vbCrLf & _
           Err.Number & " - " & Err.Description, vbCritical, "ทดสอบ - ไม่ผ่าน"
End Sub


'=========================================================================
' เก็บ token ไว้ในตัวไฟล์ Excel ไม่ใช่ในโค้ด
' ข้อดี: วางโค้ดทับกี่รอบ token ก็ยังอยู่ และไม่ต้องแก้โค้ดตอนเปลี่ยน token
' กด Alt+F8 เลือก SetToken เพื่อตั้งค่า แล้วต้องเซฟไฟล์ด้วย
'=========================================================================
Public Sub SetToken()
    Dim t As String
    t = InputBox("วาง token (ขึ้นต้นด้วย github_pat_)", "ตั้งค่า token เว็บตารางเรือ")
    t = Trim$(t)
    If Len(t) = 0 Then Exit Sub

    If Left$(t, 11) <> "github_pat_" Then
        MsgBox "ไม่ใช่รูปแบบ token - ต้องขึ้นต้นด้วย github_pat_" & vbCrLf & _
               "ที่วางมาขึ้นต้นด้วย: " & Left$(t, 11), vbExclamation, "ตั้งค่า token"
        Exit Sub
    End If

    On Error Resume Next
    ThisWorkbook.Names(TOKEN_NAME).Delete
    On Error GoTo 0
    ThisWorkbook.Names.Add Name:=TOKEN_NAME, RefersTo:="=""" & t & """", Visible:=False

    MsgBox "เก็บ token แล้ว (" & Len(GetToken()) & " ตัวอักษร)" & vbCrLf & vbCrLf & _
           "อย่าลืมเซฟไฟล์ ไม่งั้นปิดแล้วหาย", vbInformation, "ตั้งค่า token"
End Sub


Private Function GetToken() As String
    Dim r As String
    On Error Resume Next
    r = ThisWorkbook.Names(TOKEN_NAME).RefersTo      ' ได้รูปแบบ ="ค่า"
    On Error GoTo 0
    If Len(r) < 3 Then Exit Function
    If Left$(r, 2) = "=""" Then r = Mid$(r, 3, Len(r) - 3)
    GetToken = r
End Function
