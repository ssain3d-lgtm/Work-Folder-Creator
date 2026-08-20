Attribute VB_Name = "WorkFolderCreator"
Option Explicit

'==================================================================
'  업무현황판 -> 업무 폴더 한 번에 만들기
'
'  등록하는 법 (최초 1회)
'    1) 파일 - 옵션 - 리본 사용자 지정 - "개발 도구" 체크
'    2) Alt + F11 - 파일 - 파일 가져오기 - 이 파일(폴더만들기.bas) 선택
'    3) 개발 도구 - 삽입 - 양식 컨트롤 "단추" 를
'       업무현황판의 파란 칸 위에 드래그해서 그리기
'    4) 매크로 목록에서 "폴더만들기" 선택 - 확인
'    5) 파일 - 다른 이름으로 저장 - 파일 형식을
'       "Excel 매크로 사용 통합 문서 (*.xlsm)" 로 저장
'
'  폴더 이름은 [업무현황판] 시트의 I열(전체 경로)을 그대로 씁니다.
'  이름 규칙을 바꾸고 싶으면 매크로가 아니라
'  시트 위쪽의 "폴더명 규칙" 칸을 고치세요.
'
'  이미 있는 폴더는 건너뜁니다. 안에 있던 파일은 지워지지 않습니다.
'==================================================================

Private Const SHEET_BOARD As String = "업무현황판"
Private Const SHEET_SUBS As String = "하위폴더"
Private Const CELL_BASE As String = "C2"
Private Const ROW_FIRST As Long = 6
Private Const ROW_LAST As Long = 105
Private Const COL_PATH As Long = 9        ' I열 : 전체 경로 (자동)
Private Const SUB_FIRST As Long = 6
Private Const SUB_LAST As Long = 25
Private Const SUB_COL As Long = 3         ' 하위폴더 시트 C열
Private Const TITLE As String = "업무 폴더 만들기"


Public Sub 폴더만들기()

    Dim ws As Worksheet, wsSub As Worksheet
    Dim fso As Object
    Dim subs As Collection, targets As Collection
    Dim basePath As String, target As String
    Dim s As Variant, item As Variant
    Dim r As Long, made As Long, skipped As Long, failed As Long
    Dim warn As String, msg As String

    On Error GoTo ErrHandler

    Set ws = ThisWorkbook.Worksheets(SHEET_BOARD)
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set subs = New Collection
    Set targets = New Collection

    basePath = Trim$(CStr(ws.Range(CELL_BASE).Value))
    If Len(basePath) = 0 Then
        MsgBox "폴더생성경로(" & CELL_BASE & ") 칸이 비어 있습니다." & vbCrLf & _
               "폴더를 만들 위치를 먼저 적어 주세요.", vbExclamation, TITLE
        Exit Sub
    End If

    ' 하위 폴더 목록. 비어 있으면 업무 폴더 하나만 만든다.
    On Error Resume Next
    Set wsSub = ThisWorkbook.Worksheets(SHEET_SUBS)
    On Error GoTo ErrHandler
    If Not wsSub Is Nothing Then
        For r = SUB_FIRST To SUB_LAST
            If Len(Trim$(CStr(wsSub.Cells(r, SUB_COL).Value))) > 0 Then
                subs.Add Trim$(CStr(wsSub.Cells(r, SUB_COL).Value))
            End If
        Next r
    End If

    ' 만들 경로 모으기
    For r = ROW_FIRST To ROW_LAST
        target = Trim$(CStr(ws.Cells(r, COL_PATH).Value))
        If Len(target) > 0 Then targets.Add Array(r, target)
    Next r

    If targets.Count = 0 Then
        MsgBox "만들 폴더가 없습니다." & vbCrLf & _
               "작업명을 입력했는지 확인해 주세요.", vbInformation, TITLE
        Exit Sub
    End If

    msg = targets.Count & " 개의 업무 폴더를 만듭니다." & vbCrLf & vbCrLf & _
          "만드는 곳 : " & basePath
    If subs.Count > 0 Then
        msg = msg & vbCrLf & "하위 폴더 " & subs.Count & " 개도 함께 만듭니다."
    End If
    msg = msg & vbCrLf & vbCrLf & "계속할까요?"
    If MsgBox(msg, vbOKCancel + vbQuestion, TITLE) <> vbOK Then Exit Sub

    Application.ScreenUpdating = False

    For Each item In targets
        r = item(0)
        target = item(1)

        If fso.FolderExists(target) Then
            skipped = skipped + 1
        ElseIf EnsureFolder(fso, target) Then
            made = made + 1
        Else
            failed = failed + 1
            If failed <= 10 Then warn = warn & vbCrLf & "  " & r & "행 : " & target
        End If

        If fso.FolderExists(target) Then
            For Each s In subs
                EnsureFolder fso, target & "\" & CStr(s)
            Next s
        End If
    Next item

    Application.ScreenUpdating = True

    msg = "새로 만든 폴더 : " & made & " 개" & vbCrLf & _
          "이미 있어서 건너뛴 폴더 : " & skipped & " 개"
    If failed > 0 Then
        msg = msg & vbCrLf & vbCrLf & "만들지 못한 폴더 : " & failed & " 개" & warn
    End If
    MsgBox msg, IIf(failed > 0, vbExclamation, vbInformation), TITLE

    If made > 0 Then
        If fso.FolderExists(basePath) Then
            Shell "explorer.exe " & Chr(34) & basePath & Chr(34), vbNormalFocus
        End If
    End If
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = True
    MsgBox "문제가 생겨 멈췄습니다." & vbCrLf & vbCrLf & _
           Err.Number & " : " & Err.Description, vbCritical, TITLE
End Sub


' 한글 매크로 이름이 안 보이는 환경을 위한 예비 이름
Public Sub CreateWorkFolders()
    폴더만들기
End Sub


' 중간 단계 폴더까지 차례로 만든다.
' (VBA 의 MkDir 은 한 단계씩만 만들 수 있어서 직접 거슬러 올라간다)
Private Function EnsureFolder(fso As Object, ByVal path As String) As Boolean
    Dim parent As String

    On Error GoTo Failed

    If Len(path) = 0 Then GoTo Failed
    If fso.FolderExists(path) Then
        EnsureFolder = True
        Exit Function
    End If

    parent = fso.GetParentFolderName(path)
    If Len(parent) > 0 Then
        If Not fso.FolderExists(parent) Then
            If Not EnsureFolder(fso, parent) Then GoTo Failed
        End If
    End If

    fso.CreateFolder path
    EnsureFolder = True
    Exit Function

Failed:
    EnsureFolder = False
End Function
