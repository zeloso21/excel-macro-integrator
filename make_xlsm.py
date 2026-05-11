"""
Hybrid approach:
1. openpyxl로 .xlsx에 5시트 + 통합 시트 데이터 채우기
2. PowerShell + Excel COM으로 .xlsx 열어서 VBA 모듈 주입 후 .xlsm으로 저장
"""
import codecs
import random
import subprocess
from datetime import datetime, timedelta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

XLSX_PATH = "/mnt/c/연습/매크로_통합.xlsx"
XLSM_PATH_WIN = r"C:\연습\매크로_통합.xlsm"
XLSX_PATH_WIN = r"C:\연습\매크로_통합.xlsx"
PS_PATH = "/mnt/c/연습/_inject_vba.ps1"
PS_PATH_WIN = r"C:\연습\_inject_vba.ps1"

# === 1) Python: .xlsx 생성 ===
random.seed(42)
SHEETS = ["영업1팀", "영업2팀", "영업3팀", "영업4팀", "영업5팀"]
HEADERS = ["날짜", "거래처", "품목", "수량", "단가", "금액"]
거래처 = ["가나상사", "나라무역", "다온코퍼", "라온산업", "마루테크", "바다물산", "사랑유통"]
품목 = ["노트북", "모니터", "키보드", "마우스", "헤드셋", "USB허브", "도킹스테이션"]
단가_LIST = [15000, 25000, 35000, 80000, 120000, 250000, 480000]

wb = Workbook()
wb.remove(wb.active)

header_font = Font(bold=True, color="FFFFFF", size=11)
header_fill = PatternFill("solid", fgColor="4472C4")
center = Alignment(horizontal="center", vertical="center")
thin = Side(border_style="thin", color="BFBFBF")
border = Border(left=thin, right=thin, top=thin, bottom=thin)

def style_header(ws, headers):
    for col, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=col, value=h)
        c.font = header_font
        c.fill = header_fill
        c.alignment = center
        c.border = border
    for i, h in enumerate(headers, 1):
        ws.column_dimensions[get_column_letter(i)].width = max(12, len(h) * 2 + 4)

# 통합 시트
ws = wb.create_sheet("통합")
style_header(ws, ["시트명"] + HEADERS)
ws["I2"] = "👉 [개발도구] > [매크로] > '통합실행' 실행"
ws["I2"].font = Font(bold=True, color="C00000")

base = datetime(2026, 5, 1)
for name in SHEETS:
    ws = wb.create_sheet(name)
    style_header(ws, HEADERS)
    n = random.randint(8, 14)
    for r in range(2, n + 2):
        date = (base + timedelta(days=random.randint(0, 10))).strftime("%Y-%m-%d")
        qty = random.randint(1, 30)
        price = random.choice(단가_LIST)
        ws.cell(row=r, column=1, value=date).alignment = center
        ws.cell(row=r, column=2, value=random.choice(거래처))
        ws.cell(row=r, column=3, value=random.choice(품목))
        ws.cell(row=r, column=4, value=qty).alignment = center
        ws.cell(row=r, column=5, value=price).number_format = "#,##0"
        ws.cell(row=r, column=6, value=qty * price).number_format = "#,##0"
        for c in range(1, 7):
            ws.cell(row=r, column=c).border = border

wb.save(XLSX_PATH)
print(f"[1/2] xlsx 생성: {XLSX_PATH}")

# === 2) PowerShell: VBA 주입 → .xlsm 저장 ===
ps = r'''
$ErrorActionPreference = "Stop"
$OutputEncoding = [System.Text.Encoding]::UTF8
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

$xlsx = "C:\연습\매크로_통합.xlsx"
$xlsm = "C:\연습\매크로_통합.xlsm"
if (Test-Path $xlsm) { Remove-Item $xlsm -Force }

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false

try {
    $wb = $excel.Workbooks.Open($xlsx)

    # Trust Center 확인
    try {
        $null = $wb.VBProject
    } catch {
        Write-Host "ERROR_VBA_TRUST"
        $wb.Close($false)
        throw "VBA 프로젝트 개체 모델 액세스가 차단되어 있습니다. Trust Center에서 활성화하세요."
    }

    $vbaCode = @"
Option Explicit

Sub 통합실행()
    Dim ws As Worksheet
    Dim wsT As Worksheet
    Dim lastRow As Long
    Dim tRow As Long
    Dim i As Long, total As Long

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    On Error Resume Next
    Set wsT = ThisWorkbook.Sheets(`"통합`")
    On Error GoTo 0
    If wsT Is Nothing Then
        MsgBox `"'통합' 시트가 없습니다.`", vbExclamation
        GoTo CleanUp
    End If

    lastRow = wsT.Cells(wsT.Rows.Count, 1).End(xlUp).Row
    If lastRow >= 2 Then wsT.Range(`"A2:G`" & lastRow).ClearContents

    tRow = 2
    total = 0
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name <> wsT.Name Then
            lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
            If lastRow >= 2 Then
                For i = 2 To lastRow
                    wsT.Cells(tRow, 1).Value = ws.Name
                    wsT.Cells(tRow, 2).Value = ws.Cells(i, 1).Value
                    wsT.Cells(tRow, 3).Value = ws.Cells(i, 2).Value
                    wsT.Cells(tRow, 4).Value = ws.Cells(i, 3).Value
                    wsT.Cells(tRow, 5).Value = ws.Cells(i, 4).Value
                    wsT.Cells(tRow, 6).Value = ws.Cells(i, 5).Value
                    wsT.Cells(tRow, 7).Value = ws.Cells(i, 6).Value
                    tRow = tRow + 1
                    total = total + 1
                Next i
            End If
        End If
    Next ws

    With wsT.Range(`"A2:G`" & (tRow - 1))
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(191, 191, 191)
        .HorizontalAlignment = xlCenter
    End With
    wsT.Range(`"F2:G`" & (tRow - 1)).NumberFormat = `"#,##0`"
    wsT.Range(`"C2:C`" & (tRow - 1)).HorizontalAlignment = xlLeft

CleanUp:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    MsgBox `"통합 완료! 총 `" & total & `"건이 통합되었습니다.`", vbInformation, `"통합`"
End Sub
"@

    $module = $wb.VBProject.VBComponents.Add(1)  # 1 = StdModule
    $module.Name = "IntegrationModule"
    $module.CodeModule.AddFromString($vbaCode)

    # 52 = xlOpenXMLWorkbookMacroEnabled (.xlsm)
    $wb.SaveAs($xlsm, 52)
    $wb.Close($false)

    # 원본 xlsx 정리
    if (Test-Path $xlsx) { Remove-Item $xlsx -Force }

    Write-Host "OK: $xlsm"
} finally {
    $excel.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
'''

with open(PS_PATH, "wb") as f:
    f.write(codecs.BOM_UTF8)
    f.write(ps.encode("utf-8"))

result = subprocess.run(
    ["powershell.exe", "-ExecutionPolicy", "Bypass", "-File", PS_PATH_WIN],
    capture_output=True, text=True, encoding="utf-8", errors="replace"
)
print(f"[2/2] PowerShell 실행 (rc={result.returncode})")
if result.stdout.strip():
    print("STDOUT:", result.stdout.strip())
if result.stderr.strip():
    print("STDERR:", result.stderr.strip())
