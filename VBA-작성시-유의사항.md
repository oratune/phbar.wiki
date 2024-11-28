## Bar 그리기시의 성능 이슈 해결

Bar를 그릴때 Macro 저장으로 작성된 코드를 수정하여 만든 아래 코드는 Select 처리시에 성능 저하의 이슈가 있음

``` VBScript
            ActiveSheet.Shapes.AddLine(barX1, barY3, barX2, barY3).Select
            Selection.ShapeRange.Line.Weight = 4
            Selection.ShapeRange.Line.DashStyle = msoLineSolid
            Selection.ShapeRange.Line.Style = msoLineSingle
            Selection.ShapeRange.Line.Visible = msoTrue
            Selection.ShapeRange.Line.ForeColor.RGB = RGB(0, 0, 255)
            Selection.ShapeRange.Line.BackColor.RGB = RGB(255, 255, 255)
            Selection.ShapeRange.Line.BeginArrowheadLength = msoArrowheadLengthMedium
            Selection.ShapeRange.Line.BeginArrowheadWidth = msoArrowheadWidthMedium
            Selection.ShapeRange.Line.BeginArrowheadStyle = msoArrowheadDiamond
            Selection.ShapeRange.Line.EndArrowheadLength = msoArrowheadLengthMedium
            Selection.ShapeRange.Line.EndArrowheadWidth = msoArrowheadWidthMedium
            Selection.ShapeRange.Line.EndArrowheadStyle = msoArrowheadDiamond
```

아래의 With 문장을 이용하여 변경

```
            With ActiveSheet.Shapes.AddLine(barX1, barY3, barX2, barY3)
              .Line.Weight = 4
              .Line.DashStyle = msoLineSolid
              .Line.Style = msoLineSingle
              .Line.Visible = msoTrue
              .Line.ForeColor.RGB = RGB(255, 0, 0)
              .Line.BackColor.RGB = RGB(255, 255, 255)
              .Line.BeginArrowheadLength = msoArrowheadLengthMedium
              .Line.BeginArrowheadWidth = msoArrowheadWidthMedium
              .Line.BeginArrowheadStyle = msoArrowheadDiamond
              .Line.EndArrowheadLength = msoArrowheadLengthMedium
              .Line.EndArrowheadWidth = msoArrowheadWidthMedium
              .Line.EndArrowheadStyle = msoArrowheadDiamond
            End With
```

-------

## Code 실행 중 이벤트 처리 제거

  * 참조 원본
> http://blogs.office.com/b/microsoft-excel/archive/2009/03/12/excel-vba-performance-coding-best-practices.aspx



```
Dim screenUpdateState, statusBarState, calcState, eventsState, displayPageBreakState

'현재 상태 ======================================
screenUpdateState = Application.ScreenUpdating
statusBarState = Application.DisplayStatusBar
calcState = Application.Calculation
eventsState = Application.EnableEvents
displayPageBreakState = ActiveSheet.DisplayPageBreaks 'note this is a sheet-level setting

'이벤트 제거 ====================================
Application.ScreenUpdating = False
Application.DisplayStatusBar = False
Application.Calculation = xlCalculationManual
Application.EnableEvents = False
ActiveSheet.DisplayPageBreaks = False 'note this is a sheet-level setting


'작업 완료 후 원상복귀 ==========================
Application.ScreenUpdating = screenUpdateState
Application.DisplayStatusBar = statusBarState
Application.Calculation = calcState
Application.EnableEvents = eventsState
ActiveSheet.DisplayPageBreaks = displayPageBreaksState 'note this is a sheet-level setting
[출처] [Excel VBA Performance Coding - 이벤트 제거 (Ph Barchart)](https://cafe.naver.com/phbar/13) | 작성자 [Ph님](https://cafe.naver.com/phbar.cafe?iframe_url=%2Fca-fe%2Fcafes%2F23810927%2Fmembers%2F7fgqOoy_Jw42dIuBv28Y2w)

```