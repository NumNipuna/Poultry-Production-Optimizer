
Sub Run()

    Const PWD As String = "9655"

    Dim ws As Worksheet
    Dim solverResult As Integer
    Dim errMsg As String

    Set ws = ActiveSheet

    On Error GoTo ErrorHandler

    Application.ScreenUpdating = False

    ' 1. Unprotect worksheet
    ws.Unprotect Password:=PWD

    ' 2. Clear previous decision variables
    ws.Range("D11:H11").ClearContents

    ws.Calculate

    ' 3. Configure Solver
    SolverOk SetCell:="$I$11", _
             MaxMinVal:=2, _
             ValueOf:=0, _
             ByChange:="$D$11:$H$11", _
             Engine:=2, _
             EngineDesc:="Simplex LP"

    ' 4. Run Solver
    solverResult = SolverSolve(UserFinish:=True)

    ' 5. Keep final solution
    SolverFinish KeepFinal:=1

    ws.Calculate

    ' 6. Protect worksheet again
    ws.Protect Password:=PWD, _
               DrawingObjects:=True, _
               Contents:=True, _
               Scenarios:=True, _
               UserInterfaceOnly:=True

    Application.ScreenUpdating = True

    MsgBox "Optimization completed!", vbInformation, "Poultry Optimizer"

    Exit Sub

ErrorHandler:

    errMsg = Err.Description

    ' Protect worksheet even if an error occurs
    On Error Resume Next

    ws.Protect Password:=PWD, _
               DrawingObjects:=True, _
               Contents:=True, _
               Scenarios:=True, _
               UserInterfaceOnly:=True

    Application.ScreenUpdating = True

    MsgBox "Error: " & errMsg, vbCritical, "Optimization Error"

End Sub


