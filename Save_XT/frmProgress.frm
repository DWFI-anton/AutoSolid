VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmProgress 
   Caption         =   "Экспорт сборки"
   ClientHeight    =   2415
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   5625
   OleObjectBlob   =   "frmProgress.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "frmProgress"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mTotal As Long
Private mCurrent As Long

Private Sub UserForm_Initialize()

    Me.Caption = "Экспорт сборки"

    lblStatus.Caption = "Подготовка..."
    lblCount.Caption = "Обработано: 0 / 0"

    lblBar.Caption = ""
    lblBar.Width = 0

    mTotal = 0
    mCurrent = 0

End Sub


' ============================================================
' START
' ============================================================

Public Sub StartProgress(ByVal total As Long)

    mTotal = total
    mCurrent = 0

    lblBar.Width = 0

    If mTotal > 0 Then
        lblCount.Caption = _
            "Обработано: 0 / " & mTotal & "   (0%)"
    Else
        lblCount.Caption = "Подготовка..."
    End If

    lblStatus.Caption = "Подготовка..."

    Me.Show vbModeless

    DoEvents

End Sub


' ============================================================
' UPDATE PROGRESS
' ============================================================

Public Sub UpdateProgress( _
    ByVal current As Long, _
    ByVal statusText As String)

    Dim percent As Double
    Dim maxWidth As Single

    mCurrent = current

    If mTotal > 0 Then

        percent = mCurrent / mTotal

        If percent < 0 Then percent = 0
        If percent > 1 Then percent = 1

        maxWidth = fraProgress.InsideWidth

        lblBar.Width = maxWidth * percent

        lblCount.Caption = _
            "Обработано: " & _
            mCurrent & _
            " / " & _
            mTotal & _
            "   (" & _
            Format(percent, "0%") & _
            ")"

    Else

        lblCount.Caption = _
            "Обработано: " & mCurrent

    End If

    lblStatus.Caption = statusText

    Me.Repaint
    DoEvents

End Sub


' ============================================================
' UPDATE STATUS ONLY
' ============================================================

Public Sub UpdateStatus(ByVal statusText As String)

    lblStatus.Caption = statusText

    Me.Repaint
    DoEvents

End Sub


' ============================================================
' FINISH
' ============================================================

Public Sub FinishProgress()

    If mTotal > 0 Then

        mCurrent = mTotal

        lblBar.Width = _
            fraProgress.InsideWidth

        lblCount.Caption = _
            "Обработано: " & _
            mTotal & _
            " / " & _
            mTotal & _
            "   (100%)"

    End If

    lblStatus.Caption = "Готово"

    Me.Repaint
    DoEvents

    ' Небольшая пауза на перерисовку
    DoEvents

    Unload Me

End Sub


