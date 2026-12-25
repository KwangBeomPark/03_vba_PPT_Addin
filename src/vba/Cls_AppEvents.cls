VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Cls_AppEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' PowerPoint events that pick up the answer of the background update check
' (Mod08_Update) without waiting for the next PL Tools ribbon click: the
' answer comes a second or so after PowerPoint starts, usually before anyone
' uses PL Tools, and VBA in PowerPoint has no timer. Each handler is a cheap
' no-op while no check is in flight, and none of them may raise.

Public WithEvents App As Application

Private Sub App_WindowSelectionChange(ByVal Sel As Selection)
    PollUpdateCheck
End Sub

Private Sub App_WindowActivate(ByVal Pres As Presentation, ByVal Wn As DocumentWindow)
    PollUpdateCheck
End Sub

Private Sub App_AfterPresentationOpen(ByVal Pres As Presentation)
    PollUpdateCheck
End Sub

Private Sub App_AfterNewPresentation(ByVal Pres As Presentation)
    PollUpdateCheck
End Sub

Private Sub PollUpdateCheck()
    On Error Resume Next
    Call Update_PollBackgroundCheck
End Sub
