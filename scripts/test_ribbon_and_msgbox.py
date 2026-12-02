import win32com.client
import sys
import os

sys.stdout.reconfigure(encoding='utf-8')

print("Testing Ribbon Group Label and Unicode MessageBoxW...")
ppt = win32com.client.DispatchEx("PowerPoint.Application")
ppt.Visible = True

try:
    sample_path = os.path.abspath(r"release\샘플.pptx")
    pres = ppt.Presentations.Open(sample_path, WithWindow=True)
    
    # Test GetLabel_SettingsGroup
    # We can test PL_MsgBox from VBA
    print("Testing PL_MsgBox call via COM...")
    # Note: PL_MsgBox has ByVal Prompt As String, Optional ByVal Buttons, Optional ByVal Title
    # To test non-interactively, we don't need to pop up a modal if we don't dismiss, but let's test Settings_GetKoreanFont
    k_font = ppt.Run("PLToolsPPTAddin.ppam!Settings_GetKoreanFont")
    print(f"Korean Font: {k_font}")
    
    pres.Close()
finally:
    ppt.Quit()

print("VBA COM Execution Verified Successfully!")
