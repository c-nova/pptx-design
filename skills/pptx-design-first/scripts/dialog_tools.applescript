-- usage: osascript dialog_tools.applescript <check|cancel> <file name.pptx>
-- Looks for the PowerPoint repair prompt ("…のコンテンツに問題が見つかりました。プレゼンテーションを修復できる可能性があります") that names the file.
-- It is a separate AXDialog window. AppleScript can read the document behind it (count of slides works), so a slide count proves nothing.
-- Prints REPAIR_PROMPT, REPAIR_PROMPT(cancelled), NO_DIALOG, or OTHER_DIALOG:<text>. It never touches a dialog that does not name the file.
-- Needs Accessibility permission for the app that runs osascript. Clicking the button may fail silently; close the document by name instead.
on run argv
  set action to item 1 of argv
  set baseName to item 2 of argv
  tell application "System Events"
    if not (exists process "Microsoft PowerPoint") then return "NO_PROCESS"
    tell process "Microsoft PowerPoint"
      set found to "NO_DIALOG"
      repeat with w in (every window whose subrole is "AXDialog")
        set txt to ""
        try
          repeat with e in (every UI element of w)
            try
              if (role of e) is "AXStaticText" then set txt to txt & (value of e)
            end try
          end repeat
        end try
        if txt contains baseName and txt contains "問題が見つかりました" then
          set found to "REPAIR_PROMPT"
          if action is "cancel" then
            try
              click button "キャンセル" of w
              set found to "REPAIR_PROMPT(cancelled)"
            end try
          end if
        else if txt is not "" then
          set shortTxt to txt
          if (length of txt) > 60 then set shortTxt to text 1 thru 60 of txt
          set found to "OTHER_DIALOG:" & shortTxt
        end if
      end repeat
      return found
    end tell
  end tell
end run
