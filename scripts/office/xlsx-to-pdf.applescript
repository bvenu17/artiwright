-- Opens a workbook in Excel and exports it as PDF. Returns OK, REPAIR, LINKS or TIMEOUT.
on run argv
  set inPath to item 1 of argv
  set outPath to item 2 of argv
  set fileName to do shell script "basename " & quoted form of inPath
  tell application "Microsoft Excel" to launch
  ignoring application responses
    tell application "Microsoft Excel" to open POSIX file inPath
  end ignoring
  set status to "TIMEOUT"
  repeat 60 times
    delay 0.5
    set sawRepair to false
    tell application "System Events" to tell process "Microsoft Excel"
      repeat with w in windows
        try
          if exists button "No" of w then
            set texts to value of every static text of w
            repeat with t in texts
              if (t as text) contains "problem with some content" then
                click button "No" of w
                set sawRepair to true
              end if
            end repeat
          end if
        end try
      end repeat
    end tell
    set sawLinks to false
    tell application "System Events" to tell process "Microsoft Excel"
      repeat with w in windows
        try
          if exists button "Don't Update" of w then
            click button "Don't Update" of w
            set sawLinks to true
          end if
        end try
      end repeat
    end tell
    if sawRepair then
      set status to "REPAIR"
      exit repeat
    end if
    if sawLinks then
      set status to "LINKS"
      delay 1
      try
        tell application "Microsoft Excel" to close workbook fileName saving no
      end try
      exit repeat
    end if
    try
      with timeout of 3 seconds
        tell application "Microsoft Excel"
          -- By name, not the active workbook: other workbooks may be open and in front.
          if (name of every workbook) contains fileName then set status to "OK"
        end tell
      end timeout
    end try
    if status is "OK" then exit repeat
  end repeat
  if status is "OK" then
    delay 1
    tell application "Microsoft Excel"
      set target to workbook fileName
      save workbook as target filename outPath file format PDF file format
      close target saving no
    end tell
  end if
  return status
end run
