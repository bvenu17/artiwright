-- Opens a deck in PowerPoint and exports it as PDF. Returns OK, REPAIR or TIMEOUT.
on run argv
  set inPath to item 1 of argv
  set outPath to item 2 of argv
  set fileName to do shell script "basename " & quoted form of inPath
  tell application "Microsoft PowerPoint" to launch
  ignoring application responses
    tell application "Microsoft PowerPoint" to open POSIX file inPath
  end ignoring
  set status to "TIMEOUT"
  repeat 60 times
    delay 0.5
    set sawRepair to false
    tell application "System Events" to tell process "Microsoft PowerPoint"
      repeat with w in windows
        try
          if exists button "Repair" of w then
            click button "Cancel" of w
            set sawRepair to true
          end if
        end try
      end repeat
    end tell
    if sawRepair then
      set status to "REPAIR"
      exit repeat
    end if
    try
      with timeout of 3 seconds
        tell application "Microsoft PowerPoint"
          -- By name, not the active presentation: other decks may be open and in front.
          if (name of every presentation) contains fileName then set status to "OK"
        end tell
      end timeout
    end try
    if status is "OK" then exit repeat
  end repeat
  if status is "OK" then
    delay 1
    tell application "Microsoft PowerPoint"
      save presentation fileName in POSIX file outPath as save as PDF
      close presentation fileName saving no
    end tell
  end if
  return status
end run
