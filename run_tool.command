#!/bin/zsh
cd "$(dirname "$0")" || exit 1

LAUNCHER_TITLE="ImageToPptxTool-$$"

if [[ "$TERM_PROGRAM" == "Apple_Terminal" ]]; then
  /usr/bin/osascript <<APPLESCRIPT >/dev/null 2>&1
tell application "Terminal"
  if (count of windows) > 0 then
    set custom title of selected tab of front window to "$LAUNCHER_TITLE"
  end if
end tell
APPLESCRIPT
fi

python3 app.py
APP_STATUS=$?

if [[ "$TERM_PROGRAM" == "Apple_Terminal" ]]; then
  (
    sleep 0.8
    /usr/bin/osascript <<APPLESCRIPT >/dev/null 2>&1
tell application "Terminal"
  set targetTitle to "$LAUNCHER_TITLE"
  repeat with terminalWindow in windows
    repeat with terminalTab in tabs of terminalWindow
      if (custom title of terminalTab as text) is targetTitle then
        close terminalTab
        return
      end if
    end repeat
  end repeat
end tell
APPLESCRIPT
  ) &!
fi

exit $APP_STATUS
