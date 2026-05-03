set launcherPath to POSIX path of (path to me)
set toolDir to do shell script "/usr/bin/dirname " & quoted form of launcherPath
set logFile to "/tmp/image_to_pptx_tool.log"
set launchCommand to "cd " & quoted form of toolDir & " && python3 app.py >> " & quoted form of logFile & " 2>&1 &"

do shell script "/bin/zsh -lc " & quoted form of launchCommand
