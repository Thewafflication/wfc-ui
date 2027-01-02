# Drives a program with windows by a UI script, as a user would, on a fresh copy
# of the fixtures in a folder whose path has spaces, and compares what the
# script reads back with the expected text. WFC Editor's tests use it too.
# Usage: cmake -DWFC=<wfc> -DEDITOR=<program.vbp> -DCASE=<name.ui>
#   -DEXPECTED=<file> -DFIXTURES=<dir> -DSCRATCH=<dir> [-DACTUAL=<file>]
#   -P run_ui_case.cmake
# The case's first line, `project <file>`, names the file the program opens.
# @WORK@ stands for the copy of the fixtures; it also replaces that folder in
# what the editor prints. @ENTER@ at the end of a `type` line presses Enter in
# that control, whoever has the keyboard (`press Enter` needs the focus), and
# @ESC@ is the Esc key. `restart` ends the program and starts it again with the
# settings it left; the lines after it drive the second run.
# `helper <file.bas>` runs a program of the fixtures beside the editor.
# `setting <line>` writes a line of the settings file
# the editor starts with. Lines checked after the run:
#   exists <file>             the file was made
#   missing <file>            the file was not made
#   contains <file> <text>    the file holds the text
#   lines <file> <n>          the file has n lines
#   gone <window title>       no window of that title is left (an ended
#                             program does not keep running)
#   ended <text>              no process has the text in its command line
# The editor runs the wfc beside it (WFC), so the commands use this build.
set(work "${SCRATCH}/My Apps")
file(REMOVE_RECURSE "${SCRATCH}")
file(MAKE_DIRECTORY "${work}")
file(COPY "${FIXTURES}/" DESTINATION "${work}")
file(TO_NATIVE_PATH "${work}" native_work)

file(STRINGS "${CASE}" lines)
string(ASCII 13 enter)
string(ASCII 27 escape)
set(script "")
set(earlier "")
set(checks "")
set(project "")
set(helper "")
set(settings "")
foreach(line IN LISTS lines)
  if(line MATCHES "^project (.+)$")
    set(project "${native_work}\\${CMAKE_MATCH_1}")
  elseif(line MATCHES "^helper (.+)$")
    set(helper COMMAND "${WFC}" "${work}/${CMAKE_MATCH_1}")
  elseif(line MATCHES "^setting (.+)$")
    string(REPLACE [[@WORK@]] "${native_work}" setting "${CMAKE_MATCH_1}")
    string(APPEND settings "${setting}\n")
  elseif(line STREQUAL "restart")
    set(earlier "${SCRATCH}/earlier.ui")
    file(WRITE "${earlier}" "${script}")
    set(script "")
  elseif(line MATCHES "^(exists|missing|contains|lines|gone|ended) ")
    list(APPEND checks "${line}")
  else()
    string(REPLACE [[@WORK@]] "${native_work}" line "${line}")
    # (wfc takes one of the two off with the end of the line.)
    string(REPLACE "@ENTER@" "${enter}${enter}" line "${line}")
    string(REPLACE "@ESC@" "${escape}" line "${line}")
    string(APPEND script "${line}\n")
  endif()
endforeach()
file(WRITE "${SCRATCH}/case.ui" "${script}")
if(NOT settings STREQUAL "")
  file(WRITE "${SCRATCH}/settings.ini" "${settings}")
endif()

# Git, for the cases that use it, sees no repository around the scratch folder
# (that would be WFC's own), nor the user's name and settings, nor what the
# commit hook that runs the tests has from Git.
foreach(
  name
  GIT_DIR
  GIT_COMMON_DIR
  GIT_WORK_TREE
  GIT_INDEX_FILE
  GIT_PREFIX
  GIT_OBJECT_DIRECTORY
  GIT_AUTHOR_NAME
  GIT_AUTHOR_EMAIL
  GIT_AUTHOR_DATE
  GIT_COMMITTER_NAME
  GIT_COMMITTER_EMAIL
  GIT_COMMITTER_DATE
  GIT_EDITOR
  GIT_CONFIG_PARAMETERS
  GIT_CONFIG_COUNT
)
  unset(ENV{${name}})
endforeach()
file(
  WRITE "${SCRATCH}/gitconfig"
  "[user]\n\tname = Tester\n\temail = tester@example.com\n"
  "[init]\n\tdefaultBranch = main\n[core]\n\tautocrlf = false\n"
)

# The editor keeps its settings (panes, toolbar, line numbers) in this file
# instead of the user's; `contains ../settings.ini <text>` looks into it.
set(
  command
  "${CMAKE_COMMAND}"
  -E
  env
  "WFC_EDITOR_SETTINGS=${SCRATCH}/settings.ini"
  "GIT_CONFIG_GLOBAL=${SCRATCH}/gitconfig"
  "GIT_CONFIG_NOSYSTEM=1"
  "GIT_CEILING_DIRECTORIES=${SCRATCH}"
  "${WFC}"
  "${EDITOR}"
  --gui
  --ui-script
)
set(arguments "")
if(NOT project STREQUAL "")
  set(arguments -- "${project}")
endif()
set(printed "")
foreach(part IN ITEMS ${earlier} "${SCRATCH}/case.ui")
  execute_process(
    ${helper}
    COMMAND ${command} "${part}" ${arguments}
    TIMEOUT 900
    OUTPUT_VARIABLE output
    ERROR_VARIABLE errors
    RESULT_VARIABLE result
  )
  string(APPEND printed "${output}")
  if(NOT result STREQUAL "0")
    message(FATAL_ERROR "the editor exited with ${result}: ${printed}${errors}")
  endif()
endforeach()

# What the script read, with the work folder as @WORK@.
string(REPLACE "\r\n" "\n" printed "${printed}")
string(REPLACE "${native_work}" "@WORK@" printed "${printed}")
string(REPLACE "${work}" "@WORK@" printed "${printed}")
set(actual "${printed}")

foreach(check IN LISTS checks)
  if(check MATCHES "^exists (.+)$")
    if(EXISTS "${work}/${CMAKE_MATCH_1}")
      string(APPEND actual "\nexists ${CMAKE_MATCH_1}")
    else()
      string(APPEND actual "\nnot made: ${CMAKE_MATCH_1}")
    endif()
  elseif(check MATCHES "^missing (.+)$")
    if(EXISTS "${work}/${CMAKE_MATCH_1}")
      string(APPEND actual "\nmade: ${CMAKE_MATCH_1}")
    else()
      string(APPEND actual "\nmissing ${CMAKE_MATCH_1}")
    endif()
  elseif(check MATCHES "^contains ([^ ]+) (.+)$")
    set(name "${CMAKE_MATCH_1}")
    set(wanted "${CMAKE_MATCH_2}")
    set(text "")
    if(EXISTS "${work}/${name}")
      file(READ "${work}/${name}" text)
    endif()
    string(FIND "${text}" "${wanted}" at)
    if(at LESS 0)
      string(APPEND actual "\n${name} lacks: ${wanted}")
    else()
      string(APPEND actual "\n${check}")
    endif()
  elseif(check MATCHES "^lines ([^ ]+) ([0-9]+)$")
    set(name "${CMAKE_MATCH_1}")
    set(count 0)
    if(EXISTS "${work}/${name}")
      # (What file(STRINGS) makes of a blank line depends on the CMake.)
      file(READ "${work}/${name}" held HEX)
      string(REGEX REPLACE "(..)" "\\1 " held "${held}")
      string(REGEX MATCHALL "0a" held "${held}")
      list(LENGTH held count)
    endif()
    string(APPEND actual "\nlines ${name} ${count}")
  elseif(check MATCHES "^gone (.+)$")
    set(title "${CMAKE_MATCH_1}")
    execute_process(
      COMMAND tasklist /FI "WINDOWTITLE eq ${title}"
      OUTPUT_VARIABLE tasks
      ERROR_VARIABLE tasks
    )
    if(tasks MATCHES "\\.exe")
      string(APPEND actual "\nstill running: ${title}")
      execute_process(
        COMMAND taskkill /F /FI "WINDOWTITLE eq ${title}"
        OUTPUT_QUIET
        ERROR_QUIET
      )
    else()
      string(APPEND actual "\ngone ${title}")
    endif()
  elseif(check MATCHES "^ended (.+)$")
    # (PowerShell's own command line has the text too.)
    set(text "${CMAKE_MATCH_1}")
    set(query "@(Get-CimInstance Win32_Process | Where-Object {")
    string(APPEND query " $_.CommandLine -like '*${text}*' -and")
    string(APPEND query " $_.ProcessId -ne $PID }).Count")
    execute_process(
      COMMAND powershell -NoProfile -Command "${query}"
      OUTPUT_VARIABLE left
      ERROR_VARIABLE left
      OUTPUT_STRIP_TRAILING_WHITESPACE
    )
    if(left STREQUAL "0")
      string(APPEND actual "\nended ${text}")
    else()
      string(APPEND actual "\nstill running: ${text} (${left})")
    endif()
  endif()
endforeach()

if(DEFINED ACTUAL)
  file(WRITE "${ACTUAL}" "${actual}")
endif()
file(READ "${EXPECTED}" expected)
string(REPLACE "\r\n" "\n" expected "${expected}")
string(STRIP "${actual}" actual)
string(STRIP "${expected}" expected)
if(NOT actual STREQUAL expected)
  message(
    FATAL_ERROR
    "output mismatch\n--- expected ---\n${expected}\n--- actual ---\n${actual}"
  )
endif()
