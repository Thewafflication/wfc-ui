# The tests of the library, for WFC's build, which adds this folder: they need
# its target `wfc` and its runner for programs that print.
set(ui_tests "${CMAKE_CURRENT_SOURCE_DIR}")
add_test(
  NAME TC-EDITOR-dock-tree-unit
  COMMAND
    "${CMAKE_COMMAND}" "-DWFC=$<TARGET_FILE:wfc>"
    "-DINPUT=${ui_tests}/units/DockTree.vbp"
    "-DEXPECTED=${ui_tests}/units/DockTree.expected" -P
    "${WFC_SOURCE_DIR}/tests/corpus/run_corpus_case.cmake"
)
set_tests_properties(
  TC-EDITOR-dock-tree-unit
  PROPERTIES LABELS "integration;editor"
)
# The docking library in a project that is not the editor.
add_test(
  NAME TC-EDITOR-docking-library
  COMMAND
    "${CMAKE_COMMAND}" "-DWFC=$<TARGET_FILE:wfc>"
    "-DEDITOR=${ui_tests}/../example/DockExample.vbp"
    "-DCASE=${ui_tests}/library/docking-library.ui"
    "-DEXPECTED=${ui_tests}/library/docking-library.expected"
    "-DFIXTURES=${ui_tests}/library"
    "-DSCRATCH=${CMAKE_BINARY_DIR}/editor work/docking-library" -P
    "${ui_tests}/run_ui_case.cmake"
)
set_tests_properties(
  TC-EDITOR-docking-library
  PROPERTIES LABELS "integration;editor;gui" RESOURCE_LOCK desktop TIMEOUT 1000
)
# The colors of source code: which text gets which, and that they draw only for
# a change. They need a window.
add_test(
  NAME TC-EDITOR-code-view-unit
  COMMAND
    "${CMAKE_COMMAND}" "-DWFC=$<TARGET_FILE:wfc>"
    "-DEDITOR=${ui_tests}/units/CodeView.vbp"
    "-DCASE=${ui_tests}/units/CodeView.ui"
    "-DEXPECTED=${ui_tests}/units/CodeView.expected"
    "-DFIXTURES=${ui_tests}/library"
    "-DSCRATCH=${CMAKE_BINARY_DIR}/editor work/code-view-unit" -P
    "${ui_tests}/run_ui_case.cmake"
)
set_tests_properties(
  TC-EDITOR-code-view-unit
  PROPERTIES LABELS "integration;editor;gui" RESOURCE_LOCK desktop TIMEOUT 1000
)
# The property grid and the tool palette, each in a window of its own.
foreach(ui_unit IN ITEMS PropertyGrid ToolPalette)
  add_test(
    NAME TC-EDITOR-${ui_unit}-unit
    COMMAND
      "${CMAKE_COMMAND}" "-DWFC=$<TARGET_FILE:wfc>"
      "-DEDITOR=${ui_tests}/units/${ui_unit}.vbp"
      "-DCASE=${ui_tests}/units/${ui_unit}.ui"
      "-DEXPECTED=${ui_tests}/units/${ui_unit}.expected"
      "-DFIXTURES=${ui_tests}/library"
      "-DSCRATCH=${CMAKE_BINARY_DIR}/editor work/${ui_unit}-unit" -P
      "${ui_tests}/run_ui_case.cmake"
  )
  set_tests_properties(
    TC-EDITOR-${ui_unit}-unit
    PROPERTIES
      LABELS "integration;editor;gui"
      RESOURCE_LOCK desktop
      TIMEOUT 1000
  )
endforeach()
