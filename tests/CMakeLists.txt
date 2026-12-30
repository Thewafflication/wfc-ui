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
  PROPERTIES
    LABELS "integration;editor;gui"
    RESOURCE_LOCK desktop
    TIMEOUT 300
)
