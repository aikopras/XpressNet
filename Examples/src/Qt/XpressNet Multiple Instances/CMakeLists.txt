# XpressNetQt example XpressNet Multiple Instances (version 2.0, November 2026)
# Build (see Examples-Linux.md / Examples-Windows.md):  cmake -S . -B build  &&  cmake --build build  &&  "./build/XpressNet Multiple Instances"
# Requires Qt 6 (Widgets, Network, SerialPort) and a C++17 compiler.
# The forms FrmExtendedTest and FrmZ21Test are copies of the examples XpressNet Test and Z21 Basic Test

cmake_minimum_required(VERSION 3.16)
project(MultipleInstanceTest VERSION 2.0 LANGUAGES CXX)

set(CMAKE_CXX_STANDARD 17)
set(CMAKE_CXX_STANDARD_REQUIRED ON)
set(CMAKE_AUTOMOC ON)
set(CMAKE_AUTOUIC ON)
set(CMAKE_INCLUDE_CURRENT_DIR ON)                 # The generated ui_*.h includes Led.h

find_package(Qt6 REQUIRED COMPONENTS Widgets)

# The library. Not needed if this example is built from Examples/src/Qt/CMakeLists.txt (the library is then built there)
if(NOT TARGET XpressNetQt)
  add_subdirectory(../../../../Library/src/Qt/XpressNetQt XpressNetQt)
endif()

add_executable(MultipleInstanceTest WIN32 MACOSX_BUNDLE
  main.cpp
  FontSizes.h
  LogSettings.h
  LogSettings.cpp
  FrmStart.h
  FrmStart.cpp
  FrmStart.ui
  FrmExtendedTest.h
  FrmExtendedTest.cpp
  FrmExtendedTest.ui
  FrmZ21Test.h
  FrmZ21Test.cpp
  FrmZ21Test.ui
  Led.h
  Led.cpp
)

target_link_libraries(MultipleInstanceTest PRIVATE Qt6::Widgets XpressNetQt)
# The name of the program, the same as in the other versions (VB6, .NET, macOS)
set_target_properties(MultipleInstanceTest PROPERTIES OUTPUT_NAME "XpressNet Multiple Instances")

# macOS: the icon (of the Xcode version) and the properties of the application bundle. The identifier differs from that
# of the Xcode version, so that both versions can be installed on the same Mac
if(APPLE)
  set(ICON_FILE ${CMAKE_CURRENT_SOURCE_DIR}/resources/XpressNet-Multiple-Instances.icns)
  target_sources(MultipleInstanceTest PRIVATE ${ICON_FILE})
  set_source_files_properties(${ICON_FILE} PROPERTIES MACOSX_PACKAGE_LOCATION Resources)
  set_target_properties(MultipleInstanceTest PROPERTIES
    MACOSX_BUNDLE_INFO_PLIST ${CMAKE_CURRENT_SOURCE_DIR}/resources/Info.plist.in
    MACOSX_BUNDLE_ICON_FILE XpressNet-Multiple-Instances.icns
    MACOSX_BUNDLE_GUI_IDENTIFIER AikoPras.XpressNet-Multiple-Instances-Qt
    MACOSX_BUNDLE_BUNDLE_NAME "XpressNet Multiple Instances"
    MACOSX_BUNDLE_SHORT_VERSION_STRING ${PROJECT_VERSION}
    MACOSX_BUNDLE_BUNDLE_VERSION ${PROJECT_VERSION}
    MACOSX_BUNDLE_COPYRIGHT "Copyright © 2026 Aiko Pras"
  )
endif()
