cmake_minimum_required(VERSION 3.10)
project(MRAL)
#Multivariate
#Regression
#Analysis
#Lab

add_definitions(-DNO_FONT_AWESOME)

# C++17
set(CMAKE_CXX_STANDARD 17)

# raylib
find_package(raylib REQUIRED)

include_directories(
    .
    libs/imgui
    libs/implot
    libs/rlImGui
    libs/tinyfiledialogs
    
    libs/eigen
    libs/boost
)

set(SOURCES
    main.cpp
    # ImGui
    libs/imgui/imgui.cpp
    libs/imgui/imgui_draw.cpp
    libs/imgui/imgui_widgets.cpp
    libs/imgui/imgui_tables.cpp
    # ImPlot
    libs/implot/implot.cpp
    libs/implot/implot_items.cpp
    # rlImGui
    libs/rlImGui/rlImGui.cpp
    # tinyfiledialogs
    libs/tinyfiledialogs/tinyfiledialogs.c
)

add_executable(${PROJECT_NAME} ${SOURCES})

add_subdirectory(libs/OpenXLSX)
target_link_libraries(${PROJECT_NAME} PRIVATE OpenXLSX::OpenXLSX)

target_link_libraries(${PROJECT_NAME} PRIVATE raylib m dl pthread)
