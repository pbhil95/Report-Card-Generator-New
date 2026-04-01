import PyInstaller.__main__
import os

# Define the data separator based on the OS (; for Windows, : for Mac/Linux)
data_sep = os.pathsep

# Define the PyInstaller arguments as a list of strings
build_args = [
    r'python\gui_report_card.py',                # Main script entry point
    '--onedir',                                  # Create a single folder bundle
    '--windowed',                                # Disable console window (GUI mode)
    '--name=VI-VIII',                 # Name of the output executable/folder
    f'--add-data=templates{data_sep}templates',  # Include templates directory
    '--hidden-import=pandas',
    '--hidden-import=openpyxl',
    '--hidden-import=jinja2',
    '--hidden-import=create_primary_template',   # Updated hidden import
    '--hidden-import=create_complete_data',      # Updated hidden import
    '--hidden-import=generate_report_card',      # Updated hidden import
    '--clean',                                   # Clean PyInstaller cache
    '-y'                                         # Automatically overwrite existing builds
]

print("Starting PyInstaller build process for ReportCard VI-VIII...")

# Run PyInstaller
PyInstaller.__main__.run(build_args)

print("\nBuild complete! Check the 'dist' folder for your application.")
