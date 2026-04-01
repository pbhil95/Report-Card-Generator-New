import PyInstaller.__main__
import os

# Define the data separator based on the OS (; for Windows, : for Mac/Linux)
data_sep = os.pathsep

# Define the PyInstaller arguments as a list of strings
build_args = [
    r'python\gui_report_card_ix.py',             # Main script entry point
    '--onedir',                                  # Create a single folder bundle
    '--windowed',                                # Disable console window (GUI mode)
    '--name=ReportCard_IX',                      # Name of the output executable/folder
    f'--add-data=templates{data_sep}templates',  # Include templates directory
    '--hidden-import=pandas',
    '--hidden-import=openpyxl',
    '--hidden-import=jinja2',
    '--hidden-import=create_primary_template_ix',
    '--hidden-import=create_complete_data_ix',
    '--hidden-import=generate_report_card_ix',
    '--clean',                                   # Clean PyInstaller cache and remove temporary files before building
    '-y'                                         # Automatically overwrite existing build/dist folders without asking
]

print("Starting PyInstaller build process...")

# Run PyInstaller
PyInstaller.__main__.run(build_args)

print("\nBuild complete! Check the 'dist' folder for your application.")