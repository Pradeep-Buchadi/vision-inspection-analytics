import PyInstaller.__main__
import customtkinter
import os
import sys

# Get customtkinter path to include its data files
ctk_path = os.path.dirname(customtkinter.__file__)

# Define separator for --add-data (semicolon for Windows)
sep = ';' if sys.platform.startswith('win') else ':'

print(f"Building executable with customtkinter from: {ctk_path}")

PyInstaller.__main__.run([
    'xml_to_excel_converter.py',      # Your script
    '--name=ARGUS_Data_Analyzer',     # Name of the exe
    '--noconsole',                    # Don't show terminal window
    '--onefile',                      # Bundle everything into one file
    '--windowed',                     # Windows GUI mode
    f'--add-data={ctk_path}{sep}customtkinter',  # Include ctk assets
    '--clean',                        # Clean cache
    '--log-level=INFO'
])
