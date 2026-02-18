"""
Runtime hook for pandas to ensure all dependencies are loaded correctly.
This file will be included in the PyInstaller bundle and executed before pandas is imported.
"""
import os
import sys
import ctypes
from pathlib import Path

def load_pandas_dlls():
    """
    Ensure all pandas DLLs are loaded correctly.
    This is particularly important for pandas._libs.window.aggregations.
    """
    # Get the directory where the executable is located
    base_dir = Path(sys._MEIPASS) if hasattr(sys, '_MEIPASS') else Path(os.path.dirname(os.path.abspath(__file__)))
    
    # Look for DLLs in the PyInstaller temp directory
    dll_paths = list(base_dir.glob('*.dll'))
    
    # Try to load each DLL explicitly
    for dll_path in dll_paths:
        try:
            ctypes.CDLL(str(dll_path))
            print(f"Successfully loaded: {dll_path.name}")
        except Exception as e:
            print(f"Failed to load {dll_path.name}: {e}")

# Call the function to load DLLs
load_pandas_dlls()