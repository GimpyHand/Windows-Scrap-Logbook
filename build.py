import os
import sys
import subprocess
import shutil
import argparse
from pathlib import Path

def main():
    """
    Build script to package the Aerospace Scrap Logbook application using PyInstaller.
    Creates a Windows executable with no console window.
    
    This script includes special handling for pandas dependencies to prevent DLL loading errors:
    - Adds specific hidden imports for pandas modules (especially aggregations)
    - Uses --collect-all to ensure all pandas dependencies are included
    - Includes a runtime hook for pandas to load DLLs correctly
    - Provides an option to use --onedir instead of --onefile (may help with DLL issues)
    
    If you encounter DLL loading errors with other libraries, you may need to add
    similar hidden imports for those libraries.
    """
    # Parse command line arguments
    parser = argparse.ArgumentParser(description='Build the Aerospace Scrap Logbook application')
    parser.add_argument('--onedir', action='store_true', help='Use --onedir instead of --onefile (may help with DLL issues)')
    args = parser.parse_args()
    
    print("Starting build process for Aerospace Scrap Logbook...")
    
    # Check if PyInstaller is installed
    try:
        import PyInstaller
        print(f"PyInstaller version {PyInstaller.__version__} found.")
    except ImportError:
        print("PyInstaller not found. Installing...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", "pyinstaller>=6.0.0"])
        print("PyInstaller installed successfully.")
    
    # Define build parameters
    app_name = "Aerospace_Scrap_Logbook"
    main_script = "main.py"
    icon_file = "Cadorath-Logo.png"  # This will be used if available
    
    # Check if icon file exists
    icon_param = ""
    if os.path.exists(icon_file):
        print(f"Icon file {icon_file} found. Will use as application icon.")
        # Convert PNG to ICO if needed (PyInstaller prefers ICO files for Windows)
        try:
            from PIL import Image
            ico_file = "app_icon.ico"
            if not os.path.exists(ico_file):
                print(f"Converting {icon_file} to {ico_file}...")
                img = Image.open(icon_file)
                img.save(ico_file)
                print(f"Created {ico_file} successfully.")
            icon_param = f"--icon={ico_file}"
        except ImportError:
            print("Pillow not installed. Will use PNG file directly.")
            icon_param = f"--icon={icon_file}"
    else:
        print(f"Warning: Icon file {icon_file} not found. Will use default icon.")
    
    # Print information about the enhanced build process
    print("\nEnhanced build process with special handling for pandas DLL loading issues:")
    print("1. Using a runtime hook to ensure DLLs are loaded correctly")
    print("2. Adding specific hidden imports for pandas C extensions")
    print("3. Using --collect-all for pandas and numpy dependencies")
    print("4. Including binary dependencies explicitly when available")
    
    # Check if the Library/bin directory exists
    bin_dir = os.path.join(sys.prefix, 'Library', 'bin')
    has_bin_dir = os.path.exists(bin_dir)
    if has_bin_dir:
        print(f"Found binary directory: {bin_dir}")
    else:
        print(f"Warning: Binary directory not found: {bin_dir}")
        print("Will continue without explicit binary dependencies.")
    
    # Build the PyInstaller command
    pyinstaller_cmd = [
        "pyinstaller",
        "--name", app_name,
        # Package type will be determined by command line args
        "--windowed",  # No console window
        "--clean",  # Clean PyInstaller cache
        "--noconfirm",  # Overwrite output directory without confirmation
        "--add-data", f"*.png{os.pathsep}.",  # Include all PNG files (including the logo if it exists)
        # Add runtime hook for pandas
        "--runtime-hook", "pandas_hook.py",
        # Add hidden imports for pandas modules to fix DLL loading issues
        "--hidden-import", "pandas._libs.window.aggregations",
        "--hidden-import", "pandas._libs.window",
        "--hidden-import", "pandas.core.window.ewm",
        "--hidden-import", "pandas.core.window",
        "--hidden-import", "pandas._libs.algos",
        "--hidden-import", "pandas._libs.arrays",
        "--hidden-import", "pandas._libs.hashtable",
        "--hidden-import", "pandas._libs.lib",
        "--hidden-import", "pandas._libs.missing",
        "--hidden-import", "pandas._libs.parsers",
        "--hidden-import", "pandas._libs.reduction",
        "--hidden-import", "pandas._libs.tslib",
        "--hidden-import", "pandas._libs.writers",
        # Add collect-all for pandas to ensure all dependencies are included
        "--collect-all", "pandas",
        # Add collect-all for numpy to ensure all dependencies are included
        "--collect-all", "numpy",
        main_script
    ]
    
    # Add binary dependencies explicitly if the directory exists
    if has_bin_dir:
        pyinstaller_cmd.insert(-1, "--add-binary")
        pyinstaller_cmd.insert(-1, f"{bin_dir}\\*.dll{os.pathsep}.")
    
    # Add --onefile or --onedir based on command line args
    if args.onedir:
        pyinstaller_cmd.insert(3, "--onedir")
        print("Using --onedir mode (creates a directory with the executable and dependencies)")
    else:
        pyinstaller_cmd.insert(3, "--onefile")
        print("Using --onefile mode (creates a single executable file)")
    
    # Add icon parameter if available
    if icon_param:
        pyinstaller_cmd.insert(3, icon_param)
    
    # Print the command for reference
    print("Running PyInstaller with the following command:")
    print(" ".join(pyinstaller_cmd))
    
    # Run PyInstaller
    try:
        subprocess.check_call(pyinstaller_cmd)
        print("\nBuild completed successfully!")
        
        # Get the path to the executable
        dist_dir = Path("dist")
        
        if args.onedir:
            # In onedir mode, the executable is in a directory
            exe_dir = dist_dir / app_name
            exe_path = exe_dir / f"{app_name}.exe"
        else:
            # In onefile mode, the executable is directly in the dist directory
            exe_path = dist_dir / f"{app_name}.exe"
        
        if exe_path.exists():
            print(f"\nExecutable created at: {exe_path.absolute()}")
            print("\nYou can now run the application by double-clicking the executable file.")
            
            # Provide additional information about potential issues
            print("\nIf you encounter DLL loading issues when running the executable:")
            print("1. Try running the build script with the --onedir option:")
            print("   python build.py --onedir")
            print("2. Ensure that Microsoft Visual C++ Redistributable is installed on the target system")
            print("3. Check that pandas and its dependencies are correctly installed in your Python environment")
            print("4. If issues persist, consider running the application directly with Python instead of using the executable")
        else:
            print(f"\nError: Expected executable not found at {exe_path.absolute()}")
    
    except subprocess.CalledProcessError as e:
        print(f"\nError during build process: {e}")
        print("\nTroubleshooting suggestions:")
        print("1. Make sure all required packages are installed: pip install -r requirements.txt")
        print("2. Try running the build script with the --onedir option: python build.py --onedir")
        print("3. Check the PyInstaller output above for specific error messages")
        sys.exit(1)

if __name__ == "__main__":
    main()