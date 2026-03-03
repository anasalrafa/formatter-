import pandas as pd
from attendance_processor import AttendanceProcessor

# Load and test
processor = AttendanceProcessor()

# Change this to your actual file path
file_path = "data.xlsx"  # Put your actual file name here

# Load the file
success, message = processor.load_excel(file_path)
print(f"Load result: {success}, {message}")

if success:
    print("\n✓ File loaded successfully!")
    print(f"\nColumns in file: {list(processor.raw_data.columns)}")
    print(f"\nFirst few rows:\n{processor.raw_data.head()}")
    print(f"\nData types:\n{processor.raw_data.dtypes}")
    
    # Try to process
    print("\n--- Attempting to process ---")
    try:
        success, message = processor.process_attendance()
        print(f"Process result: {success}, {message}")
    except Exception as e:
        print(f"Error during processing: {e}")
        import traceback
        traceback.print_exc()