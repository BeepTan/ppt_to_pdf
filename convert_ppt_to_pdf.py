import os
import comtypes.client

def convert_pptx_to_pdf(folder_path):
    # Absolute path is required for PowerPoint COM
    folder_path = os.path.abspath(folder_path)
    
    # Initialize PowerPoint application
    powerpoint = comtypes.client.CreateObject("Powerpoint.Application")
    # Keep it invisible (0) or visible (1)
    powerpoint.Visible = 0 

    try:
        for filename in os.listdir(folder_path):
            if filename.endswith(".pptx") or filename.endswith(".ppt"):
                input_path = os.path.join(folder_path, filename)
                # Define output path (changing extension to .pdf)
                output_filename = os.path.splitext(filename)[0] + ".pdf"
                output_path = os.path.join(folder_path, output_filename)

                print(f"Converting: {filename}...")

                # Open the presentation
                presentation = powerpoint.Presentations.Open(input_path)
                
                # SaveAs PDF (File format constant for PDF is 32)
                presentation.SaveAs(output_path, 32)
                
                # Close the presentation
                presentation.Close()
                
        print("Conversion completed successfully.")

    except Exception as e:
        print(f"An error occurred: {e}")

    finally:
        # Ensure PowerPoint quits even if an error occurs
        powerpoint.Quit()

# Usage
folder_to_process = "./"
convert_pptx_to_pdf(folder_to_process)
