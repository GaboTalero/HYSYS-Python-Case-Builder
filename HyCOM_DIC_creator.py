import win32com.client
import os

# Define the output file path
output_file = "hysys_flowsheet_attributes.txt"


def explore_object(obj, path="", depth=3, visited=set(), file=None):
    """ Recursively explore an object's attributes up to a defined depth and save results to a file. """
    if depth == 0 or id(obj) in visited:  # Avoid infinite loops
        return
    visited.add(id(obj))  # Track visited objects

    try:
        attributes = dir(obj)
    except Exception:
        return

    for attr in attributes:
        try:
            value = getattr(obj, attr)
            entry = f"{path}.{attr} -> {type(value)}\n"
            print(entry.strip())  # Print to console for monitoring
            file.write(entry)  # Save to file

            # Recurse if the attribute is an object with further attributes
            if hasattr(value, "__dict__") or isinstance(value, (list, tuple, dict)):
                explore_object(value, path=f"{path}.{attr}", depth=depth - 1, visited=visited, file=file)
        except Exception:
            pass  # Ignore attributes that cannot be accessed


# Initialize HYSYS COM object
try:
    HyApp = win32com.client.GetActiveObject("HYSYS.Application")  # Attach to an existing instance
    print("Connected to an existing HYSYS session.")
except Exception:
    HyApp = win32com.client.Dispatch("HYSYS.Application")  # Start a new instance
    print("Started a new HYSYS session.")

HyApp.Visible = True  # Ensure it's visible

# Open a new or existing simulation case
HyCase = HyApp.SimulationCases.Add()
HyCase.Visible = True

# Open the output file to save results
with open(output_file, "w", encoding="utf-8") as file:
    file.write("### HYSYS Flowsheet Attributes and Methods Dictionary ###\n\n")
    explore_object(HyCase.Flowsheet, path="HyCase.Flowsheet", depth=4, file=file)

print(f"\nExploration completed. Results saved in '{output_file}'.")
