'''
                            Test 1 for the
                    Aspen HYSYS - Python interface
                    for spreadsheets connection

Author: Edgar Ivan Sanchez Medina
Email: sanchez@mpi-magdeburg.mpg.de
-------------------------------------------------------------------------------
Date:   05/01/2020

This is a test file for the Aspen HYSYS - Python connection using a flowsheet
with multiple units.
'''
from HYSYS_python_spreadsheets_creator import Aspen_connection
import numpy as np
import matplotlib.pyplot as plt
import time

from project_paths import get_case_path


new_file_name = "Test1.hsc"
file_path = get_case_path(new_file_name)

# Call the Aspen_connection function with empty spreadsheets and unit operations
hysys_instance = Aspen_connection(file_path, (), ())

# Extract the HYSYS Case
hysys_case = hysys_instance.HyCase  # Correctly define hysys_case

# Access the flowsheet
flowsheet = hysys_case.Flowsheet

# Access the Basis Manager
basis_manager = hysys_instance.HyCase.BasisManager

# Retrieve the Fluid Package
fluid_package = basis_manager.FluidPackages.Item(0)  # Assuming the first Fluid Package

# Check if there is a Reaction Package
if fluid_package.ReactionPackage is not None:
    try:
        # Check if there are any reaction sets
        reaction_sets = fluid_package.ReactionPackage.ReactionSets
        if reaction_sets.Count > 0:
            # Access the first Reaction Set
            reaction_set = reaction_sets.Item(0)

            # Check if there are any active reactions
            if reaction_set.ActiveReactions.Count > 0:
                reaction = reaction_set.ActiveReactions.Item(0)

                # Modify Forward Activation Energy
                reaction.ForwardActivationEnergy = 5

                # Print the reaction package name, active reaction name, and the updated value
                print(f"Reaction Package: {reaction_set.Name} | "
                    f"Active Reaction: {reaction.Name} | "
                    f"Forward Activation Energy: {reaction.ForwardActivationEnergy}")

            else:
                print("No active reactions found in the reaction set.")
        else:
            print("No reaction sets found in the reaction package.")

    except Exception as e:
        print(f"Error accessing reaction package: {e}")
else:
    print("No reaction package is assigned to the fluid package.")


# === LIST EXISTING UNIT OPERATIONS ===
unit_operations = flowsheet.Operations
print("\nUnit Operations in the HYSYS case:")
existing_units = []
for i in range(unit_operations.Count):
    unit = unit_operations.Item(i)
    existing_units.append(unit.Name.lower())  # Store names in lowercase for case-insensitive comparison
    print(f"- {unit.Name} ({unit.TypeName})")  # Prints name and type of each unit

# === CREATE HEATER "E-103" IF IT DOES NOT EXIST ===
heater_name = "E-104"
heater_type = "heaterop"  # Correct type based on existing units

if heater_name.lower() in existing_units:
    print(f"\nHeater '{heater_name}' already exists in the flowsheet.")
    heater = unit_operations.Item(heater_name)  # Retrieve existing heater
else:
    heater = flowsheet.Operations.Add(heater_name, heater_type)
    print(f"\nCreated new heater: {heater_name} ({heater_type})")

# === RETRIEVE OR CREATE STREAMS ===
material_streams = hysys_instance.MaterialStreams

try:
    oxygen_inlet = flowsheet.MaterialStreams.Item("Oxygen Inlet")
    oxygen_out = flowsheet.MaterialStreams.Item("Oxygen Out")
    print("Streams already exist. Retrieved existing streams.")
except Exception:
    oxygen_inlet = flowsheet.MaterialStreams.Add("Oxygen Inlet")
    oxygen_out = flowsheet.MaterialStreams.Add("Oxygen Out")
    print("Created new oxygen streams.")

# === MODIFY TEMPERATURE OF "Oxygen Inlet" ===
stream_name = "Oxygen Inlet"
try:
    # Retrieve the stream
    oxygen_inlet = material_streams.Item(stream_name)

    # Get current temperature
    current_temp = oxygen_inlet.Temperature.GetValue("C")
    print(f"Current Temperature of '{stream_name}': {current_temp} Â°C")

    # Set new temperature to 25Â°C
    oxygen_inlet.Temperature.SetValue(25, "C")
    print(f"Updated Temperature of '{stream_name}': {oxygen_inlet.Temperature.GetValue('C')} Â°C")

except Exception as e:
    print(f"Error modifying '{stream_name}': {e}")

# === MODIFY TEMPERATURE OF "Oxygen Out" ===
stream_name = "Oxygen Out"
try:
    # Retrieve the stream
    oxygen_out = material_streams.Item(stream_name)

    # Get current temperature
    current_temp = oxygen_out.Temperature.GetValue("C")
    print(f"Current Temperature of '{stream_name}': {current_temp} Â°C")

    # Set new outlet temperature to 555Â°C
    oxygen_out.Temperature.SetValue(555, "C")
    print(f"Updated Temperature of '{stream_name}': {oxygen_out.Temperature.GetValue('C')} Â°C")

except Exception as e:
    print(f"Error modifying '{stream_name}': {e}")

# === CHECK AND ASSIGN STREAMS TO HEATER IF NOT ALREADY SET ===
attached_feeds = heater.AttachedFeeds
attached_products = heater.AttachedProducts

feed_attached = attached_feeds.Count > 0
product_attached = attached_products.Count > 0

if not feed_attached:
    heater.FeedStreamVar = oxygen_inlet
    print(f"Assigned '{oxygen_inlet.Name}' as FeedStream to heater '{heater.Name}'.")

if not product_attached:
    heater.ProductStreamVar = oxygen_out
    print(f"Assigned '{oxygen_out.Name}' as ProductStream to heater '{heater.Name}'.")

# List attached feed streams
print(f"\nFeed Streams attached to '{heater.Name}':")
for i in range(attached_feeds.Count):
    feed_stream = attached_feeds.Item(i)
    print(f"- {feed_stream.Name}")

# List attached product streams
print(f"Product Streams attached to '{heater.Name}':")
for i in range(attached_products.Count):
    product_stream = attached_products.Item(i)
    print(f"- {product_stream.Name}")



# === SAVE THE HYSYS CASE ===
print("\nProcess completed successfully.")
