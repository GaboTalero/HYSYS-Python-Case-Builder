import win32com.client
from pathlib import Path

from project_paths import HYSYS_WORKDIR, get_case_path

new_file_name = "Test4.hsc"
new_file_path = get_case_path(new_file_name)


# Ensure folder exists
Path(HYSYS_WORKDIR).mkdir(parents=True, exist_ok=True)

# Start or connect to Aspen HYSYS
try:
    HyApp = win32com.client.GetActiveObject("HYSYS.Application")  # Attach to an existing instance
    print("Connected to an existing HYSYS session.")
except Exception:
    HyApp = win32com.client.Dispatch("HYSYS.Application")  # Start a new instance
    print("Started a new HYSYS session.")


HyApp.Visible = True  # Make it visible


# === CHECK IF FILE EXISTS ===
if Path(new_file_path).exists():
    print(f"Opening existing HYSYS file: {new_file_path}")
    HyCase = HyApp.SimulationCases.Open(new_file_path)
else:
    print(f"Creating new HYSYS file: {new_file_path}")
    HyCase = HyApp.SimulationCases.Add()
    HyCase.SaveAs(new_file_path)

HyCase.Visible = True

# === ACCESS BASIS MANAGER ===
basis_manager = HyCase.BasisManager

# === ACCESS FLUID PACKAGES ===
fluid_packages = basis_manager.FluidPackages

fluid_package = fluid_packages.Item(0) if fluid_packages.Count > 0 else fluid_packages.Add()
print(fluid_package.PropertyPackageName)
#print(dir(fluid_package.PropertyPackageName))

components_list = fluid_package.Components
print(components_list.Count)

#HyApp = win32.Dispatch('HYSYS.Application')
#HyCase = HyApp.SimulationCases.Open(hyFilePath)
flowsheet = HyCase.Flowsheet
unit_operations = flowsheet.Operations
material_streams = HyCase.Flowsheet.MaterialStreams
energy_streams  = HyCase.Flowsheet.EnergyStreams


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

# === SET COMPOSITION OF "Oxygen Inlet" TO PURE OXYGEN ===
try:
    # Retrieve the Oxygen Inlet stream
    oxygen_inlet = material_streams.Item("Oxygen Inlet")

    # Define composition as pure oxygen
    composition = (1.0,)  # Tuple with one value
    oxygen_inlet.ComponentMolarFractionValue = composition  # Assign the composition

    print(f"Set composition of '{oxygen_inlet.Name}' to pure Oxygen (Molar Fraction = 1.0).")

except Exception as e:
    print(f"Error setting composition for 'Oxygen Inlet': {e}")


# === SET PRESSURE AND MASS FLOW OF "Oxygen Inlet" ===
try:
    # Retrieve the Oxygen Inlet stream
    oxygen_inlet = material_streams.Item("Oxygen Inlet")

    # Set Pressure to 101 kPa
    oxygen_inlet.PressureValue = 101  # kPa
    print(f"Set pressure of '{oxygen_inlet.Name}' to 101 kPa.")

    # Set Mass Flow to 1 kg/h
    oxygen_inlet.MassFlowValue = 1 /3600  # kg/h
    print(f"Set mass flow of '{oxygen_inlet.Name}' to 1 kg/h.")

except Exception as e:
    print(f"Error setting pressure and mass flow for 'Oxygen Inlet': {e}")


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



# === CHECK IF ENERGY STREAM "QF_1" EXISTS ===
energy_stream_name = "QF_1"
try:
    energy_stream = energy_streams.Item(energy_stream_name)
    print(f"Energy stream '{energy_stream_name}' already exists.")
except Exception:
    # Create a new energy stream
    energy_stream = energy_streams.Add(energy_stream_name)
    print(f"Created new energy stream: {energy_stream_name}")


# Attach the energy stream to the heater if not already assigned
try:
    heater.EnergyStreamVar = energy_stream
    print(f"Assigned energy stream '{energy_stream.Name}' to heater '{heater.Name}'.")
except Exception:
    print(f"Energy stream '{energy_stream.Name}' is already assigned to heater '{heater.Name}'.")


# === SET PRESSURE DROP FOR HEATER "E-104" ===
heater_name = "E-104"

try:
    heater = flowsheet.Operations.Item(heater_name)
    print(f"Heater '{heater_name}' found in the flowsheet.")

    # Try retrieving PressureDropValue
    try:
        current_pd = heater.PressureDropValue
    except Exception:
        print("PressureDropValue attribute not found. Initializing to 0 kPa.")
        heater.PressureDropValue = 0
        current_pd = 0

    print(f"Current Pressure Drop: {current_pd} kPa")

except Exception as e:
    print(f"Error: Heater '{heater_name}' not found or unable to set pressure drop. {e}")


# === SAVE THE HYSYS CASE ===
print("\nProcess completed successfully.")


# === SAVE AND CLOSE HYSYS CASE ===
print("Saving HYSYS file...")
HyCase.Save()
print("File saved successfully.")

# Close HYSYS
print("Closing HYSYS...")
HyCase.Close()
HyApp.Quit()
print("HYSYS closed.")
