from pathlib import Path
import time  # Added time for delay
import win32com.client

from project_paths import get_case_path

new_file_name = "Test4.hsc"
new_file_path = get_case_path(new_file_name)

# Connect to Aspen HYSYS
try:
    HyApp = win32com.client.GetActiveObject("HYSYS.Application")
    print("Connected to an existing HYSYS session.")
except Exception:
    HyApp = win32com.client.Dispatch("HYSYS.Application")
    print("Started a new HYSYS session.")

HyApp.Visible = True

# Open or create HYSYS case
if Path(new_file_path).exists():
    print(f"Opening existing HYSYS file: {new_file_path}")
    HyCase = HyApp.SimulationCases.Open(new_file_path)
else:
    print(f"Creating new HYSYS file: {new_file_path}")
    HyCase = HyApp.SimulationCases.Add()
    HyCase.SaveAs(new_file_path)

HyCase.Visible = True
flowsheet = HyCase.Flowsheet
unit_operations = flowsheet.Operations
material_streams = flowsheet.MaterialStreams
energy_streams = flowsheet.EnergyStreams

# === Create Input Stream ===
try:
    Oxygen_in = material_streams.Item("Oxygen_in")
    print("Oxygen_in stream already exists.")
except:
    Oxygen_in = material_streams.Add("Oxygen_in")
    Oxygen_in.TemperatureValue = 20  # Â°C
    Oxygen_in.PressureValue = 101  # kPa
    Oxygen_in.MassFlowValue = 1 / 3600  # kg/s
    Oxygen_in.ComponentMolarFractionValue = (1.0,)  # 100% Oxygen
time.sleep(0.15)  # Delay after creating Oxygen_in


def create_heat_exchanger(name, inlet_stream, outlet_stream, energy_stream, deltaT):
    """Creates a heater in HYSYS, assigns energy flow, sets temperature increase, and defines pressure drop."""
    try:
        hx = unit_operations.Item(name)
        print(f"{name} already exists.")
    except:
        hx = flowsheet.Operations.Add(name, "HeaterOp")
        print(f"Created {name}")

    time.sleep(0.15)  # Delay after creating heat exchanger

    # Attach streams
    hx.FeedStreamVar = inlet_stream
    hx.ProductStreamVar = outlet_stream
    time.sleep(0.15)  # Delay after attaching streams

    # Create or retrieve energy stream
    try:
        energy = energy_streams.Item(energy_stream)
        print(f"Energy stream {energy_stream} already exists.")
    except:
        energy = energy_streams.Add(energy_stream)
        print(f"Created energy stream: {energy_stream}")

    hx.EnergyStreamVar = energy  # Assign energy stream
    time.sleep(0.15)  # Delay after setting energy stream

    # Update outlet temperature
    outlet_stream.TemperatureValue = inlet_stream.TemperatureValue + deltaT  # Increase by 50Â°C

    # Set Pressure Drop to 0 kPa
    try:
        hx.PressureDropValue = 0
        print(f"Set pressure drop for {name} to 0 kPa.")
    except Exception:
        print(f"Could not set pressure drop for {name}.")

    time.sleep(0.15)  # Delay after setting pressure drop

    return hx


# === Create Heat Exchangers and Streams ===
# EX1 â†’ EX2
EX1_out = material_streams.Add("EX1_out")
time.sleep(0.15)
EX1 = create_heat_exchanger("EX1", Oxygen_in, EX1_out, "Q_EX1", 50)

EX2_out = material_streams.Add("EX2_out")
time.sleep(0.15)
EX2 = create_heat_exchanger("EX2", EX1_out, EX2_out, "Q_EX2", 50)

# === Create Tee Splitter After EX2 ===
try:
    Splitter = unit_operations.Item("TEE-EX2")
    print("TEE-EX2 already exists.")
except:
    Splitter = flowsheet.Operations.Add("TEE-EX2", "TeeOp")  # Use "TeeOp"
    print("Created TEE-EX2.")

time.sleep(0.15)  # Delay after creating Tee

# Attach EX2_out to Splitter
Splitter.FeedStreamVar = EX2_out  # Correct way to assign the feed stream
time.sleep(0.15)  # Delay after attaching feed stream

# === Properly Create and Retrieve Splitter Output Streams ===
# First, create material streams
Split1 = material_streams.Add("Split1")
Split2 = material_streams.Add("Split2")
time.sleep(0.15)

# Then, add them to the splitter
Splitter.Products.Add("Split1")
Splitter.Products.Add("Split2")
time.sleep(0.15)  # Delay after adding splitter products

# Assign mass split (50% each)
Split1.MassFlowValue = EX2_out.MassFlowValue * 0.5
#Split2.MassFlowValue = EX2_out.MassFlowValue * 0.5
time.sleep(0.15)  # Delay after setting mass flow split

# EX3 â†’ EX4 (Series)
EX3_out = material_streams.Add("EX3_out")
time.sleep(0.15)
EX3 = create_heat_exchanger("EX3", Split1, EX3_out, "Q_EX3", 50)

EX4_out = material_streams.Add("EX4_out")
time.sleep(0.15)
EX4 = create_heat_exchanger("EX4", EX3_out, EX4_out, "Q_EX4", 50)

# EX5 (Parallel)
EX5_out = material_streams.Add("EX5_out")
time.sleep(0.15)
EX5 = create_heat_exchanger("EX5", Split2, EX5_out, "Q_EX5", 50)
