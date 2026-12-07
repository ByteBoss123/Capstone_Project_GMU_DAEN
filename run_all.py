import subprocess

print("Running data extractor...")
subprocess.run(["py", "data_extractor.py"])

print("Running demand predictor...")
subprocess.run(["py", "demand_predictor.py"])

print("Running crush calculator...")
subprocess.run(["py", "crush.py"])

print("All steps completed.")