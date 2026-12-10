import sys
import time
from pathlib import Path

PROJECT_ROOT = Path(r"C:\Users\HP\Downloads\modular_pipeline\modular_pipeline")
sys.path.insert(0, str(PROJECT_ROOT))
sys.path.insert(0, str(PROJECT_ROOT / "src"))

from src.processor_ifp.grid_generation_agent import HarborHealthGridGeneratorAgent

agent = HarborHealthGridGeneratorAgent()
t0 = time.time()
print("Starting generation for Gold 1AS...")
agent.generate_grid_for_plan('Gold_1AS', 'Harbor Health Gold 1AS', r'C:\Users\HP\Downloads\IFP401.xlsx')
print(f"Completed Gold 1AS in {time.time()-t0:.1f}s.")
