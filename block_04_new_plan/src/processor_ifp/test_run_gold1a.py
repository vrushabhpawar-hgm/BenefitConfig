import sys
from pathlib import Path
PROJECT_ROOT = Path(r"C:\Users\HP\Downloads\modular_pipeline\modular_pipeline")
sys.path.insert(0, str(PROJECT_ROOT))
sys.path.insert(0, str(PROJECT_ROOT / "src"))

from src.processor_ifp.grid_generation_agent import HarborHealthGridGeneratorAgent

agent = HarborHealthGridGeneratorAgent()
print("Starting generation for Gold_1A...")
agent.generate_grid_for_plan('Gold_1A', 'Harbor Health Gold 1A', r'C:\Users\HP\Downloads\IFP101.xls')
print("Gold_1A generation completed.")
