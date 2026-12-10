import sys
from pathlib import Path
PROJECT_ROOT = Path(r"C:\Users\HP\Downloads\modular_pipeline\modular_pipeline")
sys.path.insert(0, str(PROJECT_ROOT))

from src.processor_ifp.grid_generation_agent import HarborHealthGridGeneratorAgent

agent = HarborHealthGridGeneratorAgent()
plans = [
    ('Gold_1A', 'Harbor Health Gold 1A', r'C:\Users\HP\Downloads\IFP101.xls'),
    ('Gold_1AS', 'Harbor Health Gold 1AS', r'C:\Users\HP\Downloads\IFP401.xlsx'),
    ('Silver_4A', 'Harbor Health Silver 4A', r'C:\Users\HP\Downloads\IFP204.xlsx')
]

for code, name, path in plans:
    agent.generate_grid_for_plan(code, name, path)
print("Regenerated all 3 plans with business logic fix.")
