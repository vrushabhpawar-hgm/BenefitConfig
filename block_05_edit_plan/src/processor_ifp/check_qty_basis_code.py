import openpyxl

# Check skeleton in grid_generation_agent.py
agent_file = 'src/processor_ifp/grid_generation_agent.py'
with open(agent_file, 'r', encoding='utf-8') as f:
    text = f.read()

# Check where Quantity Basis is assigned in grid_generation_agent.py
for line_no, line in enumerate(text.splitlines(), 1):
    if 'quantity basis' in line.lower() or 'system order' in line.lower():
        print(f'{line_no:4d}: {line.strip()}')
