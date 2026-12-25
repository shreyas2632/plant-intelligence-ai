#!/usr/bin/env python3
"""Makes 11_ask/Plant_Intelligence.mcpb, the file that adds the assistant to the Claude app.

  python3 code/ask_build.py

The file holds only a small starter (assistant/server/index.js) and a description. The assistant itself stays in this folder, so a change
in the code works at the next start of the Claude app, without installing again.
"""
import json, os, sys, zipfile
from pathlib import Path
import ask_plant as A
HOME = Path(__file__).resolve().parent.parent
def manifest():
    first = lambda t: t.split('. ')[0].rstrip('.') + '.'; return dict(manifest_version='0.3', name='ask-the-plant', display_name=A.NAME, version=A.VERSION, description='Ask questions about the synthetic tablet plant PH01 and get tested figures from your own pipeline.',
        long_description='Ask in plain words: "What was EBITDA last month?", "Which supplier is late most?", "Which batches used this lot?". Python works out every figure; Claude only picks the tool and explains the answer. Read-only: nothing can be changed, sent or deleted. All data is synthetic.',
        author=dict(name='Shreyas Patil'), icon='icon.png', keywords=['manufacturing', 'pharma', 'MIS', 'analytics'], license='MIT',
        server=dict(type='node', entry_point='server/index.js', mcp_config=dict(command='node', args=['${__dirname}/server/index.js', '${user_config.folder}'], env={})),
        user_config=dict(folder=dict(type='directory', title='Pipeline folder', description='The folder PlantPipeline. It holds code, 5_master and 11_ask.', required=True, default='${HOME}/PlantPipeline')),
        tools=[dict(name=t['name'], description=first(t['description'])) for t in A.TOOLS.values()], tools_generated=False, prompts_generated=True, compatibility=dict(platforms=['darwin', 'win32', 'linux'], runtimes=dict(node='>=18.0.0')))
def build(home=HOME, out=None):
    out = Path(out or Path(home) / '11_ask' / 'Plant_Intelligence.mcpb'); out.parent.mkdir(parents=True, exist_ok=True); t = out.with_name('building_' + out.name)
    with zipfile.ZipFile(t, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('manifest.json', json.dumps(manifest(), indent=2, ensure_ascii=False))
        for f in ('icon.png', 'server/index.js'): z.write(HOME / 'assistant' / f, f)
    os.replace(t, out); return out
if __name__ == '__main__': print(__doc__ if any(x[0] == '-' for x in sys.argv[1:]) else f'Made {build(HOME, sys.argv[1] if len(sys.argv) > 1 else None)}')
