"""End-to-end example using geometric fixtures in place of live model output."""
import argparse
import json
from pathlib import Path
import re
import shutil
import struct
import subprocess
import sys
import tempfile
import zlib

from workflow import REPO, sha


def png(path, color):
    def chunk(kind, data):
        return struct.pack('>I', len(data)) + kind + data + struct.pack('>I', zlib.crc32(kind + data))

    width, height = 160, 90
    pixels = (b'\0' + bytes(color) * width) * height
    path.write_bytes(b'\x89PNG\r\n\x1a\n' + chunk(b'IHDR', struct.pack('>IIBBBBB', width, height, 8, 2, 0, 0, 0))
                     + chunk(b'IDAT', zlib.compress(pixels)) + chunk(b'IEND', b''))


def run(command, project, *args, expected=0):
    result = subprocess.run([sys.executable, '-X', 'utf8', str(REPO / 'scripts/workflow.py'), command,
                             str(project), *args], capture_output=True, encoding='utf-8')
    if result.returncode != expected:
        raise RuntimeError(f'{command} returned {result.returncode}\n{result.stdout}\n{result.stderr}')
    return result.stdout if expected == 0 else result.stderr


def approve_design(project):
    digest = re.search(r'[0-9a-f]{64}', run('review-design', project)).group()
    run('approve-design', project, '--reviewer', '虚构视觉审稿人', '--digest', digest)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--powerpoint', action='store_true', help='render the example with Windows PowerPoint')
    args = parser.parse_args()
    scratch = REPO / 'build'
    scratch.mkdir(exist_ok=True)
    with tempfile.TemporaryDirectory(dir=scratch) as temporary:
        project = Path(temporary) / 'example'
        run('init', project)
        for name in ('plan.json', 'layers.json'):
            shutil.copyfile(REPO / 'examples' / name, project / name)
        source = project / 'inputs/brief.md'
        source.write_text('# 活动主题\n从身边的书页出发\n# 活动安排\n交换一本书，分享一段话。\n', encoding='utf-8')
        png(project / 'inputs/style.png', (9, 24, 49))
        for number in (1, 2):
            png(project / f'design/S{number:02d}.png', (17, 43, number))
            png(project / f'assets/S{number:02d}-bg.png', (9, 42, number))
        shutil.copyfile(REPO / 'examples/book.svg', project / 'assets/book.svg')
        assert '尚未人工通过' in run('prompts', project, expected=1)
        assert '尚未人工通过' in run('build', project, '--mode', 'draft', expected=1)
        assert '尚未人工通过' in run('handoff', project, expected=1)
        digest = re.search(r'[0-9a-f]{64}', run('review', project)).group()
        report = (project / 'build/plan-review.md').read_text(encoding='utf-8')
        assert '总页数：2' in report and '从身边的书页出发' in report and digest in report
        run('approve', project, '--reviewer', '虚构测试审批人', '--digest', digest)
        run('check', project, '--stage', 'generate')
        run('prompts', project)
        assert '从身边的书页出发' in (project / 'build/prompts/S01.md').read_text(encoding='utf-8')
        original = source.read_bytes()
        source.write_bytes(original + b'\nchanged')
        assert '必须重新核验' in run('check', project, '--stage', 'generate', expected=1)
        source.write_bytes(original)
        # Reusing an old source file does not bypass the separate design handoff.
        assert '尚未完成交接' in run('build', project, '--mode', 'final', expected=1)
        assert '尚未登记逐页设计图' in run('handoff', project, expected=1)
        run('record-design', project, '--slide', 'S01', '--prompt', 'build/prompts/S01.md', '--model', 'test fixture')
        assert '设计图尚未齐全' in run('handoff', project, expected=1)
        run('record-design', project, '--slide', 'S02', '--prompt', 'build/prompts/S02.md', '--model', 'test fixture')
        # An original style sample cannot accidentally become a generated design.
        design_two = project / 'design/S02.png'
        original_two = design_two.read_bytes()
        design_two.write_bytes((project / 'inputs/style.png').read_bytes())
        run('record-design', project, '--slide', 'S02', '--prompt', 'build/prompts/S02.md', '--model', 'test fixture')
        assert '原始风格样图完全相同' in run('handoff', project, expected=1)
        run('record-design', project, '--slide', 'S02', '--prompt', 'build/prompts/S02.md', '--model',
            'provided test fixture', '--provided')
        assert '尚未获用户确认' in run('handoff', project, expected=1)
        approve_design(project)
        run('handoff', project)
        design_two.write_bytes(original_two)
        run('record-design', project, '--slide', 'S02', '--prompt', 'build/prompts/S02.md', '--model', 'test fixture')
        assert '尚未获用户确认' in run('handoff', project, expected=1)
        approve_design(project)
        run('handoff', project)
        assert (project / 'build/design-gallery.html').is_file()
        assert '可开始拆解复原' in run('check', project, '--stage', 'rebuild')
        design = project / 'design/S01.png'
        original_design = design.read_bytes()
        png(design, (18, 43, 1))
        assert '设计图已变更' in run('check', project, '--stage', 'rebuild', expected=1)
        run('record-design', project, '--slide', 'S01', '--prompt', 'build/prompts/S01.md', '--model', 'test fixture')
        assert '设计版本发生变化' in run('check', project, '--stage', 'rebuild', expected=1)
        design.write_bytes(original_design)
        run('record-design', project, '--slide', 'S01', '--prompt', 'build/prompts/S01.md', '--model', 'test fixture')
        run('handoff', project)
        assert '拆解清单未绑定' in run('check', project, '--stage', 'assemble', expected=1)
        layers_path = project / 'layers.json'
        layers = json.loads(layers_path.read_text(encoding='utf-8'))
        for page in layers['slides']:
            page['designSha256'] = sha(project / f'design/{page["id"]}.png')
        layers_path.write_text(json.dumps(layers, ensure_ascii=False), encoding='utf-8')
        background = project / 'assets/S01-bg.png'
        original_background = background.read_bytes()
        background.write_bytes((project / 'design/S01.png').read_bytes())
        assert '原样风格样图或整页设计图' in run('check', project, '--stage', 'assemble', expected=1)
        background.write_bytes(original_background)
        run('build', project, '--mode', 'final')
        print(run('verify', project).strip())
        rendered = project / 'build/rendered'
        if args.powerpoint:
            shell = shutil.which('pwsh') or shutil.which('powershell')
            if not shell:
                raise RuntimeError('PowerShell is required for --powerpoint')
            subprocess.run([shell, '-NoProfile', '-File', str(REPO / 'scripts/render-powerpoint.ps1'),
                            '-Deck', str(project / 'build/deck.pptx'), '-OutputDir', str(rendered)], check=True)
        else:
            rendered.mkdir()
            for number in (1, 2):
                png(rendered / f'{number:02d}.png', (9, 42, number))
        run('compare', project)
        comparison = (project / 'build/compare.html').read_text(encoding='utf-8')
        assert comparison.count('<figure>') == 4
    print('Smoke check passed: planning, approval, prompts, complete design handoff, rebuild, editable decks, and comparison.')


if __name__ == '__main__':
    main()
