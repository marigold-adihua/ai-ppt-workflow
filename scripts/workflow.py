"""Manage review, deck builds and comparisons for a local ImageGen PPT project."""
import argparse
from datetime import datetime, timezone
import hashlib
import html
import json
from pathlib import Path
import posixpath
import re
import shutil
import struct
import subprocess
import sys
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile
from urllib.parse import quote

REPO = Path(__file__).resolve().parent.parent
NS = {
    'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
    'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
    'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    'svg': 'http://schemas.microsoft.com/office/drawing/2016/SVG/main',
}


def require(condition, message):
    if not condition:
        raise ValueError(message)


def read_json(path):
    return json.loads(path.read_text(encoding='utf-8-sig'))


def write_json(path, data):
    pending = path.with_suffix('.tmp')
    pending.write_text(json.dumps(data, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')
    pending.replace(path)


def project_file(project, name, must_exist=True):
    relative = Path(name)
    require(not relative.is_absolute() and not relative.drive, f'项目内文件需使用相对路径：{name}')
    path = (project / relative).resolve()
    require(path.is_relative_to(project), f'路径超出项目范围：{name}')
    if must_exist:
        require(path.is_file(), f'缺少文件：{name}')
    return path


def sha(path):
    with path.open('rb') as stream:
        digest = hashlib.sha256()
        for block in iter(lambda: stream.read(1024 * 1024), b''):
            digest.update(block)
    return digest.hexdigest()


def indexed(records, label):
    result = {}
    for row in records:
        ident = row['id']
        require(re.fullmatch(r'[A-Za-z0-9][A-Za-z0-9_-]{0,63}', ident), f'{label} ID 无效：{ident}')
        require(ident not in result, f'{label} ID 重复：{ident}')
        result[ident] = row
    return result


def nonempty(value):
    return isinstance(value, str) and bool(value.strip())


def review(project):
    plan_path = project / 'plan.json'
    plan = read_json(plan_path)
    require(nonempty(plan['title']) and nonempty(plan['style']), '缺少项目名称或风格简报')
    width, height = plan['canvas']['width'], plan['canvas']['height']
    require(0 < width <= 5376 and 0 < height <= 5376, '画布需大于 0，且每边不超过 5376 px')
    refs = indexed(plan['references'], '风格样图')
    sources = indexed(plan['sources'], '源文档')
    slides = indexed(plan['slides'], '策划页')
    require(refs and sources and slides, '请至少提供一张风格样图、一份源文档和一页策划')
    for ref in refs.values():
        require(nonempty(ref['role']), f'{ref["id"]} 缺少风格样图用途')
        image_size(project_file(project, ref['file']))
    inputs = {name: sha(project_file(project, name)) for name in
              {r['file'] for r in [*refs.values(), *sources.values()]}}
    designs = []
    for slide in slides.values():
        ident = slide['id']
        require(nonempty(slide['purpose']) and nonempty(slide['brief']), f'{ident} 缺少结论或页面简报')
        design = project_file(project, slide['design'], must_exist=False)
        require(design.suffix.lower() in {'.png', '.jpg', '.jpeg'}, f'{ident} 设计稿需使用 PNG 或 JPEG')
        require(design not in designs, f'{ident} 必须使用独立的逐页设计稿位置')
        designs.append(design)
        copy = indexed(slide['copy'], f'{ident} 文案')
        require(copy and all(nonempty(line['text']) for line in copy.values()), f'{ident} 缺少文案')
        require(slide['evidence'], f'{ident} 缺少内容出处')
        for evidence in slide['evidence']:
            require(evidence['source'] in sources and nonempty(evidence['locator']), f'{ident} 存在无效证据定位')
    signature = {'plan': sha(plan_path), 'inputs': inputs}
    digest = hashlib.sha256(json.dumps(signature, sort_keys=True).encode()).hexdigest()
    return plan, digest


def require_approval(project, digest):
    record_path = project / 'approval.json'
    require(record_path.is_file(), '尚未人工通过。请先执行 review')
    record = read_json(record_path)
    require(record.get('status') == 'approved' and record.get('digest') == digest
            and nonempty(record.get('reviewer')), '当前策划或输入已变化，必须重新核验并通过')


def image_size(path):
    with path.open('rb') as stream:
        head = stream.read(24)
        if head[:8] == b'\x89PNG\r\n\x1a\n' and head[12:16] == b'IHDR':
            return struct.unpack('>II', head[16:24])
        if head[:2] != b'\xff\xd8':
            raise ValueError(f'需要有效的 PNG 或 JPEG：{path.name}')
        stream.seek(2)
        while stream.read(1) == b'\xff':
            marker = stream.read(1)
            while marker == b'\xff':
                marker = stream.read(1)
            if marker in {b'', b'\xd9', b'\xda'}:
                break
            length_bytes = stream.read(2)
            if len(length_bytes) < 2:
                break
            length = int.from_bytes(length_bytes, 'big')
            if marker[0] in {0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF}:
                data = stream.read(5)
                if len(data) == 5:
                    height, width = struct.unpack('>HH', data[1:])
                    return width, height
                break
            if length < 2:
                break
            stream.seek(length - 2, 1)
    raise ValueError(f'无法读取图像尺寸：{path.name}')


def require_ratio(path, canvas):
    width, height = image_size(path)
    require(width > 0 and height > 0, f'图片尺寸无效：{path.name}')
    ratio = width * canvas['height'] / (height * canvas['width'])
    require(abs(ratio - 1) <= .01, f'图片画幅与策划相差超过 1%：{path.name}')


def inspect_svg(path, role):
    root = ET.parse(path).getroot()
    require(root.tag == '{http://www.w3.org/2000/svg}svg', f'SVG 根节点无效：{path.name}')
    require(root.get('viewBox'), f'SVG 缺少 viewBox：{path.name}')
    values = [float(value) for value in re.split(r'[\s,]+', root.get('viewBox').strip())]
    require(len(values) == 4 and values[2] > 0 and values[3] > 0, f'SVG viewBox 无效：{path.name}')
    for node in root.iter():
        tag = node.tag.split('}')[-1]
        require(tag not in {'image', 'foreignObject', 'script', 'style', 'feImage'},
                f'SVG 含嵌入图片、脚本或样式表：{path.name}')
        if role == 'art-text':
            require(tag not in {'text', 'tspan', 'textPath'}, f'艺术字 SVG 请把文字转为路径：{path.name}')
        for key, value in node.attrib.items():
            attr = key.split('}')[-1]
            require(not attr.lower().startswith('on'), f'SVG 含脚本事件：{path.name}')
            if attr == 'href':
                require(value.startswith('#'), f'SVG 引用了外部文件：{path.name}')
            for link in re.findall(r'url\(\s*[\'\"]?([^\s\'\")]+)', value, re.I):
                require(link.startswith('#'), f'SVG 引用了外部 URL：{path.name}')
    return values[2:]


def prepare_layers(project, plan, selected):
    manifest = indexed(read_json(project / 'layers.json')['slides'], '拆解页')
    require(set(manifest) <= {s['id'] for s in plan['slides']}, '拆解清单含策划外页面')
    canvas = plan['canvas']
    full_box = [0, 0, canvas['width'], canvas['height']]
    reference_hashes = {sha(project_file(project, item['file'])) for item in plan['references']}
    design_hashes = {sha(path) for slide in plan['slides']
                     if (path := project_file(project, slide['design'], must_exist=False)).is_file()}
    known_flat = reference_hashes | design_hashes
    sources = {s['id'] for s in plan['sources']}
    prepared = []
    for slide in selected:
        ident = slide['id']
        require(ident in manifest, f'{ident} 缺少拆解清单')
        design = project_file(project, slide['design'])
        draft_path = project / 'build/drafts' / f'{ident}.pptx'
        require(draft_path.is_file(), f'{ident} 缺少单页视觉稿 PPTX，请先 build --mode draft')
        design_digest = sha(design)
        with ZipFile(draft_path) as draft:
            require(draft.testzip() is None and any(sha_bytes(draft.read(name)) == design_digest
                    for name in draft.namelist() if name.startswith('ppt/media/') and not name.endswith('/')),
                    f'{ident} 视觉稿 PPTX 与最新设计图不一致，请重建草稿')
        layers = list(indexed(manifest[ident]['layers'], f'{ident} 图层').values())
        require(layers and layers[0]['type'] == 'background' and sum(l['type'] == 'background' for l in layers) == 1,
                f'{ident} 需有一个完整背景且必须在首层')
        copy = indexed(slide['copy'], f'{ident} 文案')
        used = set()
        normalized = []
        for layer in layers:
            key = f'{ident}/{layer["id"]}'
            kind = layer['type']
            require(kind in {'background', 'text', 'shape', 'svg', 'image'}, f'{key} 未知图层类型')
            x, y, width, height = layer['box']
            require(x >= 0 and y >= 0 and width > 0 and height > 0 and
                    x + width <= canvas['width'] and y + height <= canvas['height'], f'{key} 超出画布或尺寸无效')
            item = dict(layer)
            art_text = kind == 'svg' and layer.get('role') == 'art-text'
            if kind == 'text' or art_text:
                copy_id = layer['copy']
                require(copy_id in copy and copy_id not in used, f'{key} 文案引用无效或重复')
                used.add(copy_id)
                item['text'] = copy[copy_id]['text']
                if 'runs' in layer:
                    require(kind == 'text' and ''.join(r['text'] for r in layer['runs']) == item['text'],
                            f'{key} 混排文字与审批稿不一致')
                if art_text:
                    require(nonempty(layer.get('reason')), f'{key} 缺少艺术字 SVG 回退理由')
            if kind == 'shape':
                require(layer['geometry'] in {'rect', 'roundRect', 'ellipse', 'line', 'rightArrow'}, f'{key} 形状不受支持')
            if kind in {'background', 'image', 'svg'}:
                path = project_file(project, layer['file'])
                item['file'] = str(path)
                if kind == 'svg':
                    require(path.suffix.lower() == '.svg' and layer['role'] in
                            {'icon', 'frame', 'logo', 'decoration', 'art-text'}, f'{key} SVG 格式或角色无效')
                    item['dimensions'] = inspect_svg(path, layer['role'])
                    item['previewKey'] = sha(path)
                else:
                    require(path.suffix.lower() in {'.png', '.jpg', '.jpeg'}, f'{key} 位图需使用 PNG 或 JPEG')
                    item['dimensions'] = image_size(path)
                    require(sha(path) not in known_flat, f'{key} 使用了原样风格样图或整页设计图')
                if kind == 'background':
                    require(layer['box'] == full_box and layer.get('provenance') == 'imagegen'
                            and nonempty(layer.get('prompt')), f'{key} 需为完整画布的模型生成背景并记录提示词')
                    require_ratio(path, canvas)
                if kind == 'image' and layer.get('provenance') == 'evidence':
                    require(layer.get('source') in sources and nonempty(layer.get('locator')), f'{key} 证据需有来源及位置')
            normalized.append(item)
        require(used == set(copy), f'{ident} 有文案未上屏：{", ".join(sorted(set(copy) - used))}')
        prepared.append({'id': ident, 'layers': normalized})
    return prepared


def sha_bytes(data):
    return hashlib.sha256(data).hexdigest()


def slide_parts(deck):
    presentation = ET.fromstring(deck.read('ppt/presentation.xml'))
    rels = relationships(deck, 'ppt/presentation.xml')
    return [rels[item.get('{' + NS['r'] + '}id')] for item in presentation.findall('p:sldIdLst/p:sldId', NS)]


def relationships(deck, part):
    directory, filename = posixpath.split(part)
    rel_path = posixpath.join(directory, '_rels', filename + '.rels')
    if rel_path not in deck.namelist():
        return {}
    result = {}
    for row in ET.fromstring(deck.read(rel_path)):
        if row.get('TargetMode') == 'External':
            continue
        target = row.get('Target')
        result[row.get('Id')] = target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join(directory, target))
    return result


def audit_deck(path, expected):
    with ZipFile(path) as deck:
        require(deck.testzip() is None, f'{path.name} ZIP 校验失败')
        parts = slide_parts(deck)
        require(len(parts) == len(expected), f'{path.name} 页数不匹配')
        for part, spec in zip(parts, expected):
            tree = ET.fromstring(deck.read(part)).find('p:cSld/p:spTree', NS)
            objects = [el for el in tree if el.tag.split('}')[-1] in {'sp', 'pic', 'graphicFrame', 'grpSp', 'cxnSp'}]
            require(len(objects) == len(spec['layers']), f'{path.name}/{spec["id"]} 图层数不匹配')
            rels = relationships(deck, part)
            embed = '{' + NS['r'] + '}embed'
            for layer, element in zip(spec['layers'], objects):
                name = element.find('.//p:cNvPr', NS).get('name')
                key = f'{path.name}/{spec["id"]}/{layer["id"]}'
                require(name == layer['id'], f'{key} 图层名称或顺序不匹配')
                if layer['type'] == 'text':
                    paras = element.findall('p:txBody/a:p', NS)
                    text = '\n'.join(''.join('\n' if child.tag == '{' + NS['a'] + '}br' else
                                         (child.findtext('a:t', default='', namespaces=NS) or '')
                                         for child in para) for para in paras)
                    require(text == layer['text'], f'{key} 原生文字与审批稿不符')
                if layer['type'] in {'background', 'image', 'svg'}:
                    tag = './/svg:svgBlip' if layer['type'] == 'svg' else './/a:blip'
                    node = element.find(tag, NS)
                    require(node is not None and node.get(embed) in rels, f'{key} 素材关系缺失')
                    target = rels[node.get(embed)]
                    embedded = deck.read(target)
                    if layer['type'] == 'svg':
                        # PptxGenJS may normalize the data-URL payload during packaging.
                        require(ET.canonicalize(embedded.decode('utf-8-sig')) ==
                                ET.canonicalize(Path(layer['file']).read_text(encoding='utf-8-sig')),
                                f'{key} PPTX 内嵌矢量与清单不一致')
                        fallback = rels[element.find('.//a:blip', NS).get(embed)]
                        png = deck.read(fallback)
                        require(png.startswith(b'\x89PNG\r\n\x1a\n'), f'{key} 矢量缺少兼容 PNG')
                        width, height = struct.unpack('>II', png[16:24])
                        require(max(width, height) == 1200, f'{key} 矢量兼容预览未正确生成')
                    else:
                        require(sha_bytes(embedded) == sha(Path(layer['file'])), f'{key} PPTX 内嵌位图与清单不一致')


def apply_svg_fallbacks(path, expected, preview_directory):
    """Replace PptxGenJS's Node SVG placeholders, leaving actual SVGs intact."""
    staging = path.with_suffix('.patched.pptx')
    replacements = {}
    embed = '{' + NS['r'] + '}embed'
    with ZipFile(path) as deck:
        for part, spec in zip(slide_parts(deck), expected):
            rels = relationships(deck, part)
            images = ET.fromstring(deck.read(part)).findall('p:cSld/p:spTree/p:pic', NS)
            lookup = {layer['id']: layer for layer in spec['layers'] if layer['type'] == 'svg'}
            for picture in images:
                name = picture.find('.//p:cNvPr', NS).get('name')
                if name in lookup:
                    target = rels[picture.find('.//a:blip', NS).get(embed)]
                    preview = preview_directory / (lookup[name]['previewKey'] + '.png')
                    replacements[target] = preview
        if not replacements:
            return
        with ZipFile(staging, 'w') as destination:
            for item in deck.infolist():
                data = replacements[item.filename].read_bytes() if item.filename in replacements else deck.read(item)
                destination.writestr(item, data)
    staging.replace(path)


def build(project, canvas, slides, mode, combined):
    directory = project / 'build'
    directory.mkdir(exist_ok=True)
    job = directory / '.build-job.json'
    write_json(job, {'canvas': canvas, 'slides': slides, 'mode': mode, 'combined': combined})
    subprocess.run(['node', str(REPO / 'scripts/assemble.cjs'), str(job), str(directory)], check=True)
    if mode == 'final':
        preview_directory = directory / '.svg-preview'
        for slide in slides:
            apply_svg_fallbacks(directory / 'editable' / (slide['id'] + '.pptx'), [slide], preview_directory)
        if combined:
            apply_svg_fallbacks(directory / 'deck.pptx', slides, preview_directory)


def compare(project, plan):
    directory = project / 'build'
    require((directory / 'deck.pptx').is_file(), '请先生成整套可编辑 PPTX')
    sections = []
    for number, slide in enumerate(plan['slides'], 1):
        design = project_file(project, slide['design'])
        preview = project_file(project, f'build/rendered/{number:02d}.png')
        source, target = (html.escape('../' + quote(file.relative_to(project).as_posix()), quote=True)
                          for file in [design, preview])
        ident = html.escape(slide['id'])
        sections.append(f'<section id="{ident}"><h2>{ident} · {html.escape(slide["purpose"])}</h2>'
                        f'<figure><img loading="lazy" src="{source}" alt="视觉稿"><figcaption>视觉稿</figcaption></figure>'
                        f'<figure><img loading="lazy" src="{target}" alt="PowerPoint 渲染"><figcaption>PowerPoint 渲染</figcaption></figure></section>')
    navigation = ' '.join(f'<a href="#{html.escape(s["id"])}">{html.escape(s["id"])}</a>' for s in plan['slides'])
    output = directory / 'compare.html'
    css = ('body{background:#101823;color:#eef5ff;font:16px system-ui;margin:30px}'
           'nav{display:flex;gap:12px;flex-wrap:wrap}a{color:#8fd8ff}'
           'section{display:grid;grid-template-columns:1fr 1fr;gap:16px;margin:20px 0 32px}'
           'h2{grid-column:1/-1;margin:0}figure{margin:0}img{width:100%;height:auto}figcaption{padding:4px 0}')
    output.write_text(f'<!doctype html><html lang="zh-CN"><meta charset="utf-8"><title>逐页视觉对照</title>'
                      f'<style>{css}</style><h1>{html.escape(plan["title"])} · 逐页视觉对照</h1>'
                      f'<nav>{navigation}</nav>{"".join(sections)}</html>', encoding='utf-8')
    print(output)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest='command', required=True)
    for name in ('init', 'review', 'approve', 'check', 'build', 'verify', 'compare'):
        command = commands.add_parser(name)
        command.add_argument('project', type=Path)
        if name == 'approve':
            command.add_argument('--reviewer', required=True)
            command.add_argument('--digest', required=True)
        if name == 'check':
            command.add_argument('--stage', choices=['generate', 'assemble'], required=True)
        if name == 'build':
            command.add_argument('--mode', choices=['draft', 'final'], required=True)
            command.add_argument('--slide')
    args = parser.parse_args()
    project = args.project.resolve()
    if args.command == 'init':
        project.mkdir(parents=True, exist_ok=False)
        for name in ('inputs', 'assets', 'design'):
            (project / name).mkdir()
        for template in (REPO / 'templates').iterdir():
            shutil.copyfile(template, project / template.name)
        print(project)
        return
    plan, digest = review(project)
    if args.command == 'review':
        print(json.dumps(plan, ensure_ascii=False, indent=2))
        print(f'当前审阅摘要 SHA-256: {digest}')
        return
    if args.command == 'approve':
        require(nonempty(args.reviewer) and args.digest == digest, '审稿人或摘要无效，请核对当前 review 输出')
        require(not any(slide['openQuestions'] for slide in plan['slides']), '仍有未关闭的待核验内容')
        write_json(project / 'approval.json', {'status': 'approved', 'digest': digest,
                   'reviewer': args.reviewer.strip(), 'date': datetime.now(timezone.utc).isoformat()})
        print(f'已记录操作者明确提交的人工核验：{args.reviewer}')
        return
    require_approval(project, digest)
    if args.command == 'check' and args.stage == 'generate':
        print(f'人工核验有效，可逐页生图：{digest}')
        return
    requested = getattr(args, 'slide', None)
    slides = [s for s in plan['slides'] if not requested or s['id'] == requested]
    require(slides, f'没有该页面：{requested}')
    if args.command == 'build' and args.mode == 'draft':
        payload = []
        for slide in slides:
            path = project_file(project, slide['design'])
            require_ratio(path, plan['canvas'])
            payload.append({'id': slide['id'], 'design': str(path)})
        build(project, plan['canvas'], payload, 'draft', False)
        return
    prepared = prepare_layers(project, plan, slides)
    if args.command == 'check':
        print(f'{len(prepared)} 页通过组装前的文件与图层检查')
    elif args.command == 'build':
        build(project, plan['canvas'], prepared, 'final', not requested)
    elif args.command == 'verify':
        audit_deck(project / 'build/deck.pptx', prepared)
        for slide in prepared:
            audit_deck(project / 'build/editable' / (slide['id'] + '.pptx'), [slide])
        print(f'核对完成：{len(prepared)} 页、原生文字、图层顺序和嵌入素材')
    else:
        compare(project, plan)


if __name__ == '__main__':
    try:
        main()
    except (ValueError, TypeError, AttributeError, KeyError, OSError, ET.ParseError, BadZipFile,
            subprocess.CalledProcessError) as error:
        sys.exit(f'工作流未完成：{error}')
