import argparse
import hashlib
import json
import re
from pathlib import Path


APP = Path(__file__).resolve().parent
REPARSE_POINT = 0x400
PATH_COLLECTION = 'Job Role & Skill Learning Paths'
JOB_ROLES = {
    'Active Directory Penetration Tester', 'AI Red Teamer', 'Detection Engineer',
    'Junior Cybersecurity Analyst', 'Penetration Tester', 'Senior Web Penetration Tester',
    'SOC Analyst', 'Web Penetration Tester', 'Wi-Fi Penetration Tester',
}
FEATURED = {'Penetration Tester': 0, 'SOC Analyst': 1, 'Web Penetration Tester': 2}
LETSDEFEND_EQUIVALENTS = {
    'CompTIA Security+ Preparation', 'Google Cybersecurity Certificate Preparation',
    'Programming for Cybersecurity',
}
LETSDEFEND_LOGO = 'letsdefend-logo.svg'
NUMBERED = re.compile(r'^(\d+)\s+-\s+(.+)$')
MARKER = re.compile(r'^<!-- htb-academy-module: ([1-9]\d*) -->')


def key(text):
    return hashlib.blake2s(text.encode('utf-8'), digest_size=10).hexdigest()


def is_link(path):
    return path.is_symlink() or bool(getattr(path.lstat(), 'st_file_attributes', 0) & REPARSE_POINT)


def directories(parent):
    return [p for p in parent.iterdir() if not p.name.startswith('.') and p.is_dir() and not is_link(p)]


def read_modules(site, group, kind, output):
    group_id = key(group.name.casefold() if kind != 'Category' else f'category/{group.name.casefold()}')
    modules = []
    for folder in directories(group):
        numbered = NUMBERED.fullmatch(folder.name) if kind != 'Category' else None
        title = numbered[2] if numbered else folder.name
        notes = sorted(
            (p for p in folder.iterdir() if p.suffix.lower() == '.md' and p.is_file() and not is_link(p)),
            key=lambda p: (p.stem != title, p.name.casefold())
        )
        if not notes:
            continue
        if len(notes) > 1 and notes[0].stem != title:
            raise ValueError(f'Could not identify the main Markdown in {folder}')
        raw = notes[0].read_bytes()
        markdown = raw.decode('utf-8-sig')
        marker = MARKER.match(markdown)
        course = marker[1] if marker else key(title.casefold())
        content = hashlib.sha256(raw).hexdigest()[:32]
        cached = output / f'{content}.js'
        if not cached.exists():
            arguments = json.dumps([content, markdown], ensure_ascii=True, separators=(',', ':'))
            with cached.open('x', encoding='ascii') as compiled:
                compiled.write(f'window.studyMarkdownChunk(...{arguments});\n')
        modules.append({
            'id': key(f'{group_id}/{course}/{title.casefold()}'),
            'course': course, 'title': title,
            'position': int(numbered[1]) if numbered else None,
            'content': content,
            'directory': list(folder.relative_to(site).parts),
            'document': notes[0].name,
        })
    modules.sort(key=lambda m: (m['position'] is None, m['position'] or 0, m['title'].casefold()))
    return {'id': group_id, 'title': group.name, 'kind': kind, 'modules': modules}


def read_curated_paths(site, modules_root, groups, logos):
    config = site / 'Library' / 'curated-paths.json'
    if not config.is_file():
        return []

    definitions = json.loads(config.read_text(encoding='utf-8'))
    indexed = {
        tuple(module['directory']): module
        for group in groups
        for module in group['modules']
    }
    paths = []
    existing_ids = {group['id'] for group in groups}
    for definition in definitions:
        title = definition.get('title')
        references = definition.get('modules')
        if not isinstance(title, str) or not title.strip() or not isinstance(references, list) or not references:
            raise ValueError('Each curated path needs a title and a non-empty modules list.')

        path_id = key(title.casefold())
        if path_id in existing_ids:
            raise ValueError(f'Curated path conflicts with an existing path: {title}')
        existing_ids.add(path_id)

        modules = []
        for position, reference in enumerate(references, 1):
            if not isinstance(reference, str):
                raise ValueError(f'Invalid module reference in {title}: {reference!r}')
            parts = reference.replace('\\', '/').split('/')
            if len(parts) != 2 or any(part in {'', '.', '..'} for part in parts):
                raise ValueError(f'Invalid module reference in {title}: {reference!r}')
            directory = tuple(['Modules', *parts])
            source = indexed.get(directory)
            if source is None or not (modules_root.joinpath(*parts).is_dir()):
                raise ValueError(f'Module not found for curated path {title}: {reference}')
            module = dict(source)
            module['id'] = key(f"{path_id}/{module['course']}/{module['title'].casefold()}")
            module['position'] = position
            modules.append(module)

        paths.append({
            'id': path_id, 'title': title, 'kind': 'LetsDefend', 'modules': modules,
            'logo': LETSDEFEND_LOGO,
        })
    return paths


def main():
    parser = argparse.ArgumentParser(description='Regenerate the offline index from the existing Modules folder.')
    parser.add_argument('--site', type=Path, default=APP.parent)
    parser.add_argument('--work-source', type=Path, help=argparse.SUPPRESS)
    args = parser.parse_args()
    site = args.site.resolve()
    source_site = args.work_source.resolve() if args.work_source else site
    data = site / 'Library' / 'data'
    modules_root = source_site / 'Modules'
    if not modules_root.is_dir() or is_link(modules_root):
        parser.exit(1, 'A regular Modules folder is required next to index.html.\n')
    data.mkdir(parents=True, exist_ok=True)
    if is_link(data) or not data.resolve().is_relative_to(site):
        parser.exit(1, 'The Library data folder must stay within the application folder.\n')

    logos = json.loads((site / 'Library' / 'path-logos.json').read_text(encoding='utf-8'))
    groups = []
    for folder in sorted(directories(modules_root), key=lambda p: p.name.casefold()):
        if folder.name != PATH_COLLECTION:
            groups.append(read_modules(source_site, folder, 'Category', data))
            continue
        paths = sorted(directories(folder), key=lambda p: (FEATURED.get(p.name, 3), p.name.casefold()))
        for path in paths:
            kind = 'LetsDefend' if path.name in LETSDEFEND_EQUIVALENTS else 'Job role' if path.name in JOB_ROLES else 'Skill'
            entry = read_modules(source_site, path, kind, data)
            entry['logo'] = LETSDEFEND_LOGO if kind == 'LetsDefend' else logos.get(path.name)
            groups.append(entry)
    groups.extend(read_curated_paths(site, modules_root, groups, logos))
    groups = [group for group in groups if group['modules']]
    found = [module for group in groups for module in group['modules']]
    if len({module['id'] for module in found}) != len(found):
        parser.exit(1, 'The archive contains conflicting module names within one group.\n')
    payload = json.dumps({'groups': groups}, ensure_ascii=True, separators=(',', ':'))
    temporary = data / 'catalog.next.js'
    with temporary.open('x', encoding='ascii') as file:
        file.write(f'window.studyLibrary = {payload};\n')
    temporary.replace(data / 'catalog.js')
    print(f'{len(groups)} groups, {len(found)} entries, {len({m["course"] for m in found})} unique modules.')
    print(f'{len({m["content"] for m in found})} distinct Markdown files indexed.')


if __name__ == '__main__':
    main()
