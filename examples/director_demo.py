#!/usr/bin/env python3
"""Build a local APS Director demonstration using only bundled synthetic results."""
import argparse
import json
from pathlib import Path
import subprocess
import sys

ROOT = Path(__file__).resolve().parents[1]


def save(path, data):
    with path.open('x', encoding='utf-8') as stream:
        json.dump(data, stream, ensure_ascii=False, indent=2)
        stream.write('\n')
    return path


def load(path):
    return json.loads(path.read_text(encoding='utf-8'))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--workspace', required=True, type=Path)
    parser.add_argument('--plugin-root', type=Path, default=ROOT/'plugins/academic-presentation-studio')
    args = parser.parse_args()
    work = args.workspace.resolve()
    cli = args.plugin_root.resolve() / 'tools/aps.py'
    if work.exists():
        raise SystemExit('Use a new synthetic work directory.')
    subprocess.run([sys.executable, str(ROOT/'examples/demo.py'), '--workspace', str(work),
                    '--plugin-root', str(args.plugin_root.resolve()), '--render'], check=True)

    def run(command, **kwargs):
        argv = [sys.executable, str(cli), command]
        for key, value in kwargs.items():
            argv.extend(['--' + key.replace('_', '-'), str(value)])
        subprocess.run(argv, check=True)

    computation = save(work/'compute-spec.json', {
        'claim_id': 'rows', 'method': 'count',
    })
    run('compute', workspace=work, input='reported_values.csv', spec=computation, out='group-count.json')
    brief = {
        'purpose': 'Demonstrate how to communicate a descriptive result clearly.',
        'audience': 'Cross-disciplinary academic audience',
        'design_preference': 'Use the baseline demo typography, palette and aspect ratio.',
        'central_message': 'Group B has the highest supplied value in this synthetic comparison.',
        'duration_minutes': 5, 'mode': 'seminar',
        'venue': {'resolution_px': [1920, 1080], 'lighting': 'assumed dim'},
    }
    claim = 'Use a single central idea per slide.'
    context = save(work/'director-context.json', {
        'brief': brief, 'audience_roles': ['cross-disciplinary'],
        'claims': [
            {'id': 'principle', 'kind': 'literature', 'text': claim, 'reference': 'naegle'},
            {'id': 'highest', 'kind': 'existing_result',
             'text': 'Group B has the highest supplied value, 0.71.',
             'source': 'reported_values.csv', 'locator': 'Group B row'},
            {'id': 'rows', 'kind': 'computation', 'text': 'The supplied result table has three group rows.',
             'source': 'group-count.json', 'locator': 'results[0].rows'},
        ],
        'references': [{'id': 'naegle', 'title': 'Ten simple rules for effective presentation slides',
                        'url': 'https://journals.plos.org/ploscompbiol/article?id=10.1371/journal.pcbi.1009554',
                        'doi': '10.1371/journal.pcbi.1009554', 'locator': 'Rule 1',
                        'verification': 'publication_and_support_checked', 'supports': claim}],
        'slides': [
            {'id': 'intro', 'purpose': 'background', 'title': 'One central idea per slide', 'claims': ['principle']},
            {'id': 'comparison', 'purpose': 'result', 'title': 'Group B has the highest supplied value', 'claims': ['highest']},
            {'id': 'series', 'purpose': 'context', 'title': 'The series uses the same design profile'},
            {'id': 'table', 'purpose': 'result', 'title': 'Three groups contribute one result row each', 'claims': ['rows']},
            {'id': 'closing', 'purpose': 'conclusion', 'title': 'Design supports reading the result', 'claims': ['highest']},
        ],
    })
    run('direct', workspace=work, context=context, out=work/'director-plan.json')
    spec = load(work/'deck.json')
    intro, comparison, _, table, closing = spec['slides']
    intro['blocks'][0]['text'] = 'One central idea per slide'
    intro['blocks'][1]['text'] = 'This demonstration uses synthetic values to show how design supports interpretation.'
    intro['notes'] += '\n\nNaegle, Rule 1, doi:10.1371/journal.pcbi.1009554.'
    intro['review']['sources'] += [{'source': 'Naegle', 'locator': 'Rule 1'}]
    comparison['blocks'][0]['text'] = 'Group B has the highest supplied value'
    comparison['blocks'][2]['text'] = 'Group B has the highest supplied value (0.71).'
    comparison['review']['evidence'][0]['display'] = 'Group B has the highest supplied value'
    comparison['annotations'] = [{
        'id': 'focus', 'kind': 'callout', 'asset': 'fig-groups', 'version': 'v0001',
        'label': 'Read the third bar on the same scale.', 'region': [.62, .12, .33, .73],
        'box': {'x': 7.4, 'y': 5.82, 'w': 5.05, 'h': .45},
    }]
    comparison['delivery_steps'] = [
        {'show': [1, 2, 5], 'narration': 'Introduce the scale and prepared group values.'},
        {'show': [1, 2, 3, 4, 5], 'annotations': ['focus'],
         'narration': 'Interpret the result and point out the third bar.'},
    ]
    table['blocks'][0]['text'] = 'Three groups contribute one result row each'
    table['review']['evidence'][0]['display'] = 'Three groups contribute one result row each'
    table['notes'] += '\n\nAPS count, group-count.json, results[0].rows.'
    table['review']['sources'] += [{'source': 'group-count.json', 'locator': 'results[0].rows'}]
    closing['blocks'][1]['text'] = 'Group B has the highest supplied value in the synthetic comparison.'
    draft = save(work/'director-spec.json', spec)
    run('build', workspace=work, spec=draft, profile=work/'profile.json', out=work/'director-draft.pptx')
    subprocess.run([sys.executable, str(cli), 'render', '--deck', str(work/'director-draft.pptx'), '--out',
                    str(work/'director-render'), '--evidence'], check=True)
    subprocess.run([sys.executable, str(cli), 'review', '--workspace', str(work), '--deck',
                    str(work/'director-draft.pptx'), '--spec', str(draft), '--profile', str(work/'profile.json'),
                    '--render-dir', str(work/'director-render'), '--out', str(work/'director-review.json'), '--strict'], check=True)
    run('raster-audit', deck=work/'director-draft.pptx', out=work/'director-raster.json')
    run('projection-audit', deck=work/'director-draft.pptx', brief=save(work/'brief.json', brief),
        raster=work/'director-raster.json', out=work/'director-projection.json')
    progressive = work/'progressive-spec.json'
    run('delivery-spec', spec=draft, out=progressive)
    run('build', workspace=work, spec=progressive, profile=work/'profile.json', out=work/'director-progressive.pptx')
    spoken = save(work/'narration.json', {
        'role': 'cross-disciplinary', 'background': 'Academic researchers with basic experience reading charts',
        'duration_minutes': 5, 'venue': 'Seminar, simulated 16:9 projected presentation',
        'slides': [{'slide': i, 'narration': script} for i, script in enumerate([
            'We will look at how to present one descriptive result.',
            'The three values use the same scale. Look at the height of the third bar.',
            'The plot shows the separate prepared series in order.',
            'Here are the values alongside their recorded counts.',
            'The audience should be able to read the central observation and where it came from.',
        ], 1)],
    })
    run('audience-packet', workspace=work, render_dir='director-render', script=spoken, out='audience-packet')


if __name__ == '__main__':
    main()
