#!/usr/bin/env python3
"""Run a timed Presenter Script demo using only the bundled synthetic examples."""
import argparse
import hashlib
import json
from pathlib import Path
import subprocess
import sys

ROOT = Path(__file__).resolve().parents[1]


def save(path, data):
    path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + '\n', encoding='utf-8')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--workspace', type=Path, required=True)
    parser.add_argument('--plugin-root', type=Path, default=ROOT/'plugins/academic-presentation-studio')
    args = parser.parse_args()
    work = args.workspace.resolve()
    plugin = args.plugin_root.resolve()
    cli = plugin/'tools/aps.py'

    def run(*values):
        subprocess.run([sys.executable, str(cli), *map(str, values)], check=True)

    subprocess.run([sys.executable, str(ROOT/'examples/director_demo.py'), '--workspace', str(work),
                    '--plugin-root', str(plugin)], check=True)
    draft = work/'director-draft.pptx'
    progressive = work/'director-progressive.pptx'
    def sha(path):
        return hashlib.sha256(path.read_bytes()).hexdigest()

    # The English slide deck deliberately accompanies a Vietnamese spoken demonstration.
    lines = [
        [{'purpose': 'opening',
          'speech': 'Xin chào. Hãy thử xem một biểu đồ có thể nói rõ một ý đến mức nào. Tôi sẽ dùng một so sánh giả lập, rồi một chuỗi số riêng để minh họa cách trình bày.'}],
        [{'purpose': 'figure', 'state': 1,
          'speech': 'Trước hết, nhìn trục dọc. Cả ba cột dùng chung một thang đo và đều bắt đầu từ không.',
          'cues': [{'kind': 'pause', 'seconds': 2}]},
         {'purpose': 'key_message', 'state': 2,
          'speech': 'Cột của nhóm B cao nhất, ở mức không phẩy bảy mốt. Đây là một giá trị đã cho trong ví dụ, nên ta chỉ mô tả thứ hạng.',
          'cues': [{'kind': 'highlight', 'target': 'focus', 'seconds': 2}],
          'asserts_result': True, 'source_locator': 'reported_values.csv'}],
        [{'purpose': 'figure',
          'speech': 'Bây giờ chuyển sang một bộ số khác. Đường đi lên qua bốn điểm. Chuỗi này độc lập với ba nhóm vừa xem.',
          'asserts_result': True, 'source_locator': 'reported_series.csv'}],
        [{'purpose': 'explanation',
          'speech': 'Bảng cho thấy tên nhóm, giá trị và số đếm được gán trong ví dụ. Các giá trị này đều là dữ liệu mô phỏng.',
          'asserts_result': True, 'source_locator': 'reported_values.csv'}],
        [{'purpose': 'closing',
          'speech': 'Điểm cần nhớ là người nghe phải theo được từ kết luận đến đúng hàng dữ liệu. Ở đây, hàng nhóm B trong bảng là nơi kiểm tra. Xin cảm ơn.'}],
    ]
    slide_spec = json.loads((work/'director-spec.json').read_text(encoding='utf-8'))
    titles = [next(b['text'] for b in slide['blocks'] if b.get('role') == 'title') for slide in slide_spec['slides']]
    spec = {'deck_sha256': sha(draft), 'progressive_sha256': sha(progressive),
            'brief': {'mode': 'create', 'language': 'vi-VN', 'audience': 'Người nghe học thuật liên ngành',
                      'expertise': 'Quen đọc biểu đồ mô tả', 'speaking_style': 'Tự nhiên, trực tiếp, giải thích bằng ví dụ',
                      'duration_minutes': 1.5, 'speaking_rate': 170, 'transition_seconds': 2,
                      'figure_pause_seconds': 2},
            'slides': [{'slide': i, 'title': title, 'segments': segments}
                       for i, (title, segments) in enumerate(zip(titles, lines, strict=True), 1)]}
    script_spec = work/'presenter-spec.json'
    save(script_spec, spec)
    bundle = work/'presenter-delivery'
    run('presenter', '--deck', draft, '--progressive', progressive, '--script', script_spec, '--out', bundle)
    run('verify-presenter', '--delivery', bundle)
    run('render', '--deck', bundle/'presentation.pptx', '--out', work/'presentation-render', '--evidence')
    run('render', '--deck', bundle/'progressive-presentation.pptx', '--out', work/'progressive-render', '--evidence')
    run('review', '--workspace', work, '--deck', bundle/'presentation.pptx', '--spec', work/'director-spec.json',
        '--profile', work/'profile.json', '--render-dir', work/'presentation-render', '--out', work/'presenter-review.json', '--strict')
    metadata = work/'presenter-audience.json'
    save(metadata, {'duration_minutes': 1.5, 'venue': 'Simulated seminar', 'role': 'cross-disciplinary',
                    'background': 'Reads scientific slides and understands spoken Vietnamese.'})
    run('audience-packet', '--workspace', work, '--render-dir', 'progressive-render', '--script', metadata,
        '--presenter', bundle/'presenter.json', '--out', 'timed-audience')


if __name__ == '__main__':
    main()
