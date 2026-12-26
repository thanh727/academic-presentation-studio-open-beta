from pathlib import Path
import sys

import pytest

TOOLS = Path(__file__).parents[1] / 'plugins/academic-presentation-studio/tools'
sys.path.insert(0, str(TOOLS))

import briefing
import director
import scientific_depth as depth


def source_case(tmp_path):
    quote = 'Thirty minutes total, with eight minutes for questions.'
    (tmp_path / 'request.txt').write_text(quote)
    (tmp_path / 'results.csv').write_text('group,estimate\nA,42\n')
    facts = {
        'duration_minutes': 30, 'purpose': 'Interpret a descriptive result', 'audience': 'Postgraduates',
        'source_scope': 'Public descriptive table', 'slide_language': 'en', 'spoken_language': 'en',
    }
    brief = briefing.resolve(tmp_path, {
        'original_request': 'request.txt',
        'observations': [{'field': field, 'value': value, 'source': 'request', 'confidence': 'explicit'}
                         for field, value in facts.items()],
        'timing': {'kind': 'maximum', 'scope': 'session', 'minutes': 30, 'questions_minutes': 8,
                   'question_basis': 'User instruction', 'basis': 'User instruction',
                   'path': 'request.txt', 'locator': quote},
    })
    director.write_new(tmp_path / 'brief.json', brief)
    spec = {
        'briefing': 'brief.json', 'rationale': 'Compare the result with a distinct published study.',
        'sections': [
            {'id': 'result', 'role': 'result', 'purpose': 'Present estimate', 'decision': 'main',
             'reason': 'Required context', 'claims': ['r1']},
            {'id': 'comparison', 'role': 'discussion', 'purpose': 'Discuss comparability', 'decision': 'main',
             'reason': 'A meaningful addition', 'claims': ['d1']},
        ],
        'literature_questions': [{'id': 'q1', 'result_id': 'r1', 'question': 'What can we compare?',
                                  'status': 'supported', 'reason': 'An assessed primary study.'}],
        'search_scope': 'Primary research about the public comparison',
        'stop_reason': 'The selected primary study covers the scoped question.',
    }
    director.write_new(tmp_path / 'depth.json', depth.create(tmp_path, spec))
    publication = {
        'id': 'p1', 'title': 'Fixture source title', 'url': 'https://example.org/publication',
        'locator': 'Results, section A', 'verification': 'publication_and_support_checked',
        'supports': 'The study reports the direction, with a different endpoint.',
    }
    context = {
        'briefing': 'brief.json', 'scientific_depth': 'depth.json', 'references': [publication],
        'evidence_selection': [
            {'claim': 'r1', 'placement': 'essential', 'reason': 'Primary comparison'},
            {'claim': 'd1', 'placement': 'supporting', 'reason': 'Comparison context'},
        ],
        'slides': [{'id': 's1', 'title': 'Result', 'purpose': 'result', 'claims': ['r1']},
                   {'id': 's2', 'title': 'Discussion', 'purpose': 'discussion', 'claims': ['d1']}],
        'claims': [
            {'id': 'r1', 'kind': 'existing_result', 'text': 'Group A has a value of 42.',
             'source': 'results.csv', 'locator': 'group A, estimate'},
            {'id': 'd1', 'kind': 'discussion', 'text': 'The direction is comparable at a descriptive level.',
             'results': ['r1'], 'question': 'q1', 'relationship': 'consistent',
             'conclusion': 'supported_interpretation', 'comparability': 'Different endpoint.',
             'interpretation': 'Compare direction only.',
             'targets': [{'slide': 's2', 'segment': 1}],
             'literature': [{
                 'reference': 'p1', 'access': 'full_text', 'objective': 'Assess a descriptive contrast',
                 'population': 'Fixture population', 'methods': 'Descriptive analysis',
                 'finding': publication['supports'], 'statistical_evidence': 'Reported means',
                 'limitations': 'Different population',
             }]},
        ],
    }
    return brief, spec, context


def test_duration_and_discussion_bind_to_the_same_brief_and_script(tmp_path):
    brief, _, context = source_case(tmp_path)
    assert brief['values']['duration_minutes'] == 22
    plan = director.plan(context, tmp_path, tmp_path / 'cache')
    assert plan['status'] == 'ready_for_draft'
    discussion = plan['evidence_ledger'][1]['discussion']
    assert discussion['sources'][0]['locator'] == 'group A, estimate'
    assert discussion['publications'][0]['publication']['locator'] == 'Results, section A'
    depth.check_script(plan, {'s2': [{'discussion_claims': ['d1'], 'source_locator': 'Results, section A'}]})
    with pytest.raises(ValueError, match='Bind the exact spoken segment'):
        depth.check_script(plan, {'s2': [{}]})
    assert depth.measured(plan['duration'], 1300)['decision'] == 'within_allowance'
    assert depth.measured(plan['duration'], 1321)['decision'] == 'reduce_content'


@pytest.mark.parametrize('kind,actual,decision', [
    ('exact', 240, 'assess_meaningful_additions'),
    ('preferred', 330, 'review_target'),
    ('flexible', 240, 'within_allowance'),
    ('maximum', 240, 'within_allowance'),
])
def test_measured_respects_duration_semantics(kind, actual, decision):
    assert depth.measured({'kind': kind, 'talk_minutes': 5}, actual)['decision'] == decision


def test_reject_unsupported_discussion_and_placable_uncertainty(tmp_path):
    _, _, context = source_case(tmp_path)
    claim = context['claims'][1]
    claim['literature'][0]['access'] = 'inaccessible'
    with pytest.raises(ValueError, match='accessible evidence'):
        director.plan(context, tmp_path, tmp_path / 'cache')
    claim['literature'][0]['access'] = 'abstract_only'
    with pytest.raises(ValueError, match='abstract'):
        director.plan(context, tmp_path, tmp_path / 'cache')
    claim.update(literature=[], relationship='unresolved', conclusion='unresolved', question=None)
    plan = director.plan(context, tmp_path, tmp_path / 'cache')
    assert plan['evidence_ledger'][1]['discussion']['publications'] == []
    assert plan['status'] == 'ready_for_draft'


def test_changed_timing_source_and_mismatched_allocation_are_detected(tmp_path):
    _, _, context = source_case(tmp_path)
    context['slides'][1]['claims'] = ['r1']
    with pytest.raises(ValueError, match='Slide allocation'):
        director.plan(context, tmp_path, tmp_path / 'cache')
    (tmp_path / 'request.txt').write_text('Changed.')
    with pytest.raises(ValueError, match='changed'):
        briefing.verified(tmp_path, 'brief.json')
