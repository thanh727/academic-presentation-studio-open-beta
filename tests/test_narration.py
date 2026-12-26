import json
import math
import shutil
import struct
import wave
from pathlib import Path

import pytest
from pptx import Presentation
from pptx.util import Inches
from PIL import Image, ImageDraw

from test_aps import invoke
import narration
import presenter


def write(path, data):
    path.write_text(json.dumps(data, ensure_ascii=False), encoding='utf-8')


@pytest.fixture()
def setup(tmp_path):
    pptx = tmp_path/'source.pptx'
    deck = Presentation()
    deck.slide_width, deck.slide_height = Inches(13.333), Inches(7.5)
    texts = ['Open the simulated example.', 'The synthetic demonstration is complete.']
    rows = []
    for i, (title, speech, purpose) in enumerate(zip(('Introduction','Closing'),texts,('opening','closing')),1):
        slide = deck.slides.add_slide(deck.slide_layouts[5])
        slide.shapes.title.text = title
        rows.append({'slide':i,'title':title,'segments':[{'purpose':purpose,'speech':speech}]})
    deck.save(pptx)
    delivery = tmp_path/'delivery'
    presenter.export(pptx, {'deck_sha256':presenter.sha(pptx),'brief':{'language':'en-US','audience':'Students',
       'expertise':'Mixed','speaking_style':'Conversational','duration_minutes':1,'transition_seconds':.4},
       'slides':rows}, delivery)
    recording = tmp_path/'test-signal.wav'
    with wave.open(str(recording),'wb') as out:
        out.setparams((1,2,48000,0,'NONE',''))
        out.writeframes(b''.join(struct.pack('<h', int(4000*math.sin(i/48000*440*math.tau)))
                                 for i in range(24_000)))
    clips = {f'{i}.1.1':{'path':recording.name,'sha256':presenter.sha(recording),'text_sha256':narration.text_hash(text)}
             for i,text in enumerate(texts,1)}
    spec={'presenter_sha256':presenter.sha(delivery/'presenter.json'),'deck_sha256':presenter.sha(delivery/'presentation.pptx'),
          'voice':{'provider':'recorded','name':'Synthetic test signal','language':'en-US','track_language':'eng','clips':clips}}
    return delivery,spec


@pytest.mark.skipif(not all(shutil.which(x) for x in ('ffmpeg','ffprobe','pdftoppm')) or
                    not any(shutil.which(x) for x in ('libreoffice','soffice')),reason='Requires local media and slide render tools')
def test_narrated_video_caps_timed_overlay_and_checks_binding(tmp_path, setup):
    delivery,spec=setup
    proof=tmp_path/'proof'
    invoke('render','--deck',delivery/'presentation.pptx','--out',proof,'--evidence')
    mark=tmp_path/'approved-callout.png'
    image=Image.new('RGBA',(240,70))
    ImageDraw.Draw(image).ellipse((30,8,130,62),fill='darkorange')
    image.save(mark)
    spec['speech_overlays']={'1.1':[{'kind':'annotation','start_seconds':.12,'duration_seconds':.2,
        'rect':[.3,.3,.3,.17],'image':{'path':mark.name,'sha256':presenter.sha(mark)}}]}
    spec_file=tmp_path/'spec.json'
    write(spec_file,spec)
    out=tmp_path/'video'
    original=[presenter.sha(delivery/name) for name in ('presentation.pptx','Presenter-Script.md','presenter.json')]
    result=narration.export(delivery,spec_file,out,proof)
    assert result['verification']=='automated_playback_passed' and result['visual_frame_checks']==5
    assert result['duration_seconds']==1.44
    timeline=json.loads((out/'Narration-Timing.json').read_text())
    assert [x['text'] for x in timeline['captions']]==['Open the simulated example.','The synthetic demonstration is complete.']
    assert original==[presenter.sha(delivery/name) for name in ('presentation.pptx','Presenter-Script.md','presenter.json')]
    (out/'Captions.srt').write_text('tampered',encoding='utf-8')
    with pytest.raises(ValueError,match='fingerprint'):
        narration.verify(out)
    spec['deck_sha256']='0'*64
    write(spec_file,spec)
    with pytest.raises(ValueError,match='different script or PowerPoint'):
        narration.export(delivery,spec_file,tmp_path/'stale',proof)


@pytest.mark.skipif(not all(shutil.which(x) for x in ('ffmpeg','ffprobe')),reason='Requires FFmpeg and FFprobe')
def test_audio_only_uses_approved_spoken_text(tmp_path, setup):
    delivery,spec=setup
    spec_path=tmp_path/'audio-spec.json'
    write(spec_path,spec)
    out=tmp_path/'audio'
    result=narration.export(delivery,spec_path,out,audio_only=True)
    assert result['mode']=='audio' and result['visual_frame_checks']==0
    assert not (out/'Narrated-Presentation.mp4').exists()
    assert narration.verify(out)['verification']=='automated_playback_passed'
    spec['voice']['clips']['2.1.1']['text_sha256']='0'*64
    write(spec_path,spec)
    with pytest.raises(ValueError,match='exact caption text'):
        narration.export(delivery,spec_path,tmp_path/'wrong',audio_only=True)
    assert not (tmp_path/'wrong').exists()


def test_narration_preserves_caption_words_and_refuses_invalid_geometry():
    text='This is a long scripted sentence with a numerical value of 0.71 and a second, independently prepared value of 0.42.'
    assert ' '.join(narration.chunks(text))==text
    with pytest.raises(ValueError,match='fit on the slide'):
        narration.rectangle([.9,.9,.3,.1])


def test_native_animation_needs_verified_click_capture(tmp_path):
    from pptx.oxml import parse_xml

    deck=Presentation()
    slide=deck.slides.add_slide(deck.slide_layouts[5])
    namespace='http://schemas.openxmlformats.org/presentationml/2006/main'
    slide._element.append(parse_xml(f'<p:timing xmlns:p="{namespace}"><p:tnLst><p:par>'
                                    '<p:cTn id="5" nodeType="clickEffect"/>'
                                    '</p:par></p:tnLst></p:timing>'))
    still=tmp_path/'state.png'
    Image.new('RGB',(180,100),'white').save(still)
    with pytest.raises(ValueError,match='native captures or a verified APS progressive deck'):
        narration.capture_inputs(deck,{1:still},{},tmp_path)
    pin={'path':still.name,'sha256':presenter.sha(still)}
    config={'native':{'engine':'Synthetic fixture','verified_by':'test',
                      'initial':{'1':pin},'clicks':{'1.1':{'after':pin}}}}
    effects,transitions=narration.capture_inputs(deck,{1:still},config,tmp_path)
    assert effects['1.1']['after']==pin and not transitions


@pytest.mark.skipif(not all(shutil.which(x) for x in ('ffmpeg','ffprobe')),reason='Requires local media tools')
def test_native_clip_and_its_post_click_image_match_encoded_video(tmp_path):
    import narrated_media as media

    frame=tmp_path/'native-endpoint.png'
    Image.new('RGB',media.SIZE,'#15378f').save(frame)
    motion=tmp_path/'native-captured-action.mp4'
    media.encode_visual(frame,8,motion)
    scratch=tmp_path/'scratch'
    scratch.mkdir()
    stage=tmp_path/'stage'
    stage.mkdir()
    timeline=narration.Timeline(scratch,stage,True)
    with wave.open(str(scratch/'narration.wav'),'wb') as wav:
        wav.setparams((1,2,media.SAMPLE_RATE,0,'NONE',''))
        timeline.add(wav,10,'native-click',frame,motion=motion)
        samples=struct.pack('<h',4000)*9600
        timeline.say(wav,'Synthetic narrated check.',samples,[],frame)
    (scratch/'clips.txt').write_text('\n'.join(timeline.clips)+'\n',encoding='utf-8')
    (stage/'Captions.srt').write_text(media.captions(timeline.captions),encoding='utf-8')
    media.encode_outputs(scratch,stage,'eng',True)
    media.verify_streams(stage,{'total_frames':timeline.frame,'mode':'video','captions':timeline.captions})
    assert timeline.native_motion_clips==1 and timeline.verify_visuals()==2


@pytest.mark.skipif(not all(shutil.which(x) for x in ('ffmpeg','ffprobe')),reason='Requires local media tools')
def test_short_mixed_frame_clips_are_muxed_at_the_exact_delivery_rate(tmp_path):
    import narrated_media as media

    scratch=tmp_path/'scratch'
    scratch.mkdir()
    stage=tmp_path/'stage'
    stage.mkdir()
    still=tmp_path/'still.png'
    Image.new('RGB',media.SIZE,'#32425a').save(still)
    timeline=narration.Timeline(scratch,stage,True)
    with wave.open(str(scratch/'narration.wav'),'wb') as out:
        out.setparams((1,2,media.SAMPLE_RATE,0,'NONE',''))
        clip=struct.pack('<h',4000)*(2*media.SAMPLES_PER_FRAME)
        timeline.say(out,'Sample.',clip,[],still)
        for frames in (8,16,64,50,106,50,48,30):
            timeline.add(out,frames,'synthetic',still)
    (scratch/'clips.txt').write_text('\n'.join(timeline.clips)+'\n',encoding='utf-8')
    (stage/'Captions.srt').write_text(media.captions(timeline.captions),encoding='utf-8')
    media.encode_outputs(scratch,stage,'eng',True)
    assert timeline.frame==374
    media.verify_streams(stage,{'total_frames':374,'captions':timeline.captions,'mode':'video'})
