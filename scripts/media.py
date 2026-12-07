"""Time-stamped evidence from local video, without sending the full video to a model."""
import argparse
import math
import shutil
import subprocess
from pathlib import Path

import cv2
import numpy as np
from PIL import Image, ImageDraw
from prepare import digest, read, write


def timestamp(t):
    return f'{int(t)//3600:02}:{int(t)//60%60:02}:{t%60:05.2f}'


def extract(video, folder, step, at, clip):
    if step <= 0 or (at is not None and at < 0) or (clip is not None and (clip<=0 or at is None)):
        raise ValueError('step、clip 须大于零，音频使用 --at 开始秒数 --clip 持续秒数')
    stat=video.stat()
    identity=f'v1|{video.resolve()}|{stat.st_size}|{stat.st_mtime_ns}|{step}|{at}|{clip}'
    out=folder/digest(identity.encode())[:20]
    out.mkdir(parents=True,exist_ok=True)
    index=out/'index.json'
    if index.exists() and all((out/name).is_file() for name in read(index)['files']):
        print(index)
        return
    cap=cv2.VideoCapture(str(video))
    frames=[]
    try:
        fps=cap.get(cv2.CAP_PROP_FPS)
        duration=cap.get(cv2.CAP_PROP_FRAME_COUNT)/fps if fps else 0
        if not math.isfinite(duration) or duration<=0 or (at is not None and at>=duration):
            raise ValueError('视频时长无法读取，或抽帧位置在视频范围外')
        times=[at] if at is not None else (i*step for i in range(math.ceil(duration/step)))
        previous=None
        for t in times:
            cap.set(cv2.CAP_PROP_POS_MSEC,1000*t)
            ok,bgr=cap.read()
            if not ok:
                continue
            thumb=cv2.resize(cv2.cvtColor(bgr,cv2.COLOR_BGR2GRAY),(160,90)).astype(float)
            if previous is not None and np.abs(thumb-previous).mean()<2.5:
                continue
            name=f'frame-{round(t*1000):012d}.jpg'
            Image.fromarray(cv2.cvtColor(bgr,cv2.COLOR_BGR2RGB)).save(out/name,quality=90)
            frames.append(dict(time=t, file=name))
            previous=thumb
    finally:
        cap.release()
    if not frames:
        raise ValueError('指定范围没有可解码的画面')
    files=[f['file'] for f in frames]
    for i in range(0,len(frames),12):
        group=frames[i:i+12]
        sheet=Image.new('RGB',(320*min(3,len(group)),204*math.ceil(len(group)/3)),'white')
        painter=ImageDraw.Draw(sheet)
        for j,frame in enumerate(group):
            with Image.open(out/frame['file']) as im:
                im.thumbnail((318,180))
                x,y=(j%3)*320,(j//3)*204
                sheet.paste(im,(x,y))
                painter.text((x+5,y+181),timestamp(frame['time']),fill='black')
        name=f'overview-{i//12+1}.jpg'
        sheet.save(out/name,quality=88)
        files.append(name)
    if clip is not None:
        ffmpeg=shutil.which('ffmpeg')
        if not ffmpeg:
            import imageio_ffmpeg
            ffmpeg=imageio_ffmpeg.get_ffmpeg_exe()
        subprocess.run([ffmpeg,'-nostdin','-v','error','-y','-ss',str(at),'-i',str(video),'-t',str(clip),
                        '-vn','-ac','1','-ar','16000',str(out/'clip.wav')],check=True)
        files.append('clip.wav')
    write(index,dict(video=str(video.resolve()),duration=duration,frames=frames,files=files))
    print(f'{len(frames)} 帧：{index}')


if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument('video',type=Path)
    p.add_argument('folder',type=Path)
    p.add_argument('--step',type=float,default=12)
    p.add_argument('--at',type=float)
    p.add_argument('--clip',type=float)
    a=p.parse_args()
    extract(a.video,a.folder,a.step,a.at,a.clip)

