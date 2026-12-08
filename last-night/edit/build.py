import subprocess, os
F = "/tmp/claude-0/s/919645405645/scratchpad/film"
C, SEG, FONTS = f"{F}/clips", f"{F}/seg", f"{F}/fonts"
FPS = 24
CLIP = 190 / FPS  # 7.9167s

def run(cmd):
    subprocess.run(cmd, check=True)

# (name, source, duration, extra video filter)
segs = [("01", f"{C}/01.mp4", 240 / FPS, ""),
        ("02", f"{C}/02alt.mp4", CLIP, "")]
segs += [(f"{i:02d}", f"{C}/{i:02d}.mp4", CLIP, "") for i in range(3, 7)]
segs += [("title", None, 4.0, "")]
segs += [(f"{i:02d}", f"{C}/{i:02d}.mp4", CLIP,
          "eq=saturation=0.15:contrast=1.15:brightness=0.03,noise=alls=14:allf=t" if i == 14 else "")
         for i in range(7, 22)]
segs += [("credits", None, 9.0, "")]

AF = "aformat=sample_rates=48000:channel_layouts=stereo"
start, t = {}, 0.0
lst = []
for name, src, dur, vf in segs:
    out = f"{SEG}/{name}.mp4"
    start[name] = t
    if src:
        v = "scale=1280:720,fps=24,format=yuv420p"
        if vf: v += "," + vf
        if name == "01": v += ",fade=t=in:st=0:d=1.5"
        if name == "14": v += f",fade=t=in:st=0:d=0.6:color=white,fade=t=out:st={dur-0.6}:d=0.6:color=white"
        if name == "21": v += f",fade=t=out:st={dur-1.2}:d=1.2"
        a = f"{AF},apad,atrim=0:{dur},afade=t=in:d=0.08,afade=t=out:st={dur-0.12}:d=0.12"
        if name == "21": a = f"{AF},apad,atrim=0:{dur},afade=t=out:st={dur-1.5}:d=1.5"
        run(["ffmpeg", "-v", "error", "-y", "-i", src, "-t", f"{dur}", "-vf", v, "-af", a,
             "-c:v", "libx264", "-crf", "18", "-preset", "medium", "-c:a", "aac", "-b:a", "192k", out])
    else:
        # black card with soft rain-like noise
        run(["ffmpeg", "-v", "error", "-y",
             "-f", "lavfi", "-i", f"color=c=black:s=1280x720:r=24:d={dur}",
             "-f", "lavfi", "-i", f"anoisesrc=color=pink:amplitude=0.04:d={dur}",
             "-filter_complex", f"[1:a]lowpass=f=1800,{AF},afade=t=in:d=0.8,afade=t=out:st={dur-1}:d=1[a]",
             "-map", "0:v", "-map", "[a]", "-c:v", "libx264", "-crf", "18", "-pix_fmt", "yuv420p",
             "-c:a", "aac", "-b:a", "192k", out])
    lst.append(f"file '{out}'")
    t += dur
TOTAL = t
open(f"{SEG}/list.txt", "w").write("\n".join(lst) + "\n")

def ts(x):
    h = int(x // 3600); m = int(x % 3600 // 60); s = x % 60
    return f"{h}:{m:02d}:{s:05.2f}"

ev = []
def sub(clip, a, b, text, style="Sub", extra=""):
    s0 = start[clip]
    ev.append(f"Dialogue: 0,{ts(s0+a)},{ts(s0+b)},{style},,0,0,0,,{extra}{text}")

# dialogue / narration
sub("03", 1.0, 3.7, "당신이 죽였어?")
sub("03", 4.1, 7.6, "…기억이 안 나.")
sub("08", 0.8, 6.8, "도망치는 동안에도, 우린 서로를 보고 있었다.", "Narr")
sub("13", 0.6, 3.8, "이 사람 사진이 왜 당신 가방에 있어?")
sub("13", 4.2, 7.7, "그럼 그 문자는 누가 보낸 건데?")
sub("15", 4.4, 7.8, "…우릴 쫓는 그 사람이야.")
sub("16", 3.4, 7.6, "봉투만 넘기면, 둘 다 살려주지.")
sub("18", 2.0, 6.8, "누구를 믿어야 하지?", "Narr")
# text on the phone screen in shot 10 (follows the phone's drift)
sub("10", 5.0, CLIP, "끝났어?", "Phone", r"{\move(642,408,660,356)\frz-9\blur0.7\fad(250,0)}")
# shot 21: message bubbles
sub("21", 2.4, 6.4, "끝났어?", "Bubble", r"{\an7\pos(860,120)\fad(200,300)}")
sub("21", 4.0, 6.4, "응.", "BubbleMe", r"{\an9\pos(1180,190)\fad(200,300)}")
# title and credits
sub("title", 0.3, 3.7, "어젯밤", "Title", r"{\fad(700,700)}")
sub("title", 0.6, 3.7, "LAST NIGHT", "TitleEn", r"{\fad(700,700)}")
c = start["credits"]
for i, line in enumerate(["어젯밤  LAST NIGHT", "", "영상 생성  Google Veo", "각본 · 편집  Claude"]):
    if line:
        ev.append(f"Dialogue: 0,{ts(c+0.5)},{ts(c+8.3)},Credit,,0,0,0,,{{\\an5\\pos(640,{270+i*60})\\fad(800,800)}}{line}")

ass = f"""[Script Info]
ScriptType: v4.00+
PlayResX: 1280
PlayResY: 720
WrapStyle: 0

[V4+ Styles]
Format: Name, Fontname, Fontsize, PrimaryColour, SecondaryColour, OutlineColour, BackColour, Bold, Italic, Underline, StrikeOut, ScaleX, ScaleY, Spacing, Angle, BorderStyle, Outline, Shadow, Alignment, MarginL, MarginR, MarginV, Encoding
Style: Sub,Pretendard SemiBold,40,&H00FFFFFF,&H00FFFFFF,&H00000000,&H80000000,0,0,0,0,100,100,0,0,1,2.4,1.2,2,60,60,46,1
Style: Narr,Pretendard SemiBold,36,&H00F0F4F8,&H00FFFFFF,&H00000000,&H80000000,0,1,0,0,100,100,1,0,1,2.6,1.4,2,60,60,46,1
Style: Phone,Pretendard Bold,26,&H00303030,&H00303030,&H00303030,&H00000000,0,0,0,0,100,100,0,0,1,0,0,5,0,0,0,1
Style: Bubble,Pretendard SemiBold,40,&H00FFFFFF,&H00FFFFFF,&H00403A36,&H00403A36,0,0,0,0,100,100,0,0,3,14,0,7,0,0,0,1
Style: BubbleMe,Pretendard SemiBold,40,&H00FFFFFF,&H00FFFFFF,&H00C88A2A,&H00C88A2A,0,0,0,0,100,100,0,0,3,14,0,9,0,0,0,1
Style: Title,Pretendard Bold,110,&H00FFFFFF,&H00FFFFFF,&H00000000,&H00000000,1,0,0,0,100,100,12,0,1,0,0,5,0,0,30,1
Style: TitleEn,Pretendard Regular,30,&H00B0B0B0,&H00FFFFFF,&H00000000,&H00000000,0,0,0,0,100,100,14,0,1,0,0,2,0,0,250,1
Style: Credit,Pretendard Regular,34,&H00E0E0E0,&H00FFFFFF,&H00000000,&H00000000,0,0,0,0,100,100,2,0,1,0,0,5,0,0,0,1

[Events]
Format: Layer, Start, End, Style, Name, MarginL, MarginR, MarginV, Effect, Text
""" + "\n".join(ev) + "\n"
open(f"{F}/subs.ass", "w", encoding="utf-8").write(ass)

run(["ffmpeg", "-v", "error", "-y", "-f", "concat", "-safe", "0", "-i", f"{SEG}/list.txt",
     "-vf", f"ass={F}/subs.ass:fontsdir={FONTS}",
     "-c:v", "libx264", "-crf", "23", "-preset", "slow", "-pix_fmt", "yuv420p",
     "-c:a", "aac", "-b:a", "192k", "-af", "loudnorm=I=-16:TP=-1.5:LRA=11",
     "-movflags", "+faststart", f"{F}/last-night.mp4"])
print("total", round(TOTAL, 2), {k: round(v, 2) for k, v in start.items()})
