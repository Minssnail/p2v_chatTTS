import os
# --- 🟢 网络修复 ---
os.environ.pop("HTTP_PROXY", None)
os.environ.pop("HTTPS_PROXY", None)
os.environ.pop("http_proxy", None)
os.environ.pop("https_proxy", None)

import asyncio
import subprocess
import win32com.client
import pythoncom
import shutil
import random
import json
import edge_tts
import torch
import torchaudio
import threading
from pptx import Presentation 

# --- 🔒 全局推理锁：保证并行任务下 ChatTTS 推理的绝对顺序 ---
CHATTTS_SERIAL_LOCK = threading.Lock()

try:
    import azure.cognitiveservices.speech as speechsdk
    AZURE_AVAILABLE = True
except ImportError:
    AZURE_AVAILABLE = False

# ================= ⚙️ 引擎配置 =================
TTS_PROVIDER = "azure"  
AZURE_SPEECH_KEY = "f9584ff6c39b43ef991a67435fbbb31a"
AZURE_SPEECH_REGION = "eastus"

MAX_TTS_CONCURRENT = 20 if TTS_PROVIDER == "azure" else 3
MAX_RENDER_CONCURRENT = 8

# 背景图路径
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
BACKGROUND_IMAGE_PATH = os.path.join(BASE_DIR, 'static', 'assets', 'bg_tech.png')

# 🎯 精准屏幕布局 (用户手工测量数据)
SCREEN_LAYOUT = {
    "x": 38, "y": 66, "w": 990, "h": 558
}

# --- 🆕 ChatTTS 引擎初始化 (单例) ---
_chat_instance = None

def get_chat_tts():
    global _chat_instance
    if _chat_instance is None:
        print("📥 [Engine] 正在加载 ChatTTS 模型到 GPU...")
        try:
            import ChatTTS
            
            # --- 🛠️ 运行时猴子补丁 (Monkey Patch) ---
            # 终极修复：直接拦截 PyTorch 底层的 Conv1d 算子
            # 解决 ChatTTS 模型内部多处维度处理不一致的问题
            try:
                import torch.nn as nn
                _orig_conv1d_forward = nn.Conv1d.forward
                def _patched_conv1d_forward(self, x):
                    # 关键逻辑：如果 1D 卷积收到 4D 输入 [Batch, 1, Channels, Length]，
                    # 自动挤压掉冗余的第 2 维，使其变为符合标准的 3D 输入。
                    if x is not None and hasattr(x, 'ndim') and x.ndim == 4:
                        x = x.squeeze(1)
                    return _orig_conv1d_forward(self, x)
                nn.Conv1d.forward = _patched_conv1d_forward
                print("💉 [Engine] 核心算子拦截补丁已注入内存")
            except Exception as pe:
                print(f"⚠️ [Engine] 补丁注入失败: {pe}")
            # ---------------------------------------

            _chat_instance = ChatTTS.Chat()
            _chat_instance.load(device='cuda')
            print("✅ [Engine] ChatTTS 模型加载成功 (CUDA:0)")
        except Exception as e:
            print(f"❌ [Engine] ChatTTS 加载失败: {e}")
            return None
    return _chat_instance
# ===============================================

def cleanup_folder(folder):
    if os.path.exists(folder): shutil.rmtree(folder, ignore_errors=True)

def ppt_to_images(pptx_path, output_dir):
    pptx_abs_path = os.path.abspath(pptx_path)
    output_abs_dir = os.path.abspath(output_dir)
    if not os.path.exists(output_abs_dir): os.makedirs(output_abs_dir)
    pythoncom.CoInitialize()
    powerpoint = None
    try:
        powerpoint = win32com.client.Dispatch("PowerPoint.Application")
        presentation = powerpoint.Presentations.Open(pptx_abs_path, ReadOnly=True, WithWindow=False)
        for i, slide in enumerate(presentation.Slides):
            image_filename = os.path.join(output_abs_dir, f"{i+1}.png")
            slide.Export(image_filename, "PNG", 1920, 1080)
        presentation.Close()
        return True
    except Exception: return False
    finally:
        if powerpoint:
            try: powerpoint.Quit()
            except: pass
        pythoncom.CoUninitialize()

async def _generate_edge(text, output_file, voice_name):
    await asyncio.sleep(random.uniform(0.5, 2.0))
    for attempt in range(5): 
        try:
            communicate = edge_tts.Communicate(text, voice_name)
            await communicate.save(output_file)
            return True
        except: await asyncio.sleep(2)
    return False

async def _generate_azure(text, output_file, voice_name):
    if not AZURE_AVAILABLE: return False
    def _sync_task():
        try:
            speech_config = speechsdk.SpeechConfig(subscription=AZURE_SPEECH_KEY, region=AZURE_SPEECH_REGION)
            speech_config.speech_synthesis_voice_name = voice_name
            speech_config.set_speech_synthesis_output_format(speechsdk.SpeechSynthesisOutputFormat.Audio16Khz32KBitRateMonoMp3)
            audio_config = speechsdk.audio.AudioOutputConfig(filename=output_file)
            synthesizer = speechsdk.SpeechSynthesizer(speech_config=speech_config, audio_config=audio_config)
            return synthesizer.speak_text_async(text).get().reason == speechsdk.ResultReason.SynthesizingAudioCompleted
        except: return False
    loop = asyncio.get_event_loop()
    return await loop.run_in_executor(None, _sync_task)

async def _generate_cloning_chattts(text, output_file, ref_audio_path):
    chat = get_chat_tts()
    if not chat: return False
    
    def _sync_cloning():
        # 🟢 引入全局锁：显存内模型状态共享，必须串行推理以防止语序错乱和音色污染
        with CHATTTS_SERIAL_LOCK:
            try:
                # 1. 提取参考音色
                wav, sr = torchaudio.load(ref_audio_path)
                if wav.shape[0] > 1: 
                    wav = torch.mean(wav, dim=0, keepdim=True)
                if sr != 24000:
                    resampler = torchaudio.transforms.Resample(sr, 24000)
                    wav = resampler(wav)
                
                print(f"📥 [DEBUG] Wav Shape: {wav.shape}, Device: {wav.device}")
                
                # 2. 获取音色特征
                spk_smp = chat.sample_audio_speaker(wav)
                print(f"[Debug] spk_smp 获取成功")
                
                # 3. 极简文本预处理 (去除所有人工语气标记，遵循用户讲稿原义)
                import re
                def preprocess_text(t):
                    # 标点归一化
                    t = t.replace('！', '。').replace('？', '。').replace('；', '，').replace('：', '，')
                    t = t.replace('（', '，').replace('）', '，').replace('(', '，').replace(')', '，')
                    # 数字转汉字 (ChatTTS 对数字支持较弱)
                    num_map = {'0':'零','1':'一','2':'二','3':'三','4':'四','5':'五','6':'六','7':'七','8':'八','9':'九'}
                    for k, v in num_map.items(): 
                        t = t.replace(k, v)
                    # 仅保留中英文和基础标点，确保语序不被特殊符号打乱
                    t = re.sub(r'[^\u4e00-\u9fa5a-zA-Z0-9,.? ，。？！；]', '', t)
                    return t.strip()
                
                cleaned_text = preprocess_text(text)
                print(f"📝 [Engine] 正在合成语音 (长度: {len(cleaned_text)}): {cleaned_text[:50]}...")

                # 4. 稳健推理参数
                import ChatTTS
                params_infer_code = ChatTTS.Chat.InferCodeParams(
                    spk_smp=spk_smp,      
                    temperature=0.3,      # 设为 0.3 以确保发音稳定，不抢词、不吞词
                    top_P=0.7,
                    top_K=20,
                )
                
                # 严格按照精简后的内容进行推理
                res = chat.infer([cleaned_text], params_infer_code=params_infer_code, use_decoder=True)
                
                if res is not None and len(res) > 0:
                    audio_data = torch.from_numpy(res[0])
                    if audio_data.dim() == 1:
                        audio_data = audio_data.unsqueeze(0)
                    torchaudio.save(output_file, audio_data, 24000)
                    return True
                return False
            except Exception as e:
                import traceback
                print(f"❌ [ChatTTS Error] 发生异常: {e}")
                traceback.print_exc()
                return False
            traceback.print_exc()
            return False

    loop = asyncio.get_event_loop()
    return await loop.run_in_executor(None, _sync_cloning)

async def text_to_speech_wrapper(text, output_file, semaphore, voice_name, ref_audio_path=None):
    async with semaphore:
        if not text.strip(): return True
        # 如果提供了参考音频，则优先使用克隆模式
        if ref_audio_path and os.path.exists(ref_audio_path):
            return await _generate_cloning_chattts(text, output_file, ref_audio_path)
        
        return await (_generate_azure(text, output_file, voice_name) if TTS_PROVIDER == "azure" else _generate_edge(text, output_file, voice_name))

async def create_silent_audio(duration, output_path):
    if os.path.exists(output_path): return
    cmd = ["ffmpeg", "-y", "-hide_banner", "-loglevel", "error", "-f", "lavfi", "-i", "anullsrc=r=24000:cl=mono", "-t", str(duration), "-c:a", "libmp3lame", "-q:a", "4", output_path]
    subprocess.run(cmd, check=True)

def get_audio_duration(audio_path):
    try:
        cmd = ["ffprobe", "-v", "error", "-show_entries", "format=duration", "-of", "json", audio_path]
        result = subprocess.run(cmd, capture_output=True, text=True)
        return float(json.loads(result.stdout)['format']['duration'])
    except: return 3.0

def build_random_filter(duration):
    if duration < 2.0: return f"fade=t=in:st=0:d=0.5,fade=t=out:st={duration-0.5}:d=0.5", "Fade"
    effects = ["fade", "blur"]
    chosen = random.choice(effects)
    if chosen == "fade": vf = f"fade=t=in:st=0:d=0.5,fade=t=out:st={duration-0.5}:d=0.5"
    else: vf = f"boxblur=luma_radius=20:luma_power=1:enable='between(t,0,0.5)+between(t,{duration-0.5},{duration})',fade=t=in:st=0:d=0.5,fade=t=out:st={duration-0.5}:d=0.5"
    return vf, chosen

# --- 4. 渲染单页 (支持多模式) ---
async def render_slide_video(img_path, audio_path, output_video_path, video_mode="studio", effect_override=None):
    if os.path.exists(output_video_path): os.remove(output_video_path)
    duration = get_audio_duration(audio_path)
    raw_effect_filter, _ = build_random_filter(duration)

    cmd = []
    
    # 🌟 模式一：演播室模式 (叠加背景)
    if video_mode == "studio":
        if not os.path.exists(BACKGROUND_IMAGE_PATH): return None
        w, h = SCREEN_LAYOUT['w'], SCREEN_LAYOUT['h']
        x, y = SCREEN_LAYOUT['x'], SCREEN_LAYOUT['y']
        
        # 复杂滤镜链
        filter_complex = (
            f"[1:v]scale={w}:{h},setsar=1,{raw_effect_filter}[ppt];"
            f"[0:v][ppt]overlay=x={x}:y={y}:shortest=1[outv]"
        )
        cmd = [
            "ffmpeg", "-y", "-hide_banner", "-loglevel", "error",
            "-loop", "1", "-i", BACKGROUND_IMAGE_PATH,
            "-loop", "1", "-i", img_path,
            "-i", audio_path,
            "-filter_complex", filter_complex,
            "-map", "[outv]", "-map", "2:a",
            "-c:v", "h264_nvenc", "-preset:v", "fast", "-r", "24", "-pix_fmt", "yuv420p", "-shortest",
            output_video_path
        ]
        
    # 🌟 模式二：默认模式 (全屏PPT，无背景)
    else:
        cmd = [
            "ffmpeg", "-y", "-hide_banner", "-loglevel", "error",
            "-loop", "1", "-i", img_path, # 只有一个视频输入
            "-i", audio_path,
            "-vf", raw_effect_filter,     # 直接应用转场滤镜
            "-c:v", "h264_nvenc", "-preset:v", "fast", "-r", "24", "-pix_fmt", "yuv420p", "-shortest",
            output_video_path
        ]

    try:
        process = await asyncio.create_subprocess_exec(*cmd, stdout=asyncio.subprocess.PIPE, stderr=asyncio.subprocess.PIPE)
        # 使用 communicate() 读取输出，防止缓冲区填满导致的死锁 (假死)
        stdout, stderr = await process.communicate()
        
        if process.returncode != 0:
            print(f"⚠️ [FFmpeg Error] {stderr.decode()}")
            return None
            
        return output_video_path
    except Exception as e:
        print(f"❌ [Render Error] {e}")
        return None

# --- 主任务 ---
async def generate_video_task(ppt_path, output_video_path, temp_dir, voice_name, video_mode, ref_audio_path=None):
    img_dir, vid_dir = os.path.join(temp_dir, "images"), os.path.join(temp_dir, "videos")
    if not os.path.exists(vid_dir): os.makedirs(vid_dir)
    if not ppt_to_images(ppt_path, img_dir): return False

    prs = Presentation(ppt_path)
    tts_tasks, slides_data = [], []
    tts_semaphore = asyncio.Semaphore(MAX_TTS_CONCURRENT)

    print(f"🚀 [Engine] 开始处理 | 模式: {video_mode}")

    for i, slide in enumerate(prs.slides):
        idx = i + 1
        notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide and slide.notes_slide.notes_text_frame else ""
        notes = notes.replace('\n', '，').strip()
        img, aud, vid = os.path.join(img_dir, f"{idx}.png"), os.path.join(temp_dir, f"audio_{idx}.mp3"), os.path.join(vid_dir, f"seg_{idx}.mp4")
        if not os.path.exists(img): continue
        slides_data.append({"img": img, "aud": aud, "vid": vid})
        if notes: tts_tasks.append(text_to_speech_wrapper(notes, aud, tts_semaphore, voice_name, ref_audio_path=ref_audio_path))
        else: await create_silent_audio(3, aud)

    if tts_tasks:
        if False in await asyncio.gather(*tts_tasks): return False

    render_tasks, render_sem = [], asyncio.Semaphore(MAX_RENDER_CONCURRENT)
    async def do_render(d):
        async with render_sem:
            if not os.path.exists(d['aud']): return None
            # 传递 video_mode
            return await render_slide_video(d['img'], d['aud'], d['vid'], video_mode=video_mode)

    for d in slides_data: render_tasks.append(do_render(d))
    
    valid_vids = [v for v in await asyncio.gather(*render_tasks) if v]
    if not valid_vids: return False

    list_path = os.path.join(temp_dir, "list.txt")
    with open(list_path, "w", encoding="utf-8") as f:
        for v in valid_vids: f.write(f"file '{os.path.abspath(v).replace(os.sep, '/')}'\n")

    subprocess.run(["ffmpeg", "-y", "-hide_banner", "-loglevel", "error", "-f", "concat", "-safe", "0", "-i", list_path, "-c", "copy", output_video_path])
    cleanup_folder(temp_dir)
    print(f"✅ 完成: {output_video_path}")
    return True

# 🆕 添加入口参数 video_mode 和 ref_audio_path
def run_generation(ppt_path, output_path, session_id, voice_name, video_mode="studio", ref_audio_path=None):
    temp_dir = os.path.join(os.path.dirname(output_path), f"temp_{session_id}")
    try:
        asyncio.run(generate_video_task(ppt_path, output_path, temp_dir, voice_name, video_mode, ref_audio_path=ref_audio_path))
        return True
    except Exception as e:
        print(f"❌ 错误: {e}")
        cleanup_folder(temp_dir)
        return False