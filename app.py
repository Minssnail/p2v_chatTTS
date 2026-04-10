from flask import Flask, render_template, request, send_from_directory, redirect, url_for
import os
import uuid
# 引入核心引擎
from ppt2video_engine import run_generation

app = Flask(__name__)

BASE_DIR = os.path.abspath(os.path.dirname(__file__))
UPLOAD_FOLDER = os.path.join(BASE_DIR, 'static', 'uploads')
OUTPUT_FOLDER = os.path.join(BASE_DIR, 'static', 'outputs')

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

@app.route('/', methods=['GET', 'POST'])
def index():
    if request.method == 'POST':
        if 'file' not in request.files: return "错误：未上传文件"
        file = request.files['file']
        if file.filename == '': return "错误：文件名为空"

        if file:
            session_id = str(uuid.uuid4())[:8]
            safe_filename = f"{session_id}_{file.filename}"
            upload_path = os.path.join(UPLOAD_FOLDER, safe_filename)
            file.save(upload_path)

            selected_voice = request.form.get('voice', 'zh-CN-XiaoxiaoNeural')
            # 🆕 获取视频模式参数 (默认 'studio')
            video_mode = request.form.get('video_mode', 'studio')
            
            # 🆕 获取并保存参考音频 (用于语音克隆)
            ref_audio_path = None
            if 'ref_audio' in request.files:
                ref_file = request.files['ref_audio']
                if ref_file and ref_file.filename:
                    ref_filename = f"ref_{session_id}_{ref_file.filename}"
                    ref_audio_path = os.path.join(UPLOAD_FOLDER, ref_filename)
                    ref_file.save(ref_audio_path)

            output_video_name = f"{session_id}_output.mp4"
            output_video_path = os.path.join(OUTPUT_FOLDER, output_video_name)

            print(f"\n🎬 [Web] 任务: {safe_filename} | 模式: {video_mode} | 音色: {selected_voice} | 克隆: {'是' if ref_audio_path else '否'}")

            # 🆕 将 video_mode 和 ref_audio_path 传递给引擎
            success = run_generation(upload_path, output_video_path, session_id, selected_voice, video_mode=video_mode, ref_audio_path=ref_audio_path)

            if success:
                return redirect(url_for('preview', filename=output_video_name))
            else:
                return "❌ 生成失败，请查看后台日志。"

    return render_template('index.html')

@app.route('/preview/<filename>')
def preview(filename):
    return render_template('preview.html', filename=filename)

@app.route('/download/<filename>')
def download(filename):
    return send_from_directory(OUTPUT_FOLDER, filename, as_attachment=True)

if __name__ == '__main__':
    print("🚀 服务启动: https://10.255.1.115:5001")
    app.run(host='0.0.0.0', port=5001, ssl_context='adhoc',debug=True)