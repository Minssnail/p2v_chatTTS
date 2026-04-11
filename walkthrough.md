# P2V 项目需求分析报告

## 一、业务目标

**一句话概括**：将带有讲稿（备注）的 `.pptx` 文件，自动转换为带配音的讲解视频 `.mp4`。

**核心用户场景**：用户（教师/培训师）上传 PPT，系统自动读取每一页的备注文字，合成语音，再将每页 PPT 截图 + 对应语音合成为视频片段，最终拼接成完整教学视频。

---

## 二、系统架构

```mermaid
graph TD
    A[浏览器前端<br>index.html] -->|上传 .pptx + 参考音频| B[Flask Web 服务<br>app.py]
    B -->|调用| C[核心引擎<br>ppt2video_engine.py]
    C --> D[PPT → 图片<br>win32com / PowerPoint COM]
    C --> E{TTS 语音合成}
    E -->|Azure 模式| F[Azure 认知服务<br>云端 GPU]
    E -->|Edge 模式| G[Edge TTS<br>云端免费]
    E -->|克隆模式| H[ChatTTS 0.2.1<br>本地 A40 GPU]
    C --> I[FFmpeg 视频渲染<br>h264_nvenc GPU 编码]
    C --> J[FFmpeg concat<br>片段拼接]
    J --> K[输出 .mp4]
    
    style H fill:#f96,stroke:#333,color:#fff
    style I fill:#69f,stroke:#333,color:#fff
```

---

## 三、数据流

| 阶段 | 输入 | 处理 | 输出 |
|:---|:---|:---|:---|
| **1. PPT 解析** | `.pptx` 文件 | `win32com` 调用 PowerPoint COM 组件，逐页导出为 1920×1080 PNG | `images/1.png`, `2.png`, ... |
| **2. 讲稿提取** | `.pptx` 文件 | `python-pptx` 读取每页 `notes_slide` 备注文本 | 字符串数组 |
| **3. 语音合成** | 讲稿文本 + 参考音频(可选) | Azure / Edge / ChatTTS 三选一 | `audio_1.mp3`, `audio_2.mp3`, ... |
| **4. 单页渲染** | PNG + MP3 | FFmpeg 合成为带转场的视频片段 | `seg_1.mp4`, `seg_2.mp4`, ... |
| **5. 视频拼接** | 所有 `seg_*.mp4` | FFmpeg concat 协议无损拼接 | `{session_id}_output.mp4` |

---

## 四、已实现功能清单

### 4.1 前端 (index.html)
- [x] PPT 文件上传（拖拽 + 点击）
- [x] 配音角色选择（甜美女生 / 深沉男生 / 语音克隆）
- [x] 参考音频上传（仅克隆模式可见）
- [x] 视频模式选择（演播室 / 标准全屏）
- [x] 生成中加载遮罩动画

### 4.2 后端 TTS 引擎
- [x] **Azure TTS**：云端高质量合成，支持 20 路并发
- [x] **Edge TTS**：免费备用方案，5 次重试机制
- [x] **ChatTTS 克隆**：本地 GPU 零样本语音克隆
  - [x] 单例模式加载模型到 CUDA
  - [x] Conv1d 猴子补丁修复维度问题
  - [x] `sample_audio_speaker` 提取音色
  - [x] `InferCodeParams` 官方参数类调用
  - [x] 全局推理锁 `CHATTTS_SERIAL_LOCK` 防竞态

### 4.3 视频渲染
- [x] **演播室模式**：PPT 叠加在科技感背景图上
- [x] **全屏模式**：PPT 铺满画面
- [x] GPU 硬件编码 (`h264_nvenc`)
- [x] 随机转场特效（淡入淡出 / 模糊）
- [x] FFmpeg concat 无损拼接

### 4.4 部署
- [x] Waitress 生产级 WSGI 服务器
- [x] Windows 快速编辑模式禁用（防假死）

---

## 五、已知缺陷与遗留问题

### 🔴 严重
| # | 问题 | 根因 | 影响 |
|:--|:---|:---|:---|
| 1 | **ChatTTS 长文本丢字** | 模型单次推理上限约 50-80 字，超出后开头或中间内容被截断 | 讲稿只读出后半段 |
| 2 | **克隆音色不像** | `sample_audio_speaker` 对参考音频质量敏感，且 0.2.1 版本零样本效果较弱 | 用户体验差 |
| 3 | **FFmpeg fade 负数崩溃** | `build_random_filter` 未校验 `duration < 0.5` 的极端情况 | 短音频页面渲染失败 |

### 🟡 中等
| # | 问题 | 根因 |
|:--|:---|:---|
| 4 | 死代码 (L195-196) | `except` 块外的 `traceback.print_exc()` 永远不会执行 |
| 5 | 文本预处理中合法中文标点被正则过滤 | 正则白名单不够完善 |
| 6 | 数字转换笨拙 | `10` 变成 `一零` 而非 `十`，`100` 变成 `一零零` 而非 `一百` |
| 7 | 无进度反馈 | 前端只有一个 loading 动画，用户不知道当前进度 |

### 🟢 次要
| # | 问题 |
|:--|:---|
| 8 | Azure Speech Key 硬编码在源码中 |
| 9 | 没有并发任务队列，多用户同时提交会资源竞争 |
| 10 | 临时文件清理依赖 `cleanup_folder`，异常退出时可能残留 |

---

## 六、技术栈总结

| 层 | 技术 | 版本/备注 |
|:---|:---|:---|
| **前端** | HTML + TailwindCSS CDN | 单页表单 |
| **Web 框架** | Flask + Waitress | 生产部署 |
| **PPT 解析** | `python-pptx` + `win32com` | COM 组件依赖 PowerPoint 安装 |
| **TTS (云端)** | Azure Cognitive Services / Edge TTS | 需要网络 |
| **TTS (本地)** | ChatTTS 0.2.1 | GPU 推理，A40 显卡 |
| **深度学习** | PyTorch 2.1.2 + CUDA 12.1 | 黄金稳定版 |
| **视频处理** | FFmpeg (h264_nvenc) | GPU 硬件编码 |
| **运行环境** | Python 3.10 (`p2v_py310`) | Windows + NVIDIA A40 |

---

## 七、后续优化方向（建议）

> [!TIP]
> 以下为基于当前分析的潜在优化建议，供参考。

1. **ChatTTS 长文本分句合成**：按 `。！？` 切分讲稿为短句，逐句推理后 `torch.cat` 拼接，彻底解决丢字问题。
2. **升级语音克隆方案**：考虑集成 **GPT-SoVITS** 或 **CosyVoice**，它们在零样本克隆的还原度上远超 ChatTTS 0.2.1。
3. **数字智能转换**：引入 `cn2an` 库，将 `10` 正确转为 `十`、`100` 转为 `一百`。
4. **WebSocket 实时进度**：前端通过 WebSocket 接收后端的合成/渲染进度，替代当前的无反馈 loading。
5. **任务队列**：引入 Celery 或 RQ，支持多用户并发排队。
6. **配置外置**：将 Azure Key、布局参数等移至 `.env` 或 `config.yaml`。
7. **FFmpeg 滤镜安全**：为 `build_random_filter` 增加 `duration < 1.2` 条件下禁用滤镜的保护逻辑。
