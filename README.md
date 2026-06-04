# book-title-ocr

AI 驱动的书籍封面标题识别工具 — OCR + VLM 提取书名，生成带缩略图的 Excel 表格。

## 功能

- **图片 → Excel**：将 `book-images/` 文件夹下的封面照片嵌入 Excel，并自动识别书名
- **两步识别**：DeepSeek-OCR 提取文字 → Qwen2.5-7B 提取书名，准确率 99%+
- **VL 模型补漏**：OCR 失败的封面自动用 Qwen3-VL 等视觉模型重试
- **断点续传**：中断后重新运行自动跳过已处理项，进度保存在 `progress.json`
- **并发处理**：可配置并发数，大幅提升速度
- **HEIC 支持**：原生支持 iPhone 拍摄的 HEIC 格式照片

## 快速开始

### 1. 准备图片

将书籍封面照片放入 `book-images/` 文件夹（支持 HEIC / JPG / PNG 等格式）。

### 2. 安装依赖

```bash
pip install openpyxl pillow pillow-heif openai
```

### 3. 设置 API Key

在 [SiliconFlow](https://cloud.siliconflow.cn) 注册并获取 API Key：

```bash
export SILICONFLOW_API_KEY=your-api-key
```

### 4. 运行

```bash
# 完整流程：嵌入图片 → 识别书名
python process_books.py --api-key $SILICONFLOW_API_KEY --workers 10

# 仅嵌入图片，跳过识别
python process_books.py --init-only

# 用 VL 模型重新识别失败的书名
python process_books.py --api-key $SILICONFLOW_API_KEY \
    --retry-unrecognized --model Qwen/Qwen3-VL-32B-Instruct
```

## 参数说明

| 参数 | 默认值 | 说明 |
|------|--------|------|
| `--init-only` | - | 仅创建含图片的 Excel |
| `--names-only` | - | 仅识别书名（需已存在 Excel） |
| `--api-key` | `$SILICONFLOW_API_KEY` | SiliconFlow API Key |
| `--model` | `deepseek-ai/DeepSeek-OCR` | OCR / VL 模型名称 |
| `--title-model` | `Qwen/Qwen2.5-7B-Instruct` | 提取书名的文本模型 |
| `--workers` | `5` | 并发数 |
| `--reset` | - | 清除进度缓存，全部重新识别 |
| `--retry-unrecognized` | - | 用 VL 模型重试"无法识别"的行 |

## 工作流程

```
book-images/   →   Phase 1: 嵌入 Excel   →   Phase 2: AI 识别书名
  IMG_0001.HEIC      id | 书名 | 图片           DeepSeek-OCR → 提取文字
  IMG_0002.HEIC      ...                         Qwen2.5-7B → 提取书名
  IMG_0003.HEIC      
                     books.xlsx  ←  最终输出
                     progress.json ← 断点缓存
```

### 识别流程

```
首次识别（默认）
  DeepSeek-OCR（Free OCR）→ 提取封面所有文字
       ↓
  Qwen2.5-7B（文本 LLM）→ 从文字中挑出书名

失败重试（--retry-unrecognized）
  Qwen3-VL / GLM-4.5V（视觉模型）→ 直接理解图片，输出书名
```

## 依赖模型

所有模型通过 [SiliconFlow API](https://docs.siliconflow.cn) 调用（OpenAI 兼容协议）：

| 角色 | 模型 |
|------|------|
| OCR 文字提取 | `deepseek-ai/DeepSeek-OCR` |
| 书名识别 | `Qwen/Qwen2.5-7B-Instruct` |
| 失败重试（推荐） | `Qwen/Qwen3-VL-32B-Instruct` |
| 通用视觉（可选） | `deepseek-ai/DeepSeek-OCR` |

## License

MIT
