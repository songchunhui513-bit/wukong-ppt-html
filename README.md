# AI 智能助手工具调研 PPT

> 深蓝金融风 · 交易平台 AI 应用全景扫描

🔗 **在线演示**: [https://ai-assistant-research.vercel.app](https://ai-assistant-research.vercel.app)

## 预览

10 页专业 PPT，覆盖 AI Agent、投研助手、平台对比、专家访谈、用户反馈、趋势展望等主题。

## 设计风格

- **主色调**: 深空蓝 `#0c0e1a` + 琥珀金 `#e0af68`
- **特效**: 扫描线、环境光晕、霓虹渐变文字、Canvas 粒子动画
- **字体**: Inter / JetBrains Mono / Noto Sans SC

## 使用方式

### 本地预览

```bash
python3 -m http.server 8888
# 打开 http://localhost:8888
```

### 快捷键

| 按键 | 功能 |
|------|------|
| `→` / `Space` | 下一页 |
| `←` | 上一页 |
| `F` | 全屏 |
| `T` | 切换主题 |

## 文件结构

```
.
├── index.html          # PPT 主文件
├── style.css           # 自定义样式（深蓝金融风）
├── assets/
│   ├── base.css        # 基础布局
│   ├── fonts.css       # 字体引入
│   ├── runtime.js      # 键盘导航 + 翻页
│   ├── themes/         # 主题文件
│   └── animations/     # CSS 动画 + Canvas FX
└── start.sh            # 一键启动脚本
```

## 技术栈

基于 [html-ppt](https://github.com/lewislulu/html-ppt-skill) 静态演示引擎，纯 HTML/CSS/JS，零构建步骤。
