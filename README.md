<!-- 语言选择 Language Selector -->
<!-- 点击以下链接切换语言 / Click below to switch language -->
<!-- [中文](#中文) · [English](#english) -->

<h1 align="center">WordImagePreview</h1>
<p align="center">Word 图片双击预览增强插件<br>Double-click image preview add-in for Microsoft Word</p>

<p align="center">
  <a href="#中文">中文</a> · <a href="#english">English</a>
</p>

<hr>

<h2 id="中文">中文</h2>

> 灵感源自 [SpaceMiao/WordPictureAddIn](https://github.com/SpaceMiao/WordPictureAddIn)，在此基础上增加了图片浏览、旋转、另存原图等功能。

## 功能介绍

| 功能 | 操作方式 | 说明 |
|------|----------|------|
| **双击预览** | 双击 Word 中任意图片 | 全屏半透明遮罩层，高清预览 |
| **缩放** | 鼠标滚轮 | 以鼠标位置为中心缩放，范围 0.1x ~ 8.0x |
| **拖拽平移** | 鼠标拖拽 | 按住图片拖动查看不同区域 |
| **图片浏览** | 工具栏 ◀▶ 或键盘 ← → | 逐张浏览文档中所有图片，左上角显示计数 |
| **旋转** | 工具栏旋转按钮或按 R | 每次旋转 90°（0°→90°→180°→270°） |
| **标注工具** | 工具栏切换 ToggleButton | 直线、矩形、圆形、箭头、文字标注 |
| **标注吸附** | Shift + 拖拽 | 直线/箭头吸附8方向，矩形/圆形约束正方形 |
| **撤销标注** | Ctrl+Z | 逐次撤销最后一条标注 |
| **恢复比例** | 工具栏还原按钮 | 回到图片原始比例和位置 |
| **保存（含标注）** | 保存按钮 | 导出当前带标注的图片为 PNG/JPG/BMP |
| **另存原图** | 另存原图按钮 | 导出不含标注的原始图片 |

## 快捷键速查

| 快捷键 | 功能 |
|--------|------|
| **鼠标滚轮** | 缩放图片 |
| **鼠标拖拽** | 移动图片 |
| **← →** | 上一张 / 下一张图片 |
| **R** | 旋转 90° |
| **Ctrl+Z** | 撤销标注 |
| **Shift+拖拽** | 标注时启用吸附约束 |
| **Esc** | 关闭预览 |

## 安装方法

### 方法一：Visual Studio 编译安装（推荐）

1. 安装 [Visual Studio 2022](https://visualstudio.microsoft.com/)（社区版免费），勾选"Office/SharePoint 开发"工作负载
2. 安装 [VSTO Runtime](https://www.microsoft.com/download/details.aspx?id=56961)（通常随 Office 自动安装）
3. 用 VS 打开 `WordImagePreview.slnx`
4. F5 调试运行，或生成 Release 后双击 `setup.exe` 安装

### 方法二：发布包安装

1. 在 VS 中右键项目 → 发布 → 选择本地路径
2. 将生成的 `setup.exe` 或 `.vsto` 文件分发给用户
3. 双击运行，按提示完成安装

### 卸载

Windows 设置 → 应用 → 找到 "WordImagePreview" → 卸载

## 编译环境

| 项目 | 要求 |
|------|------|
| IDE | Visual Studio 2022 / 2019 |
| 框架 | .NET Framework 4.7.2 |
| Office | Word 2013 或更高版本（桌面版） |
| 运行时 | VSTO Runtime 4.0+ |

## 项目结构

```
WordImagePreview/
├── WordImagePreview.slnx          # 解决方案文件
├── WordImagePreview.csproj        # 项目文件
├── ThisAddIn.cs                   # VSTO 插件入口（事件钩子、图片捕获、导航逻辑）
├── ImagePreviewWindow.xaml        # WPF 预览窗口界面（工具栏布局）
├── ImagePreviewWindow.xaml.cs     # WPF 预览窗口逻辑（缩放、拖拽、标注、旋转）
├── Properties/
│   ├── AssemblyInfo.cs            # 程序集信息
│   ├── Resources.resx             # 资源文件
│   └── Settings.settings          # 设置文件
└── README.md                      # 本文件
```

## 技术说明

- **图片捕获**：通过 COM 接口 `Selection.EnhMetaFileBits` 提取选中图片的 EMF 字节流，转为 GDI+ Bitmap，非剪贴板方式，保证原始分辨率。
- **图片渲染**：GDI+ `LockBits` 直拷像素到 WPF `BitmapSource`，跳过 PNG 编解码。
- **导航缓存**：首次访问图片时捕获并缓存，翻回已看图片瞬时响应。
- **异步弹窗**：双击时立即 Show 空窗口，图片内容异步加载，避免 Word 主线程卡顿。

<hr>

<h2 id="english">English</h2>

> Inspired by [SpaceMiao/WordPictureAddIn](https://github.com/SpaceMiao/WordPictureAddIn), with additional features: image browsing, rotation, save original.

## Features

| Feature | How | Description |
|---------|-----|-------------|
| **Double-click preview** | Double-click any image | Fullscreen overlay with high-res preview |
| **Zoom** | Mouse wheel | Zoom around cursor, 0.1x ~ 8.0x |
| **Pan** | Click & drag | Drag image to view different areas |
| **Browse images** | ◀▶ buttons or ← → keys | Navigate through all document images |
| **Rotate** | Rotate button or R key | Rotate 90° per step |
| **Annotate** | Toolbar toggle buttons | Line, rectangle, ellipse, arrow, text |
| **Shift-snap** | Shift + drag | Snap lines to 8 directions, rectangles to square |
| **Undo** | Ctrl+Z | Undo last annotation |
| **Reset view** | Reset button | Restore original size & position |
| **Save (annotated)** | Save button | Export with annotations (PNG/JPG/BMP) |
| **Save original** | Save original button | Export without annotations |

## Shortcuts

| Shortcut | Action |
|----------|--------|
| **Mouse wheel** | Zoom |
| **Mouse drag** | Pan |
| **← →** | Previous / Next image |
| **R** | Rotate 90° |
| **Ctrl+Z** | Undo annotation |
| **Shift+drag** | Snap constraint while annotating |
| **Esc** | Close preview |

## Build Requirements

| Requirement | Details |
|-------------|---------|
| IDE | Visual Studio 2022 / 2019 |
| Framework | .NET Framework 4.7.2 |
| Office | Word 2013+ (Desktop) |
| Runtime | VSTO Runtime 4.0+ |

## Installation

Open `WordImagePreview.slnx` in Visual Studio, press F5 to debug, or publish for setup.exe.
