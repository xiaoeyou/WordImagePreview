// ============================================================
//  WordImagePreview — VSTO Word 插件核心入口
//  功能：双击图片全屏预览、标注、旋转、图片浏览导航
//  框架：VSTO (Visual Studio Tools for Office) + WPF
//  目标：.NET Framework 4.7.2 / Office 2013+
//  鸣谢：灵感源自 SpaceMiao/WordPictureAddIn
// ============================================================

using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using Microsoft.Office.Interop.Word;
using System.Windows;
using Office = Microsoft.Office.Core;

namespace WordImagePreview
{
    /// <summary>
    /// VSTO 插件主入口，管理 Word 事件钩子和预览窗口生命周期。
    /// </summary>
    public partial class ThisAddIn
    {
        // ---- WPF 预览窗口 ----
        private ImagePreviewWindow _previewWindow;

        // ---- 选中图片缓存（减少重复 COM 捕获） ----
        private string _cachedSelectionKey;
        private Image _cachedSelectionImage;

        // ---- 图片浏览导航 ----
        private List<ImageRef> _allImageRefs;              // 文档中所有图片引用列表
        private int _currentImageIndex = -1;                // 当前预览图片在列表中的索引
        private bool _isNavigating;                        // 是否正在导航中（防止重入）
        private Dictionary<string, Image> _navigationImageCache = new Dictionary<string, Image>(); // 导航缓存
        private string _lastDocumentPath;                   // 上次打开文档路径（检测切换）

        /// <summary>
        /// 文档中一张图片的唯一标识，包含类型（行内/浮动）和集合索引。
        /// </summary>
        private class ImageRef
        {
            public bool IsInline;    // true = 行内图片 InlineShape，false = 浮动图片 Shape
            public int Index;        // 在对应集合中的 1-based 索引
            public string GetKey() => IsInline ? "inline:" + Index : "shape:" + Index;
        }

        // ============================================================
        //  生命周期
        // ============================================================

        /// <summary>
        /// 插件启动：挂载 Word 事件，预创建 WPF 预览窗口。
        /// </summary>
        private void ThisAddIn_Startup(object sender, EventArgs e)
        {
            EnsureWpfApplication();
            EnsurePreviewWindow();
            Application.WindowSelectionChange += Application_WindowSelectionChange;
            Application.WindowBeforeDoubleClick += Application_WindowBeforeDoubleClick;
        }

        /// <summary>
        /// 插件卸载：移除事件钩子，关闭预览窗口，释放图像资源。
        /// </summary>
        private void ThisAddIn_Shutdown(object sender, EventArgs e)
        {
            Application.WindowSelectionChange -= Application_WindowSelectionChange;
            Application.WindowBeforeDoubleClick -= Application_WindowBeforeDoubleClick;

            if (_previewWindow != null)
            {
                _previewWindow.Close();
                _previewWindow = null;
            }

            ClearCachedSelectionImage();
            ClearNavigationCache();
        }

        // ============================================================
        //  Word 事件：选中变更 → 后台缓存选中图片（让双击时更快命中）
        // ============================================================

        /// <summary>
        /// 当用户在 Word 中选中不同内容时触发。如果选中的是图片，后台捕获并缓存。
        /// 这样双击事件触发时可以直接从缓存读取，无需再次走 COM 捕获流程。
        /// </summary>
        private void Application_WindowSelectionChange(Selection selection)
        {
            string selectionKey;
            if (!TryGetSelectionKey(selection, out selectionKey))
            {
                ClearCachedSelectionImage();
                return;
            }

            // 缓存命中，无需重新捕获
            if (selectionKey == _cachedSelectionKey && _cachedSelectionImage != null)
            {
                return;
            }

            var image = CaptureSelectionImage(selection);
            if (image == null)
            {
                ClearCachedSelectionImage();
                return;
            }

            ReplaceCachedSelectionImage(selectionKey, image);
        }

        // ============================================================
        //  Word 事件：双击图片 → 打开预览
        //  优化：先弹出空白窗口占位，再异步加载图片内容，避免阻塞 Word 主线程
        // ============================================================

        /// <summary>
        /// Word 双击事件处理。三步策略：
        ///   1. 立即 Show 空白预览窗口（不阻塞 Word UI）
        ///   2. 通过 Dispatcher.BeginInvoke 将图片加载放到下一帧执行
        ///   这样可以避免 Word 界面"卡住无响应"的感觉。
        /// </summary>
        private void Application_WindowBeforeDoubleClick(Selection selection, ref bool cancel)
        {
            try
            {
                string selectionKey;
                if (!TryGetSelectionKey(selection, out selectionKey))
                {
                    return;
                }

                // 第一步：立即弹出窗口（空壳），让用户看到反馈
                EnsurePreviewWindow();
                if (!_previewWindow.IsVisible)
                {
                    _previewWindow.Show();
                }

                // 第二步：异步加载图片 + 浏览数据
                System.Windows.Threading.Dispatcher.CurrentDispatcher.BeginInvoke(
                    System.Windows.Threading.DispatcherPriority.Background,
                    new Action(() => LoadAndShowPreview(selection, selectionKey)));
            }
            catch
            {
            }
        }

        /// <summary>
        /// 异步回调：捕获选中图片、收集文档图片列表、刷新预览窗口。
        /// </summary>
        private void LoadAndShowPreview(Selection selection, string selectionKey)
        {
            try
            {
                var image = TryGetCachedSelectionImage(selectionKey) ?? CaptureSelectionImage(selection);
                if (image == null)
                {
                    return;
                }

                RefreshImageCollection(selection);
                ShowPreview(image);
            }
            catch
            {
            }
        }

        // ============================================================
        //  辅助：判断选中内容是否为图片 + 生成缓存 Key
        // ============================================================

        /// <summary>
        /// 判断 Word 当前选中是否包含图片（行内图 InlineShape 或浮动图 Shape）。
        /// </summary>
        private static bool HasSelectedImage(Selection selection)
        {
            if (selection == null) return false;

            return selection.InlineShapes.Count > 0 ||
                   (selection.ShapeRange != null && selection.ShapeRange.Count > 0);
        }

        /// <summary>
        /// 为选中的图片生成一个唯一标识 Key，用于缓存查找。
        /// 行内图 Key 格式："inline:{起始位置}:{结束位置}:{宽度}:{高度}"
        /// 浮动图 Key 格式："shape:{Left}:{Top}:{Width}:{Height}"
        /// </summary>
        private static bool TryGetSelectionKey(Selection selection, out string selectionKey)
        {
            selectionKey = null;

            if (!HasSelectedImage(selection))
                return false;

            if (selection.InlineShapes.Count > 0)
            {
                var inlineShape = selection.InlineShapes[1];
                selectionKey = string.Format(
                    "inline:{0}:{1}:{2}:{3}",
                    selection.Range.Start,
                    selection.Range.End,
                    inlineShape.Width,
                    inlineShape.Height);
                return true;
            }

            if (selection.ShapeRange != null && selection.ShapeRange.Count > 0)
            {
                var shape = selection.ShapeRange[1];
                selectionKey = string.Format(
                    "shape:{0}:{1}:{2}:{3}",
                    shape.Left, shape.Top,
                    shape.Width, shape.Height);
                return true;
            }

            return false;
        }

        // ============================================================
        //  图片捕获：从 Word COM 接口提取选中图片的位图数据
        //  技术路径：Selection.EnhMetaFileBits（EMF 字节流）→ GDI+ Bitmap
        // ============================================================

        /// <summary>
        /// 将 Word 中选中的图片导出为 GDI+ Bitmap。
        /// 使用 EMetaFile 字节流而非剪贴板，确保获取原始分辨率。
        /// </summary>
        private static Image CaptureSelectionImage(Selection selection)
        {
            return TryCaptureSelectionImageViaEnhMetaFileBits(selection);
        }

        /// <summary>
        /// 通过 selection.EnhMetaFileBits 提取选中图片的字节流，
        /// 然后用 GDI+ 加载为 Bitmap。如果是行内图片会根据比例裁剪。
        /// </summary>
        private static Image TryCaptureSelectionImageViaEnhMetaFileBits(Selection selection)
        {
            try
            {
                if (selection == null) return null;

                // 获取 Word 生成的增强元文件字节流
                var bits = selection.EnhMetaFileBits as byte[];
                if (bits == null || bits.Length == 0) return null;

                // 从 EMF 字节流创建 GDI+ Bitmap
                using (var stream = new MemoryStream(bits))
                using (var bitmap = new Bitmap(stream))
                {
                    // 行内图片：根据实际宽高比裁剪（EMF 可能包含空白边距）
                    if (selection.Type == WdSelectionType.wdSelectionInlineShape &&
                        selection.InlineShapes.Count > 0)
                    {
                        var inlineShape = selection.InlineShapes[1];
                        var cropped = CropInlineShapeBitmap(bitmap, inlineShape);
                        if (cropped != null) return cropped;
                    }

                    return new Bitmap(bitmap);
                }
            }
            catch
            {
                return null;
            }
        }

        /// <summary>
        /// 根据行内图片的实际宽高比裁剪 EMF 导出的矩形区域。
        /// 防止导出图片两侧出现黑色/空白条。
        /// </summary>
        private static Image CropInlineShapeBitmap(Bitmap sourceBitmap, InlineShape inlineShape)
        {
            try
            {
                if (sourceBitmap == null || inlineShape == null) return null;
                if (inlineShape.Height <= 0 || inlineShape.Width <= 0)
                    return new Bitmap(sourceBitmap);

                // 根据宽高比计算实际需要的像素宽度
                var targetWidth = (int)Math.Round(sourceBitmap.Height * (inlineShape.Width / inlineShape.Height));
                targetWidth = Math.Max(1, Math.Min(targetWidth, sourceBitmap.Width));

                var cropRectangle = new System.Drawing.Rectangle(0, 0, targetWidth, sourceBitmap.Height);
                var croppedBitmap = new Bitmap(cropRectangle.Width, cropRectangle.Height);

                using (var graphics = Graphics.FromImage(croppedBitmap))
                {
                    graphics.DrawImage(sourceBitmap,
                        new System.Drawing.Rectangle(0, 0, croppedBitmap.Width, croppedBitmap.Height),
                        cropRectangle,
                        System.Drawing.GraphicsUnit.Pixel);
                }

                return croppedBitmap;
            }
            catch
            {
                return new Bitmap(sourceBitmap);
            }
        }

        // ============================================================
        //  显示预览窗口：设置图片、导航状态、回调委托
        // ============================================================

        /// <summary>
        /// 将图片加载到预览窗口，设置浏览导航状态。
        /// </summary>
        private void ShowPreview(Image image)
        {
            EnsurePreviewWindow();

            // 设置预览图片（GDI+ Bitmap → WPF BitmapSource）
            _previewWindow.SetImage(image);

            // 更新导航按钮状态和计数
            _previewWindow.SetNavigationState(
                hasPrevious: _currentImageIndex > 0,
                hasNext: _currentImageIndex < _allImageRefs.Count - 1,
                currentIndex: _currentImageIndex,
                totalCount: _allImageRefs.Count);

            // 绑定导航回调
            _previewWindow.NavigatePrevious = NavigateToPreviousImage;
            _previewWindow.NavigateNext = NavigateToNextImage;

            // 强制 WPF 立即完成布局和渲染
            _previewWindow.InvalidateVisual();
            _previewWindow.UpdateLayout();

            if (!_previewWindow.IsVisible)
            {
                _previewWindow.Show();
            }

            _previewWindow.Activate();
            _previewWindow.Focus();
        }

        // ============================================================
        //  图片浏览导航：遍历文档中所有图片
        //
        //  缓存策略：
        //   - 首次访问某图片时，通过 COM Select + Capture 捕获并存入 Dictionary
        //   - 再次翻回该图片时，直接从内存读取，零 COM 调用，瞬时响应
        //   - 切换到新文档时自动清空旧缓存
        // ============================================================

        /// <summary>
        /// 刷新当前文档的图片列表，同时定位当前选中图片在列表中的索引。
        /// 遍历所有 InlineShape（行内图片）和 Shape（浮动图片），筛选出图片类型。
        /// </summary>
        private void RefreshImageCollection(Selection selection)
        {
            var doc = Application.ActiveDocument;
            if (doc == null)
            {
                _allImageRefs = new List<ImageRef>();
                _currentImageIndex = -1;
                return;
            }

            // 检测文档是否切换（不同文档或关闭重开），切换时清空导航缓存
            var currentPath = doc.FullName;
            if (currentPath != _lastDocumentPath)
            {
                _lastDocumentPath = currentPath;
                ClearNavigationCache();
            }

            _allImageRefs = new List<ImageRef>();
            int currentInlineIdx = -1;
            int currentShapeIdx = -1;

            // 遍历行内图片（嵌入在文字流中的图片）
            if (selection.InlineShapes.Count > 0)
            {
                var selectedShape = selection.InlineShapes[1];
                for (int i = 1; i <= doc.InlineShapes.Count; i++)
                {
                    var s = doc.InlineShapes[i];
                    // 根据 Range.Start 匹配当前选中的行内图
                    if (s.Range.Start == selectedShape.Range.Start)
                    {
                        currentInlineIdx = i;
                    }
                    // 筛选图片类型的 InlineShape
                    if (s.Type == WdInlineShapeType.wdInlineShapePicture ||
                        s.Type == WdInlineShapeType.wdInlineShapeLinkedPicture ||
                        s.Type == WdInlineShapeType.wdInlineShapeLinkedOLEObject ||
                        s.Type == WdInlineShapeType.wdInlineShapeEmbeddedOLEObject)
                    {
                        _allImageRefs.Add(new ImageRef { IsInline = true, Index = i });
                    }
                }
            }

            // 遍历浮动图片（独立于文字流的 Shape 对象）
            if (selection.ShapeRange != null && selection.ShapeRange.Count > 0)
            {
                var selectedShape = selection.ShapeRange[1];
                for (int i = 1; i <= doc.Shapes.Count; i++)
                {
                    var s = doc.Shapes[i];
                    // 根据位置和尺寸匹配当前选中的浮动图
                    if (s.Left == selectedShape.Left && s.Top == selectedShape.Top &&
                        s.Width == selectedShape.Width && s.Height == selectedShape.Height)
                    {
                        currentShapeIdx = i;
                    }
                    // 筛选图片类型的 Shape
                    if (s.Type == Office.MsoShapeType.msoPicture ||
                        s.Type == Office.MsoShapeType.msoLinkedPicture)
                    {
                        _allImageRefs.Add(new ImageRef { IsInline = false, Index = i });
                    }
                }
            }

            // 在扁平列表中定位当前图片的索引
            for (int i = 0; i < _allImageRefs.Count; i++)
            {
                var r = _allImageRefs[i];
                if ((r.IsInline && r.Index == currentInlineIdx) ||
                    (!r.IsInline && r.Index == currentShapeIdx))
                {
                    _currentImageIndex = i;
                    break;
                }
            }
        }

        private void NavigateToPreviousImage()
        {
            NavigateToImage(_currentImageIndex - 1);
        }

        private void NavigateToNextImage()
        {
            NavigateToImage(_currentImageIndex + 1);
        }

        /// <summary>
        /// 导航到指定索引的图片。优先从缓存读取，缓存未命中时通过 COM 选中并捕获。
        /// </summary>
        private void NavigateToImage(int targetIndex)
        {
            if (_allImageRefs == null || targetIndex < 0 || targetIndex >= _allImageRefs.Count)
                return;

            _isNavigating = true;
            try
            {
                var doc = Application.ActiveDocument;
                if (doc == null) return;

                var ref_ = _allImageRefs[targetIndex];
                var key = ref_.GetKey();

                Image image = null;

                // 策略一：缓存命中 → 瞬时返回
                if (_navigationImageCache.TryGetValue(key, out var cached))
                {
                    image = new Bitmap(cached);
                }
                else
                {
                    // 策略二：缓存未命中 → COM Select + Capture
                    //   这是导航的主要耗时点，仅在首次访问某图片时走此路径
                    if (ref_.IsInline)
                    {
                        if (ref_.Index <= doc.InlineShapes.Count)
                            doc.InlineShapes[ref_.Index].Select();
                    }
                    else
                    {
                        if (ref_.Index <= doc.Shapes.Count)
                            doc.Shapes[ref_.Index].Select();
                    }

                    var selection = Application.Selection;
                    image = CaptureSelectionImage(selection);

                    // 存入缓存，下次访问直接命中
                    if (image != null)
                    {
                        _navigationImageCache[key] = new Bitmap(image);
                    }
                }

                _currentImageIndex = targetIndex;

                if (image != null)
                {
                    EnsurePreviewWindow();
                    _previewWindow.SetImage(image);
                    _previewWindow.SetNavigationState(
                        hasPrevious: _currentImageIndex > 0,
                        hasNext: _currentImageIndex < _allImageRefs.Count - 1,
                        currentIndex: _currentImageIndex,
                        totalCount: _allImageRefs.Count);
                }
            }
            catch
            {
            }
            finally
            {
                _isNavigating = false;
            }
        }

        /// <summary>
        /// 清空导航图片缓存，释放所有缓存的 GDI+ Bitmap。
        /// 在文档切换或插件关闭时调用。
        /// </summary>
        private void ClearNavigationCache()
        {
            foreach (var img in _navigationImageCache.Values)
            {
                img.Dispose();
            }
            _navigationImageCache.Clear();
        }

        // ============================================================
        //  选中图片缓存管理（用于 SelectionChange → DoubleClick 快速命中）
        // ============================================================

        private Image TryGetCachedSelectionImage(string selectionKey)
        {
            if (_cachedSelectionImage == null || selectionKey != _cachedSelectionKey)
                return null;

            return new Bitmap(_cachedSelectionImage);
        }

        private void ReplaceCachedSelectionImage(string selectionKey, Image image)
        {
            ClearCachedSelectionImage();
            _cachedSelectionKey = selectionKey;
            _cachedSelectionImage = image;
        }

        private void ClearCachedSelectionImage()
        {
            if (_cachedSelectionImage != null)
            {
                _cachedSelectionImage.Dispose();
                _cachedSelectionImage = null;
            }
            _cachedSelectionKey = null;
        }

        // ============================================================
        //  WPF 基础设施
        // ============================================================

        /// <summary>
        /// 确保 WPF Application 实例存在。
        /// VSTO 插件运行在 Word 进程中，需要手动初始化 WPF Application。
        /// </summary>
        private static void EnsureWpfApplication()
        {
            if (System.Windows.Application.Current == null)
            {
                new System.Windows.Application
                {
                    ShutdownMode = ShutdownMode.OnExplicitShutdown
                };
            }
        }

        /// <summary>
        /// 确保预览窗口实例存在（惰性创建）。
        /// </summary>
        private void EnsurePreviewWindow()
        {
            if (_previewWindow == null)
            {
                _previewWindow = new ImagePreviewWindow();
                _previewWindow.Closed += delegate
                {
                    _previewWindow = null;
                };
            }
        }

        // ============================================================
        //  VSTO 自动生成：勿手动修改
        // ============================================================
        #region VSTO 生成的代码

        private void InternalStartup()
        {
            Startup += ThisAddIn_Startup;
            Shutdown += ThisAddIn_Shutdown;
        }

        #endregion
    }
}
