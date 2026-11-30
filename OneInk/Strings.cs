/*
 *  Strings - Localization for OneInk
 *  Supports: Chinese (zh-CN), English (en-US)
 */

using System;
using System.Collections.Generic;
using System.Globalization;

namespace OneInk
{
    internal static class Strings
    {
        internal static readonly bool IsChinese =
            CultureInfo.CurrentUICulture.Name.StartsWith("zh", StringComparison.OrdinalIgnoreCase);

        // Dialog: Color Selection
        internal static string DialogTitle => IsChinese ? "选择墨迹颜色" : "Select Ink Color";
        internal static string DialogHeader => IsChinese
            ? "勾选要删除的颜色（可多选）："
            : "Check colors to delete (multi-select):";
        internal static string OkButton => IsChinese ? "删除所选颜色" : "Delete Selected Colors";
        internal static string CancelButton => IsChinese ? "取消" : "Cancel";
        internal static string NoSelection => IsChinese ? "请先选择至少一个颜色。" : "Please select at least one color.";
        internal static string NoSelectionTitle => IsChinese ? "未选择" : "No Selection";

        // MessageBox
        internal static string AppNotAvailable => IsChinese ? "OneNote 应用程序不可用。" : "OneNote application not available.";
        internal static string RetrieveFailed => IsChinese ? "无法获取页面内容。" : "Could not retrieve page content.";
        internal static string NoInkStrokes => IsChinese ? "当前页面没有墨迹。" : "No ink strokes found on the current page.";
        internal static string NoInkStrokesInSelection => IsChinese ? "所选区域内没有墨迹。" : "No ink strokes found in the selected area.";
        internal static string NoSelectionForDashed => IsChinese ? "请先选择要转换的墨迹（套索工具框选）" : "Please select ink strokes to convert (use lasso to select).";
        internal static string ErrorClear => IsChinese ? "清除墨迹时出错：{0}" : "Error clearing ink: {0}";
        internal static string ErrorDelete => IsChinese ? "按颜色删除墨迹时出错：{0}" : "Error deleting ink by color: {0}";
        internal static string ErrorDashed => IsChinese ? "转换为虚线墨迹时出错：{0}" : "Error converting to dashed ink: {0}";
        internal static string ErrorSmooth => IsChinese ? "平滑墨迹时出错：{0}" : "Error smoothing ink: {0}";
        internal static string ErrorAlign => IsChinese ? "对齐墨迹时出错：{0}" : "Error aligning ink: {0}";

        // Annotation mode
        internal static string ButtonColorEraserLabel => IsChinese ? "颜色橡皮" : "Color Eraser";
        internal static string ButtonColorEraserScreentip => IsChinese
            ? "按笔画擦除所选颜色的墨迹（保留同块其他颜色）"
            : "Erase strokes of the chosen color, keeping other colors in the same ink";
        internal static string ErrorColorEraser => IsChinese ? "颜色橡皮出错：{0}" : "Color eraser error: {0}";
        internal static string AnnotationBeginLabel => IsChinese ? "开启笔迹追踪" : "Start Ink Tracking";
        internal static string AnnotationEndLabel => IsChinese ? "结束笔迹追踪" : "End Ink Tracking";
        internal static string AnnotationBeginTip => IsChinese
            ? "开启后画的笔迹会在结束时询问是否保留"
            : "Strokes drawn after starting are offered for keep/discard when you finish";
        internal static string AnnotationStarted => IsChinese
            ? "笔迹追踪已开启。画完后再点一次「结束笔迹追踪」。"
            : "Ink tracking started. Click \"End Ink Tracking\" when done.";
        internal static string AnnotationNothingNew => IsChinese
            ? "追踪期间没有新增笔迹。"
            : "No new strokes were added during tracking.";
        internal static string AnnotationNothingNewButChanged => IsChinese
            ? "没有新增墨迹。\n\n检测到已有墨迹块被修改，但无法区分哪些笔画是新画的，因此未做处理。\n请在空白处绘制。"
            : "No new ink.\n\nSome existing ink was modified, but new strokes cannot be told apart, so nothing was touched.\nDraw on empty space.";
        internal static string AnnotationPageChanged => IsChinese
            ? "页面已切换，笔迹追踪快照已丢弃。"
            : "The page changed; the ink tracking snapshot was discarded.";
        internal static string AnnotationHostGone => IsChinese
            ? "OneNote 已关闭或失去响应，笔迹追踪已取消。"
            : "OneNote was closed or stopped responding; ink tracking was cancelled.";
        internal static string AnnotationPromptTitle => IsChinese ? "结束笔迹追踪" : "End Ink Tracking";
        internal static string AnnotationPrompt(int count) => IsChinese
            ? $"追踪期间新增了 {count} 笔。\n\n是：清除这些笔迹\n否：保留它们\n取消：继续追踪"
            : $"Added {count} stroke(s) during tracking.\n\nYes: discard them\nNo: keep them\nCancel: continue tracking";
        internal static string AnnotationCleared => IsChinese ? "已清除 {0} 笔追踪笔迹。" : "Discarded {0} tracked stroke(s).";
        internal static string AnnotationKept => IsChinese ? "已保留追踪笔迹。" : "Tracked strokes kept.";
        internal static string ErrorAnnotation => IsChinese ? "笔迹追踪出错：{0}" : "Ink tracking error: {0}";

        // Delete progress
        internal static string DeleteProgressTitle => IsChinese ? "OneInk 正在删除" : "OneInk - Deleting";
        internal static string DeleteProgressFormat => IsChinese ? "正在删除 {0}/{1} …" : "Deleting {0}/{1} …";
        internal static string RestartOneNoteHint => IsChinese
            ? "本次 OneNote 会话已删除大量墨迹，继续操作可能让 OneNote 变得不稳定甚至崩溃。\n\n建议先保存（Ctrl+S）并重启 OneNote，再继续清理。"
            : "A large number of ink objects have been deleted in this OneNote session. Continuing may make OneNote unstable or crash.\n\nConsider saving (Ctrl+S) and restarting OneNote before deleting more.";
        internal static string DeletePausedHostDegrading => IsChinese
            ? "OneNote 响应明显变慢，已暂停删除以免崩溃。\n\n已删除 {0}/{1} 个。建议保存后重启 OneNote，再继续清理剩余部分。"
            : "OneNote is slowing down; deletes were paused to avoid a crash.\n\nDeleted {0}/{1}. Save and restart OneNote, then clean up the rest.";
        internal static string DashedSuccess => IsChinese ? "已成功转换 {0} 个墨迹为虚线样式。" : "Converted {0} ink stroke(s) to dashed style.";
        internal static string PartialSelectionSplit => IsChinese
            ? "检测到只有一个墨迹容器，需要拆分后才能操作，是否拆分？"
            : "Only one ink container detected. It needs to be split before operation. Do you want to split?";
        internal static string PartialSelectionSplitTitle => IsChinese ? "拆分确认" : "Split Confirmation";
        internal static string PartialSelectionComplete => IsChinese
            ? "拆分完成，请重新选择墨迹进行操作。"
            : "Split complete. Please reselect the ink to proceed.";
        internal static string PartialSelectionCompleteTitle => IsChinese ? "提示" : "Information";
        internal static string PartialSelectionFailed => IsChinese
            ? "拆分失败，容器不可再拆。"
            : "Split failed. The container cannot be split further.";
        internal static string PartialSelectionFailedTitle => IsChinese ? "拆分失败" : "Split Failed";

        // Ribbon
        internal static string RibbonTabLabel => IsChinese ? "OneInk" : "OneInk";
        internal static string RibbonGroupLabel => IsChinese ? "墨迹工具" : "Ink Tools";
        internal static string ButtonClearInkLabel => IsChinese ? "清除全部墨迹" : "Clear All Ink";
        internal static string ButtonDeleteByColorLabel => IsChinese ? "按颜色删除" : "Delete by Color";
        internal static string ButtonToDashedLabel => IsChinese ? "转为虚线" : "To Dashed";
        internal static string ButtonSmoothLabel => IsChinese ? "平滑至" : "Smooth";
        internal static string ButtonSmoothCurveLabel => IsChinese ? "曲线" : "Curve";
        internal static string ButtonSmoothPolyLabel => IsChinese ? "折线" : "Polyline";
        internal static string ButtonAlignLabel => IsChinese ? "对齐" : "Align";
        internal static string ButtonAlignTopLabel => IsChinese ? "顶边对齐" : "Align Top";
        internal static string ButtonAlignBottomLabel => IsChinese ? "底边对齐" : "Align Bottom";
        internal static string ButtonAlignLeftLabel => IsChinese ? "左边对齐" : "Align Left";
        internal static string ButtonAlignRightLabel => IsChinese ? "右边对齐" : "Align Right";
        internal static string ButtonClearInkScreentip => IsChinese ? "删除所选区域（或整页）的所有墨迹" : "Remove ink strokes from selection or entire page";
        internal static string ButtonDeleteByColorScreentip => IsChinese ? "按所选颜色删除所选区域（或整页）的墨迹" : "Delete ink strokes by color from selection or entire page";
        internal static string ButtonToDashedScreentip => IsChinese ? "将墨迹转换为虚线样式" : "Convert ink strokes to dashed lines";
        internal static string ButtonSmoothCurveScreentip => IsChinese ? "将墨迹转换为平滑的贝塞尔曲线" : "Convert ink strokes to smooth Bezier curves";
        internal static string ButtonSmoothPolyScreentip => IsChinese ? "将墨迹转换为保留转角的折线" : "Convert ink strokes to simplified polylines preserving corners";
        internal static string ButtonAlignTopScreentip => IsChinese ? "将所选墨迹顶边对齐到第一个所选墨迹" : "Align top edges of selected ink to the first selected ink";
        internal static string ButtonAlignBottomScreentip => IsChinese ? "将所选墨迹底边对齐到第一个所选墨迹" : "Align bottom edges of selected ink to the first selected ink";
        internal static string ButtonAlignLeftScreentip => IsChinese ? "将所选墨迹左边对齐到第一个所选墨迹" : "Align left edges of selected ink to the first selected ink";
        internal static string ButtonAlignRightScreentip => IsChinese ? "将所选墨迹右边对齐到第一个所选墨迹" : "Align right edges of selected ink to the first selected ink";
        internal static string ButtonDenseScreentip => IsChinese ? "密集虚线" : "Dense dashed lines";
        internal static string ButtonSparseScreentip => IsChinese ? "稀疏虚线" : "Sparse dashed lines";

        // Ribbon: Dashed Density
        internal static string DashedDense => IsChinese ? "密集" : "Dense";
        internal static string DashedMedium => IsChinese ? "中等" : "Medium";
        internal static string DashedSparse => IsChinese ? "稀疏" : "Sparse";
    }
}
