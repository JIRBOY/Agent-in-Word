/* global Office */

/**
 * Ribbon 命令处理器
 * manifest.xml 中 Action type=ExecuteFunction 的函数在这里定义
 */

// 快速排版：获取选中文本，发送给 AI 分析
function quickFormat(event: Office.AddinCommands.Event) {
  Office.context.document.getSelectedDataAsync(
    Office.CoercionType.Text,
    (result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        const selectedText = result.value as string;
        if (selectedText) {
          // 通过 localStorage 传递消息给 Task Pane
          localStorage.setItem('claude-in-word-pending-message', `请分析以下选中文本并给出排版建议：\n\n${selectedText}`);
        } else {
          localStorage.setItem('claude-in-word-pending-message', '请分析当前文档的整体排版情况，并给出改进建议。');
        }
      }
      event.completed();
    }
  );
}

// 注册为全局函数，供 manifest.xml 调用
(window as any).quickFormat = quickFormat;

Office.onReady(() => {
  // 命令函数注册完成
});
