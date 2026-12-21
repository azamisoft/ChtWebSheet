export const RAG_LANGUAGES = { ja: "日本語", zh: "中文", en: "English" };
const messages = {
  batchMenu: ["RAG データを一括エクスポート", "批量导出RAG数据", "Batch Export RAG Data"],
  selectFiles: ["ファイルを選択…", "选择文件…", "Select files…"],
  selectFolder: ["フォルダーを選択…", "选择文件夹…", "Select folder…"],
  recursive: ["サブフォルダーを含める", "包含子文件夹", "Include subfolders"],
  clearFiles: ["一覧をクリア", "清空列表", "Clear list"],
  sourceFiles: ["入力ファイル", "源文件", "Source files"],
  outputFolder: ["出力フォルダー", "输出文件夹", "Output folder"],
  chooseOutput: ["出力先を選択…", "选择输出位置…", "Choose destination…"],
  noOutput: ["出力フォルダーを選択してください", "请选择输出文件夹", "Choose an output folder"],
  noFiles: ["ファイルまたはフォルダーを選択してください。", "请选择文件或文件夹。", "Select files or a folder."],
  fileCount: ["対象 {count} ファイル", "共 {count} 个文件", "{count} source files"],
  batchDescription: ["CWS HTML / Excel（.html, .htm, .xls, .xlsx, .xlsm）に対応。各ファイルから JSONL と Markdown を含む ZIP を1つ出力します。同名ファイルは連番で区別します。", "支持 CWS HTML / Excel（.html、.htm、.xls、.xlsx、.xlsm）。每个文件导出一个含 JSONL 和 Markdown 的 ZIP，同名文件自动编号。", "Supports CWS HTML / Excel (.html, .htm, .xls, .xlsx, .xlsm). Each source becomes one ZIP containing JSONL and Markdown. Duplicate names receive a numbered suffix."],
  batchSourceNote: ["保存済みの内容と数式の計算結果を使用します。現在のブックの未保存編集は含みません。", "使用文件中已保存的内容和公式计算结果，不包含当前工作簿的未保存编辑。", "Uses saved file contents and cached formula results. Unsaved edits in the current workbook are not included."],
  folderFallback: ["この環境では出力フォルダーを選択できないため、ZIP を1つずつダウンロードします。", "当前环境不支持选择输出文件夹，将逐个下载 ZIP。", "This environment cannot select an output folder. ZIPs will be downloaded individually."],
  scanning: ["フォルダーを確認中…", "正在扫描文件夹…", "Scanning folder…"],
  scanFailed: ["入力ファイルを取得できませんでした。{error}", "无法读取源文件列表。{error}", "Could not read the source list. {error}"],
  noSupportedFiles: ["対応するファイルがありません。", "没有支持的文件。", "No supported files were found."],
  fileStatus: ["状態", "状态", "Status"],
  outputFile: ["出力ファイル", "输出文件", "Output file"],
  queued: ["待機", "等待", "Queued"],
  reading: ["読み込み中", "正在读取", "Reading"],
  converting: ["変換中", "正在转换", "Converting"],
  writing: ["書き込み中", "正在写入", "Writing"],
  done: ["完了", "完成", "Exported"],
  batchReview: ["完了・要確認", "完成，需检查", "Exported; review needed"],
  batchFailed: ["失敗", "失败", "Failed"],
  notProcessed: ["未処理", "未处理", "Not processed"],
  stop: ["停止", "停止", "Stop"],
  stopping: ["停止中… 書き込み中の ZIP は完了してから停止します。", "正在停止… 已开始写入的 ZIP 将完成后停止。", "Stopping… A ZIP already being written will finish first."],
  batchProgress: ["{current} / {total}：{name}", "{current} / {total}：{name}", "{current} / {total}: {name}"],
  batchComplete: ["完了：出力 {exported}、失敗 {failed}、未処理 {remaining}。", "导出结束：成功 {exported}，失败 {failed}，未处理 {remaining}。", "Finished: {exported} exported, {failed} failed, {remaining} not processed."],
  batchStopped: ["停止：出力 {exported}、失敗 {failed}、未処理 {remaining}。", "已停止：成功 {exported}，失败 {failed}，未处理 {remaining}。", "Stopped: {exported} exported, {failed} failed, {remaining} not processed."],
  menu: ["RAG データをエクスポート", "导出 RAG 数据", "Export RAG Data"],
  language: ["表示言語", "显示语言", "Language"],
  destination: ["出力先", "导出位置", "Destination"],
  downloads: ["ダウンロード", "下载", "Downloads"],
  desktop: ["デスクトップ", "桌面", "Desktop"],
  documents: ["ドキュメント", "文档", "Documents"],
  computer: ["この PC", "此电脑", "This PC"],
  browserDestination: ["ブラウザーのダウンロード先", "浏览器默认下载位置", "Browser download location"],
  browse: ["参照…", "浏览…", "Browse…"],
  filename: ["ファイル名", "文件名", "File name"],
  files: ["出力ファイル", "导出文件", "Exported files"],
  jsonl: ["検索用データ", "检索数据", "Retrieval data"],
  markdown: ["閲覧用ドキュメント", "阅读文档", "Readable document"],
  export: ["エクスポート", "导出", "Export"],
  cancel: ["キャンセル", "取消", "Cancel"],
  close: ["閉じる", "关闭", "Close"],
  description: ["JSONL と Markdown を ZIP にまとめて出力します。取り消し線付きの内容と非表示の内容は除外します。", "将 JSONL 和 Markdown 打包为 ZIP。默认排除带删除线和隐藏的内容。", "Export JSONL and Markdown together as a ZIP. Struck-through and hidden content is excluded by default."],
  fallback: ["出力先を参照で選択しない場合は、ブラウザーのダウンロード先に出力します。", "未通过浏览选择位置时，将导出到浏览器默认下载位置。", "Without a selected destination, the ZIP goes to your browser's download location."],
  pickerUnavailable: ["このブラウザーでは出力先を選択できません。ZIP をダウンロードします。", "此浏览器不支持直接选择位置，将下载 ZIP 文件。", "This browser cannot select a destination. The ZIP will be downloaded."],
  pickerError: ["出力先を選択できませんでした。{error}", "无法选择导出位置。{error}", "Could not select the destination. {error}"],
  exporting: ["RAG データを作成中…", "正在生成 RAG 数据…", "Preparing RAG data…"],
  complete: ["{name} をエクスポートしました。", "已导出 {name}。", "Exported {name}."],
  failed: ["エクスポートできませんでした。{error}", "导出失败。{error}", "Export failed. {error}"],
  empty: ["エクスポートできる内容がありません。", "没有可导出的内容。", "There is no content to export."],
  workerError: ["エクスポート処理を開始できませんでした。", "无法启动导出处理。", "Could not start the export process."],
  summary: ["{units} ユニット。取り消し線の除外 {struck} 件。", "共 {units} 个检索单元，排除删除线内容 {struck} 处。", "{units} retrieval units; {struck} struck-through entries excluded."],
  review: ["要確認：未確定の領域 {regions} 件、未接続の線 {lines} 本、内容未解析の画像 {images} 点、未収録のセル {cells} 個。", "需检查：结构未确定的区域 {regions} 处、未识别连接的线 {lines} 条、未解析内容的图片 {images} 张、未收录的单元格 {cells} 个。", "Review needed: {regions} uncertain regions, {lines} unresolved lines, {images} images with unread content, {cells} uncovered cells."],
  uncertain: ["構造を確定できない領域（原文を保持）", "结构未确定的区域（已保留原文）", "Regions with uncertain structure (original text retained)"],
  sourcePreserved: ["構造を確定できないため、原文を保持しています。", "无法确定结构，已保留原文。", "The structure is uncertain; original content is retained."],
  unresolved: ["接続を確認できない線", "未确认连接关系的线", "Lines with unresolved connections"],
};

export function ragLanguage(value) {
  const lang = String(value || "").toLowerCase().split(/[-_]/)[0];
  return Object.hasOwn(RAG_LANGUAGES, lang) ? lang : "ja";
}

/**
 * The language a RAG dialog opens in. It is the CWS interface language (`uiLocale`: ja, en or
 * zh-CN), unless the user picked another one in a dialog while that interface language was in
 * use: `stored` is that choice as saved by ragLanguagePreference. A choice no longer applies once
 * the interface language changes. Values saved before this rule (a bare language) are ignored.
 */
export function ragPreferredLanguage(stored, uiLocale) {
  const ui = ragLanguage(uiLocale);
  try {
    const saved = JSON.parse(stored);
    if (saved && saved.ui === ui && Object.hasOwn(RAG_LANGUAGES, saved.language)) return saved.language;
  } catch { /* nothing saved, or a value from before */ }
  return ui;
}

export function ragLanguagePreference(language, uiLocale) {
  return JSON.stringify({ language: ragLanguage(language), ui: ragLanguage(uiLocale) });
}

export function ragMessage(language, key, values = {}) {
  const template = messages[key]?.[{ ja: 0, zh: 1, en: 2 }[ragLanguage(language)]] || key;
  return template.replace(/\{(\w+)\}/g, (all, name) => String(values[name] ?? all));
}
