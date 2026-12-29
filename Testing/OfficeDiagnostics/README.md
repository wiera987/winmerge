# OfficeのCOM起動失敗とプロセス残留の調査

PR #3875 の 4ab71c591 を基にした調査専用版。通常の比較には使わないでください。

## 使い方

1. WinMergeを終了し、検証用のポータブル版を別フォルダーに用意します。元の MergePlugins は退避用にコピーしておきます。
2. このブランチの [Plugins/dlls](../../Plugins/dlls) から対象の .sct を検証用の MergePlugins に上書きします。Excelだけの調査なら CompareMSExcelFiles.sct だけで十分です。ほかに CompareMSWordFiles.sct、CompareMSPowerPointFiles.sct、CompareMSVisioFiles.sct があります。ビルド不要です。
3. プロセス残留も調べる場合は、比較開始前に下記の監視をどちらか一つだけ開始します。可能なら他のOffice作業と時間を分けます。
4. 検証用WinMergeで信頼できるテスト文書を内容比較します。最初に1組で展開ログの START を確認してから、問題のフォルダー比較を行います。ログが出ない場合は展開プラグインの選択、同名の別コピー、保存先への書き込み権限を確認してください。
5. 比較後しばらく待ち、WinMergeを閉じ、その後も30秒ほど観測してから Ctrl+C で監視を停止します。終了時刻をメモします。復旧は検証用コピーを使い終えるか、退避したファイルを戻します。

## 任意の監視

このREADMEのあるディレクトリで、社内で実行が許可されている方式を選びます。管理者権限や実行ポリシーの変更は不要です。

- PowerShell 7 では `pwsh -NoProfile -File .\Watch-Office.ps1` 。同じセッションを約250ms間隔で確認し、生存中は約1秒ごとに記録します。時間指定は `-Seconds 300` です。
- Windows Script Host と WMI が使用可能なら `cscript //nologo Watch-Office.js` 。約1秒間隔で、参照可能な他セッションも含みます。時間指定は `cscript //nologo Watch-Office.js 300` です。

いずれもOfficeプロセスを強制終了しません。監視を開始するたびに新しいファイルを作成します。

## ログの読み方

保存先は **%LOCALAPPDATA%\WinMergeOfficeDiagnostics** です。UTF-16LEのTSVで時刻はUnixミリ秒です。フルパス、例外内容、プロセス情報を含みます。社外に持ち出す前に社内規定を確認し、必要箇所を匿名化してください。自動削除はありません。

- CompareMS*.tsv はプラグインインスタンス別です。各行は時刻、ファイル内の呼び出し番号、イベント、処理段階、経過ミリ秒、詳細の順です。START に入力パス、END に成否と合計時間を記録します。合計にはダイアログの応答待ちも含みます。
- Create はApplication生成、Open は文書を開く処理、Extract は抽出、Close は文書を閉じる処理、Quit は終了要求、GC は既存のガベージコレクションです。BEGIN と OK を照合します。ERROR、CLEANUP_ERROR、FAILURE、DIALOG に同じ例外が重複する場合があります。元から内部で処理されるすべての例外は記録しません。ログの書き込み失敗は展開を止めません。
- PowerPoint は元の実装に従いプラグイン終了時にプレゼンテーションがない場合に Quit を呼ぶため、END より後に記録されることがあります。
- processes-*.tsv または wmi-*.tsv は監視結果です。BASELINE は開始時点で既存、NEW は新たに観測、ALIVE は生存、GONE は観測から消えた時刻です。PIDと開始時刻を組にして追跡します。PowerShell版の start_ms はUnixミリ秒、WMI版の creation_dmtf はWMI日時です。
- Excelの HWND と PowerShell版の main_hwnd は一致すれば照合の参考になります。非表示時は0や不一致もあります。Quit の OK 後も同じプロセスが ALIVE なら残留候補です。GONE との差は終了遅延の概算です。短命なプロセスの見逃し、他のOffice操作や観測エラーによる誤認があり得ます。残留だけで障害の原因や所有者は断定できません。
