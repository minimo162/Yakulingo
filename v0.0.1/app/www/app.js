'use strict';
const byId=id=>document.getElementById(id);

/* ---- 画面の言葉。t() は今の表示言語で文字になり、貼った先は切り替えのたびに書き直す */
const english={};
const untranslated=new Set();
let uiLang='ja';
class Phrase{
    constructor(ja,args){this.ja=ja;this.args=args;}
    toString(){
        let form=this.ja;
        if(uiLang==='en'){
            if(Object.hasOwn(english,form))form=english[form];
            else if(/[ぁ-んァ-ヶ一-龯]/.test(form))untranslated.add(form);
        }
        return typeof form==='function'?form(...this.args):form.replace(/\{(\d)(?:\|([^|}]*)\|([^}]*))?\}/g,(_,at,one,many)=>this.args[at]+(many?' '+(Number(this.args[at])===1?one:many):''));
    }
}
// 並べた語。英語ではどの区切りもカンマにする。
class Listed extends Phrase{
    toString(){return this.args.join(uiLang==='en'?', ':this.ja);}
}
const t=(ja,...args)=>ja instanceof Phrase || !ja?ja:new Phrase(ja,args);
// サーバーが返す決まった文。形で見分け、数や場所だけを差し込む。
class ServerPhrase extends Phrase{
    toString(){return uiLang==='en'?serverEnglish(this.ja):this.ja;}
}
const serverText=message=>message instanceof Phrase || !message?message:new ServerPhrase(message,[]);
const bindings=new Set(),phrases=new WeakMap();
const unbound=new FinalizationRegistry(ref=>bindings.delete(ref));
function put(node,key,value){
    if(key in node)node[key]=value;
    else node.setAttribute(key,value);
}
function bind(node,key,phrase){
    let own=phrases.get(node);
    if(!own){
        const ref=new WeakRef(node);
        phrases.set(node,own=new Map());
        bindings.add(ref);
        unbound.register(node,ref);
    }
    own.set(key,phrase);
    put(node,key,String(phrase));
}
function wording(phrase){
    const node=new Text();
    bind(node,'data',phrase);
    return node;
}
function say(node,value,key='textContent'){
    if(key==='textContent' && value instanceof Phrase){node.replaceChildren(wording(value));return;}
    if(value instanceof Phrase){bind(node,key,value);return;}
    phrases.get(node)?.delete(key);
    put(node,key,value);
}
function bindPage(){
    const japanese=/[ぁ-んァ-ヶ一-龯]/;
    const walker=document.createTreeWalker(document.body,NodeFilter.SHOW_ELEMENT|NodeFilter.SHOW_TEXT,
        node=>node.nodeType===1 && node.translate===false?NodeFilter.FILTER_REJECT:NodeFilter.FILTER_ACCEPT);
    while(walker.nextNode()){
        const node=walker.currentNode;
        if(node.nodeType===3){if(japanese.test(node.data))bind(node,'data',t(node.data));continue;}
        for(const key of ['aria-label','title','placeholder','alt','data-title']){
            const value=node.getAttribute(key);
            if(value && japanese.test(value))bind(node,key,t(value));
        }
    }
}
function setLanguage(value){
    if(uiLang===value)return;
    uiLang=value;
    document.documentElement.lang=value;
    for(const ref of bindings){
        const node=ref.deref();
        if(node)for(const [key,phrase] of phrases.get(node))put(node,key,String(phrase));
    }
    if(chat){drawHeadline();renderHistory();}
    window.dispatchEvent(new Event('language'));
}

/* ---- 英語の文言。{0|page|pages} は、数と、その数に合う語になる */
Object.assign(english,{
    'メニューを閉じる':'Close menu',
    'メニュー':'Menu',
    '閉じる':'Close',
    '新しく翻訳 (Ctrl+N)':'New translation (Ctrl+N)',
    '新しく翻訳':'New translation',
    '履歴を検索 (Ctrl+K)':'Search history (Ctrl+K)',
    '履歴を検索':'Search history',
    '履歴':'History',
    '履歴は終了時に消去されます':'History is cleared when you exit',
    'Copilot を準備中':'Preparing Copilot',
    '設定 (Ctrl+,)':'Settings (Ctrl+,)',
    '設定':'Settings',
    'サイドバーを開閉 (Ctrl+B)':'Toggle sidebar (Ctrl+B)',
    'サイドバーを開閉':'Toggle sidebar',
    '画面範囲を翻訳 (Ctrl+4)':'Translate a screen area (Ctrl+4)',
    'スナップショット':'Snapshot',
    '会話':'Conversation',
    '会話の内容':'Conversation content',
    '文章・資料を翻訳':'Translate text and documents',
    '最新の結果へ移動':'Go to the latest result',
    '画面範囲の確認':'Check the screen area',
    '選択した画面範囲':'Selected screen area',
    'この画像を業務版 M365 Copilot に送信します。画像の中の数値もそのまま送られます。':'This image will be sent to Microsoft 365 Copilot for work. Any numbers in it are sent as they are.',
    '送信して翻訳':'Send and translate',
    '範囲を選び直す':'Select again',
    'キャンセル':'Cancel',
    '編集を続ける':'Keep editing',
    '原文の言語':'Source language',
    '入れ替え':'Swap',
    '訳文の言語':'Target language',
    '文体':'Style',
    '短め（部分訳）':'Short (partial translation)',
    'Excelの一部や1文を、短く訳します':'Translate part of a worksheet or a single sentence briefly',
    '短め':'Short',
    '（部分訳）':' (partial)',
    '短め部分訳':'Short translation',
    '訳文の長さ':'Translation length',
    'さらに短く':'Shorter',
    'ちょうど良い短め':'Compact',
    '標準':'Standard',
    '行ごとに訳す':'Line by line',
    '上限':'Max',
    '自動':'Auto',
    '訳文の上限（半角の文字数、空欄で自動）':'Maximum length (in half-width characters, blank for automatic)',
    '字':'chars',
    '通常の翻訳に戻す':'Back to normal translation',
    '学習の種類':'Type of study',
    'レベル':'Level',
    '原本を見る':'View original',
    '添付ファイルを外す':'Remove the attached file',
    '体裁を自動調整して日英PDFを作成':'Fit the layout and create Japanese and English PDFs',
    'Copilot画像チェック':'Copilot image check',
    '入力':'Input',
    'ファイルを添付':'Attach a file',
    'モード':'Mode',
    '翻訳 (Ctrl+1)':'Translate (Ctrl+1)',
    '翻訳':'Translate',
    'チャット (Ctrl+2)':'Chat (Ctrl+2)',
    'チャット':'Chat',
    '学習 (Ctrl+3)':'Learn (Ctrl+3)',
    '学習':'Learn',
    '送信':'Send',
    '入力した文章とファイルを業務版 M365 Copilot に送信します':'Your text and files are sent to Microsoft 365 Copilot for work',
    'PDFの比較':'PDF comparison',
    '戻る':'Back',
    '表示':'View',
    '結果のみ':'Result only',
    'テキスト':'Text',
    '縮小':'Zoom out',
    'ズームを100%に戻す':'Reset zoom to 100%',
    '拡大':'Zoom in',
    'ページ全体を表示':'Show the whole page',
    '前のページ':'Previous page',
    '移動先のページ番号':'Page number to go to',
    '次のページ':'Next page',
    '段落を押して編集':'Click to edit',
    'ほかの形式で保存':'Save in another format',
    'PDFを書き出し':'Export PDF',
    'ページ一覧':'Pages',
    '原文':'Source',
    '元の PDF':'Source PDF',
    '訳文 ':'Translation ',
    '方眼紙ワークベンチ':'Grid sheet workbench',
    'PDF仕上がり比較':'PDF comparison',
    '（日 / 英）':' (JA / EN)',
    '方眼紙シート編集':'Edit grid sheet',
    '翻訳PDF':'Translated PDF',
    '原本PDF':'Original PDF',
    '翻訳Excel (.xlsx)':'Translated Excel (.xlsx)',
    '原本PDFと翻訳PDFを1つのZIPファイルに保存します':'Saves the original and translated PDFs in one ZIP file',
    '個別書き出し':'More exports',
    'PDFやExcelを1つずつ保存します':'Save a PDF or the workbook on its own',
    '日英PDFを両方書き出し':'Export both PDFs',
    '日英PDFを両方書き出し (.zip)':'Export both PDFs (.zip)',
    'ドロップして添付':'Drop to attach',
    '訳文を編集':'Edit translation',
    '編集パネルを閉じる':'Close the editing panel',
    '訳文':'Translation',
    '訳し直す':'Retranslate',
    '確認済みにする':'Mark as checked',
    '訳文を確定 (Ctrl+Enter)':'Confirm translation (Ctrl+Enter)',
    '訳文を確定':'Confirm',
    '検索結果':'Search results',
    '設定を検索':'Search settings',
    '設定の種類':'Setting categories',
    '設定の一覧に戻る':'Back to all settings',
    '一般':'General',
    '一致する設定がありません':'No matching settings',
    '表示言語':'Display language',
    'Enterキーの動作':'Enter key',
    '送信する':'Send',
    '改行する':'New line',
    '翻訳結果を自動でコピー':'Copy translations automatically',
    '金額の単位':'Currency units',
    '英訳での書き方です。1,200億円 = ':'How large yen amounts are written in English. JPY 120 billion = ',
    '億 (1,200 oku)':'oku (1,200 oku)',
    '十億 (120bn)':'bn (120bn)',
    'アニメーション':'Animation',
    'ウィンドウを閉じてもタスクトレイに常駐する':'Keep running in system tray when closed',
    '常駐時はトレイアイコンの右クリックから終了します':'To quit, right-click the tray icon',
    '外観':'Appearance',
    '配色モード':'Color mode',
    'システム':'System',
    'ライト':'Light',
    'ダーク':'Dark',
    'テーマ ':'Theme ',
    'テーマ':'Themes',
    'カスタムテーマ ':'Custom themes ',
    'テーマを追加':'Add theme',
    '名前':'Name',
    '例: 夕暮れ':'e.g. Dusk',
    '基本の色':'Base color',
    'アクセントの色':'Accent color',
    '背景の色づき':'Background tint',
    'ひかえめ':'Subtle',
    'ほんのり':'Soft',
    '鮮やか':'Vivid',
    'カスタムテーマ':'Custom themes',
    'Excel・PDF体裁':'Excel and PDF layout',
    '方眼紙を日英PDFに仕上げる':'Turn grid sheets into Japanese and English PDFs',
    'Excel を翻訳するとき、レイアウトに収まるよう自動で整え、原本と翻訳の PDF も作ります。オフにすると書式を変えずに翻訳します':'When translating Excel files, fits the text to the layout and also creates PDFs of the original and the translation. When off, formatting is left unchanged',
    '数値を伏せた仕上がり画像を業務版 M365 Copilot に送り、文字切れや重なりを確かめます':'Sends an image of the result, with numbers masked, to Microsoft 365 Copilot for work to look for cut-off or overlapping text',
    '送信前に画像を確認':'Check the image before sending',
    'オフにすると確認画面を出さず業務版 M365 Copilot に画像を送信します':'When off, the image is sent to Microsoft 365 Copilot for work without a confirmation screen',
    'グローバルショートカット ':'Global shortcut ',
    '読み上げ':'Read aloud',
    '読み上げ速度':'Reading speed',
    'ゆっくり':'Slow',
    '速い':'Fast',
    'テスト再生':'Test playback',
    '日本語':'Japanese',
    '英語':'English',
    'カスタム文体 ':'Custom styles ',
    '文体を追加':'Add style',
    '例: 社内報':'e.g. Newsletter',
    '説明（任意）':'Description (optional)',
    '例: 社内報の記事向け':'e.g. For company newsletter articles',
    '指示':'Instructions',
    '例: 専門用語をかみくだき、親しみやすい常体で書く':'e.g. Explain technical terms simply, in a friendly tone',
    'プリセット':'Presets',
    '用語集':'Glossary',
    '登録用語':'Terms',
    '日本語・英語で絞り込む':'Filter by Japanese or English',
    '用語を絞り込む':'Filter terms',
    '接続と更新':'Connection & updates',
    '業務版 M365 Copilot':'Microsoft 365 Copilot for work',
    'サインイン':'Sign-in',
    'Copilot を準備しています':'Preparing Copilot',
    '業務版 Copilot にサインイン':'Sign in to Copilot for work',
    'アプリの更新':'App updates',
    '更新を確認':'Check for updates',
    '次回起動で更新':'Update on next launch',
    '更新ファイルの検証について':'How update files are verified',
    '同じ経路で届く SHA256SUMS.txt は独立した署名ではなく、改ざんへの保護は TLS と許可ホストに依存します。':'SHA256SUMS.txt arrives over the same route and is not a separate signature. Protection against tampering relies on TLS and the allowed hosts.',
    'ショートカット':'Shortcuts',
    'このアプリについて':'About this app',
    '入力した内容の扱い':'How your input is handled',
    'テキスト、Excel、CSV、PDF、画像（OCR）を業務版 M365 Copilot に送って翻訳します。文章の数値は伏せてから送ります。会話の履歴はこの画面を閉じると消えます':'Text, Excel, CSV, PDF and image (OCR) content is sent to Microsoft 365 Copilot for work for translation. Numbers in text are masked before sending. The conversation history is cleared when you close this window',
    'オープンソースライセンス':'Open-source licenses',
    '画面の設計は Mumo（MIT）、アイコンは Phosphor Icons（MIT）、書体は Figtree（OFL）、PDF の表示は PDF.js（Apache-2.0）を使っています。全文は配布フォルダーの licenses にあります':'The interface design is based on Mumo (MIT), with Phosphor Icons (MIT), the Figtree typeface (OFL) and PDF.js (Apache-2.0) for showing PDFs. Full texts are in the licenses folder of the distribution',
    'スキップ':'Skip',
    '次へ':'Next',
    '印刷用の訳文':'Translation for printing',
    '確認':'Confirm',
    'コピーしました':'Copied',
    'コピーが許可されていません。文章を選んで Ctrl+C でコピーしてください。':'Copying is not allowed. Select the text and press Ctrl+C.',
    '夜空':'Night sky',
    '和紙':'Washi',
    '若葉':'Young leaves',
    '海':'Ocean',
    '茜':'Madder',
    '菖蒲':'Iris',
    'カスタム':'Custom',
    '今は「{0}」です':'Current theme: {0}',
    'Shift+Enter で改行します。Ctrl+Enter でも送信できます':'Shift+Enter adds a new line. Ctrl+Enter also sends',
    'Ctrl+Enter で送信します':'Ctrl+Enter sends',
    '設定を保存できません。保存先の権限を確認してください。':'Settings could not be saved. Check the permissions of the save location.',
    '翻訳の設定':'Translation settings',
    'チャットの設定':'Chat settings',
    '学習の設定':'Learning settings',
    '新しく会話':'New chat',
    '新しく学習':'New lesson',
    '今日':'Today',
    '履歴はまだありません':'No history yet',
    '「{0}」の操作':'Actions for {0}',
    '名前を変更':'Rename',
    '削除':'Delete',
    '履歴の名前':'History name',
    '「{0}」と結果を消します。元に戻せません。':'"{0}" and its results will be removed. This cannot be undone.',
    '{0}を削除しますか？':'Delete this item? ({0})',
    '削除しました':'Deleted',
    '翻訳や表現を相談':'Ask about translation and phrasing',
    '英語表現を練習':'Practice English expressions',
    '{0}に切り替え':'Switched to {0}',
    '日本語から英語':'Japanese to English',
    '英語から日本語':'English to Japanese',
    '翻訳しています':'Translating',
    '数値と書式を確かめています':'Checking numbers and formatting',
    '戻し訳を作っています':'Creating a back-translation',
    '原文と戻し訳を比べています':'Comparing the source with the back-translation',
    '訳文を直しています':'Revising the translation',
    '回答を準備しています':'Preparing an answer',
    '別の訳を考えています':'Looking for other translations',
    '回答を書いています':'Writing a reply',
    '内容を見ています':'Reading your text',
    '訳文を短くしています':'Shortening the translation',
    '原本のPDFを作っています':'Creating the original PDF',
    '枠に収まるよう整えています':'Fitting text to the cells',
    '仕上がりのPDFを作っています':'Creating the finished PDF',
    '仕上がりを画像で確かめています':'Checking the result as an image',
    '言い回しを直しています':'Rewording',
    'Copilot に接続しています':'Connecting to Copilot',
    '新しいチャットを準備しています':'Preparing a new chat',
    '処理しています':'Working',
    '（{0} 秒）':' ({0} s)',
    'キャンセルしています':'Canceling',
    '進み具合':'Progress',
    '戻し訳の対象が見つかりません。翻訳し直してから確認してください。':'The text for the back-translation was not found. Translate again, then check.',
    'セキュリティ確認が必要です。Copilot の画面で確認を済ませて再試行してください。':'A security check is required. Complete it on the Copilot screen and try again.',
    'Copilot が混雑しています。少し待ってから再試行してください。':'Copilot is busy. Wait a moment and try again.',
    'Copilot の利用上限に達しました。利用枠が回復してから再試行してください。':'You have reached the Copilot usage limit. Try again once your allowance is restored.',
    'モデルの上限に達しました。時間をおいて再試行してください。':'The model limit has been reached. Try again later.',
    '時間内に終わりませんでした。入力を小さく分けて再試行してください。':'It did not finish in time. Split the input into smaller parts and try again.',
    '応答の途中で進行が止まりました。接続を確認してから再試行してください。':'The response stopped partway. Check your connection and try again.',
    'Edge との接続が切れました。アプリを開き直してください。':'The connection to Edge was lost. Reopen the app.',
    '指定したモデルを利用できません。業務版 Copilot の利用状態を確認してください。':'The specified model is not available. Check your access to Copilot for work.',
    '添付ファイルを送信できませんでした。サイズを小さくして再試行してください。':'The attachment could not be sent. Reduce its size and try again.',
    '応答が途中で途切れました。範囲を小さくして再試行してください。':'The response was cut off. Use a smaller range and try again.',
    '訳文の数値や書式を確認できませんでした。原文を短く分けて再試行してください。':'Numbers or formatting in the translation could not be verified. Split the source into shorter parts and try again.',
    '原文と訳文の対応が崩れました。対象を分割して再試行してください。':'The source and translation no longer line up. Split the content and try again.',
    '訳文の内容確認で問題が見つかりました。原文を確認して再試行してください。':'A problem was found when checking the translation. Review the source and try again.',
    'サインインが必要です。業務版 M365 Copilot にサインインしてください。':'Sign-in is required. Sign in to Microsoft 365 Copilot for work.',
    'キャンセルしました。再開するにはもう一度送信してください。':'Canceled. Send again to restart.',
    '原文と訳文を読み分けられませんでした。文字がはっきり見える範囲を選び直してください。':'The source and translation could not be told apart. Select an area where the text is clearly visible.',
    '公開 GitHub からの更新は無効です。標準の共有フォルダから起動してください。':'Updates from public GitHub are disabled. Start the app from the standard shared folder.',
    'Copilot が回答を拒否しました。入力内容を見直してください。':'Copilot declined to answer. Review your input.',
    '応答の完了を確認できませんでした。原文を分けて再試行してください。':'The response could not be confirmed as complete. Split the source and try again.',
    'Edge の操作に失敗しました。Copilot の画面を確認し、アプリを開き直してください。':'An Edge operation failed. Check the Copilot screen and reopen the app.',
    '新しいチャットを準備できませんでした。サインイン状態を確認して再試行してください。':'A new chat could not be prepared. Check that you are signed in and try again.',
    '専用の Edge プロファイルが使用中です。先に開いた翻訳画面を閉じてください。':'The dedicated Edge profile is in use. Close the translation window you opened earlier.',
    'Microsoft Edge が見つかりません。管理者にインストールを依頼してください。':'Microsoft Edge was not found. Ask your administrator to install it.',
    '原文を入力できませんでした。Copilot の入力欄を確認して再試行してください。':'The source text could not be entered. Check the Copilot input box and try again.',
    '送信に失敗しました。ネットワーク接続を確認して再試行してください。':'Sending failed. Check your network connection and try again.',
    '短縮すると意味が変わる可能性があります。簡潔以外の文体を選んでください。':'Shortening may change the meaning. Choose a style other than Concise.',
    '短縮した訳文の数値や書式が一致しません。簡潔以外の文体で再試行してください。':'Numbers or formatting in the shortened translation do not match. Try again with a style other than Concise.',
    '数値を保護できず送信を中止しました。原文の数値表記を確認してください。':'Sending was stopped because the numbers could not be protected. Check how numbers are written in the source.',
    'Copilot の返事を読み取れませんでした。もう一度送信してください。':'The reply from Copilot could not be read. Send again.',
    '訳文が空でした。原文を確認してもう一度送信してください。':'The translation was empty. Check the source and send again.',
    '文章が長すぎます。いくつかに分けて送信してください。':'The text is too long. Send it in several parts.',
    '選んだ文体が見つかりません。文体を選び直してください。':'The selected style was not found. Choose a style again.',
    '入力を受け付けられませんでした。内容を見直して送信してください。':'The input could not be accepted. Review it and send again.',
    '選んだ条件を受け付けられませんでした。言語と文体を選び直してください。':'The selected options could not be accepted. Choose the language and style again.',
    '送信できませんでした。ファイルを小さくして再試行してください。':'It could not be sent. Make the file smaller and try again.',
    '対応していない形式です。Excel・CSV・PDF・テキスト・画像を選んでください。':'This format is not supported. Choose an Excel, CSV, PDF, text or image file.',
    'ファイルを読み込めませんでした。ほかのアプリで開いていないか確認してください。':'The file could not be read. Check that it is not open in another app.',
    'ファイルが大きすぎます。分割してから選び直してください。':'The file is too large. Split it and choose again.',
    'Excel ファイルを読み取れませんでした。Excel で開いて保存し直してください。':'The Excel file could not be read. Open it in Excel, save it again and retry.',
    '訳した Excel に欠けが見つかったため中止しました。もう一度送信してください。':'Stopped because something was missing from the translated Excel file. Send again.',
    'Excel の処理が途中で止まりました。もう一度送信してください。':'Excel processing stopped partway. Send again.',
    'ファイルの文字を読み取れませんでした。UTF-8 で保存し直してください。':'The text in the file could not be read. Save it as UTF-8 and try again.',
    'ファイルの形を保てなかったため中止しました。もう一度送信してください。':'Stopped because the file structure could not be preserved. Send again.',
    'CSV を読み取れませんでした。区切りと引用符を確認してください。':'The CSV could not be read. Check the delimiters and quotation marks.',
    'このブックの控えが消えました。もう一度 Excel を翻訳してください。':'The working copy of this workbook has expired. Translate the Excel file again.',
    '別の処理が動いています。終わってからもう一度送信してください。':'Another task is running. Send again when it finishes.',
    'PDF を書き出せませんでした。ページを減らして再試行してください。':'The PDF could not be exported. Reduce the number of pages and try again.',
    '処理できませんでした。接続と入力内容を確認して再試行してください。':'It could not be processed. Check your connection and input, then try again.',
    'もう一度':'Try again',
    'テーマを保存':'Save theme',
    '文体を保存':'Save style',
    '用語を追加':'Add term',
    '用語を保存':'Save term',
    '文体を削除':'Delete style',
    'テーマを削除':'Delete theme',
    '用語を削除':'Delete term',
    '履歴を削除':'Delete history item',
    '翻訳し直す':'Translate again',
    '停止':'Stop',
    'コピー済':'Copied',
    '{0}ページ（原本 {1}ページ）':'{0|page|pages} (original {1})',
    '読み上げを停止':'Stop reading',
    '{0}の音声がこの PC にありません。Windows の設定で音声を追加してください。':'No {0} voice is installed on this PC. Add one in Windows settings.',
    '読み上げできませんでした。Windows の音声の設定を確認してください。':'The text could not be read aloud. Check the Windows voice settings.',
    '数値':'numbers',
    '否定':'negation',
    '条件':'condition',
    '比較':'comparison',
    '除外':'exclusion',
    '税抜':'tax excluded',
    '税込':'tax included',
    '未翻訳の語':'untranslated words',
    '問題なく伝わります':'The meaning comes across',
    '伝わりますが、直せる点があります':'The meaning comes across, but some points could be improved',
    '誤りがあります':'There are errors',
    '簡潔（表・枠向け）':'Concise (tables and cells)',
    'ビジネス':'Business',
    '{0}・直訳':'{0}, literal',
    '訳文をコピーしました':'Translation copied',
    '自動でコピーできませんでした。「コピー」を押してください':'It could not be copied automatically. Press Copy',
    '原文の{0}にあたる表現が、訳文に見当たりません。戻し訳で確かめてください。':'Something that expresses {0} in the source is missing from the translation. Check it with a back-translation.',
    'コピー':'Copy',
    '別の訳':'Alternatives',
    '戻し訳':'Back-translate',
    '調整':'Refine',
    '質問':'Ask',
    'この訳を使う':'Use this one',
    '直前に使っていた訳':'Previously used translation',
    '訳文を差し替えました':'Translation replaced',
    '戻し訳で確かめています':'Checking with a back-translation',
    'もう一度確かめる':'Check again',
    '指摘に沿って直す':'Fix the points raised',
    '訳文の調整':'Refine translation',
    '訳文への質問':'Question about the translation',
    'メモ':'Note',
    'ヒント':'Tip',
    '重要':'Important',
    '注意':'Caution',
    'ファイルが大きすぎます。{0} MB 以下に分割してください。':'The file is too large. Split it into files of {0} MB or less.',
    'ファイルが空です。中身のあるファイルを選んでください。':'The file is empty. Choose a file with content.',
    '貼り付けた画像':'Pasted image',
    'ファイルを準備しています':'Preparing the file',
    '原本のPDFを作る':'Create the original PDF',
    '翻訳する':'Translate',
    '枠とページに収める':'Fit to cells and pages',
    '仕上がりを画像で確かめる':'Check the result as an image',
    '_翻訳':'_translated',
    '訳文のはじめの部分':'Beginning of the translation',
    'ダウンロード':'Download',
    '自動判定':'Detect',
    '日英自動':'Auto (JA/EN)',
    '簡潔':'Concise',
    '日本語は英語に、英語は日本語に訳します':'Japanese goes to English, English to Japanese',
    '「自動判定」のときは入れ替えできません':'Languages cannot be swapped while detection is on',
    '原文と訳文の言語を入れ替え':'Swap source and target languages',
    '全文を省略せずに訳します':'Translates everything without leaving anything out',
    '意味を保って短く訳します':'Translates briefly while keeping the meaning',
    '文体を管理':'Manage styles',
    'どう直しましょうか？':'How should it be changed?',
    '調整をやめる':'Stop refining',
    '例: もっと短く、社外向けに':'e.g. Shorter, for people outside the company',
    'この訳について、何を知りたいですか？':'What would you like to know about this translation?',
    '質問をやめる':'Stop asking',
    '例: なぜこの単語を選んだのですか？':'e.g. Why did you choose this word?',
    '翻訳する文章を入力':'Enter text to translate',
    '英語や言い回しについて相談':'Ask about English or phrasing',
    '添削する英文を入力':'Enter English text to correct',
    '意味や使い方を知りたいフレーズを入力':'Enter a phrase to learn its meaning or usage',
    '練習したい話題（空のままでも出題します）':'Topic to practice (leave blank for any topic)',
    'Excelの範囲か、短く訳す文を貼り付け':'Paste an Excel range or a sentence to shorten',
    '出題する':'Get a question',
    '初級':'Beginner',
    '中級':'Intermediate',
    '上級':'Advanced',
    '添削':'Correct',
    '解説':'Explain',
    '特訓':'Practice',
    'クリップボードから貼り付け':'Paste from clipboard',
    'Excel・PDF・文書を選択':'Choose an Excel, PDF, or text file',
    'Excel範囲を短め設定で貼り付け':'Paste Excel range (short fit)',
    '画面範囲を翻訳':'Translate a screen area',
    'ニュアンスの違いを聞く':'Ask about differences in nuance',
    '次の2つの表現は、どうニュアンスが違いますか？':'How do these two expressions differ in nuance?',
    '状況に合う表現を相談':'Find the right expression',
    '次の状況に合う英語の表現を教えてください。':'What would be a good English expression for this situation?',
    '受け取った文への返信を考える':'Draft a reply to a message',
    '次の文への返信を考えてください。':'Please suggest a reply to the following message.',
    '書いた英文を添削してもらう':'Have your English corrected',
    'フレーズの成り立ち・語源を聞く':'Ask about the origin of a phrase',
    '和文英訳を1問出してもらう':'Get a translation exercise',
    'クリップボードに文章がありません。文章やセルをコピーしてから、もう一度押してください。':'There is no text on the clipboard. Copy text or cells, then try again.',
    'クリップボードを読み取れませんでした。入力欄で Ctrl+V を押して貼り付けてください。':'Could not read the clipboard. Press Ctrl+V in the input box to paste.',
    '詳しく':'Detailed',
    '1,200億円の英語での書き方':'How JPY 120 billion is written in English',
    '訳し方':'Approach',
    '自然':'Natural',
    '直訳':'Literal',
    '訳注':'Translation notes',
    'オフ':'Off',
    '自動で戻し訳':'Back-translate automatically',
    '翻訳のたびに意味のずれを確かめます':'Checks for shifts in meaning after every translation',
    '用語集を使う':'Use glossary',
    '登録した訳語にそろえます':'Keeps to your registered terms',
    '回答の詳しさ':'Answer detail',
    '特訓のレベル':'Practice level',
    '解説の詳しさ':'Explanation detail',
    '文章が長すぎます。{0} 文字以内に分けてください（今は {1} 文字です）。':'The text is too long. Keep it within {0} characters (now {1}).',
    'Copilot に接続済み':'Connected to Copilot',
    'サインインが必要です':'Sign-in required',
    'Copilot に未接続':'Copilot not connected',
    'サインイン済みです。すぐに翻訳できます。':'You are signed in and ready to translate.',
    'サインインが必要です。ボタンからサインインしてください。':'Sign-in is required. Use the button to sign in.',
    'Copilot を準備できませんでした。送信するともう一度接続します。':'Copilot could not be prepared. Sending will try to connect again.',
    'サインインを待っています':'Waiting for sign-in',
    '開いた画面でサインインしてください。':'Sign in on the screen that opened.',
    'サインインしました。':'Signed in.',
    'サインインできません。接続を確認して再試行してください。':'Could not sign in. Check your connection and try again.',
    '更新先に接続できません。ネットワーク接続を確認して再試行してください。':'The update source could not be reached. Check your network connection and try again.',
    '配布版が現在の版より古いため更新できません。現在の版をお使いください。':'The distributed version is older than yours, so it cannot be installed. Keep using the current version.',
    '配布情報に誤りがあります。配布元に確認してください。':'The distribution information contains an error. Check with your distributor.',
    '更新先のアドレスを確認できません。配布元に連絡してください。':'The update address could not be verified. Contact your distributor.',
    '別の更新処理が進行中です。終了後に再試行してください。':'Another update is in progress. Try again when it finishes.',
    '翻訳中は更新できません。翻訳が終わってから適用してください。':'Updates cannot be applied while translating. Apply it after the translation finishes.',
    '配布ファイルが検証に合格しませんでした。配布元に確認してください。':'The distributed files failed verification. Check with your distributor.',
    '確認後に配布版が変わりました。もう一度更新を確認してください。':'The distributed version changed after the check. Check for updates again.',
    '同じ版のフォルダが既にあります。保存先を確認してください。':'A folder for this version already exists. Check the save location.',
    '更新する版が確認されていません。更新を確認してから適用してください。':'The version to install has not been confirmed. Check for updates before applying.',
    '更新処理に失敗しました。保存先の権限と空き容量を確認してください。':'The update failed. Check the permissions and free space of the save location.',
    '設定（更新あり）':'Settings (update available)',
    '確認中':'Checking',
    '最新の版です。':'You have the latest version.',
    'バージョン {0} を利用できます。':'Version {0} is available.',
    'バージョン {0} を次回の起動から使いますか？':'Use version {0} from the next start?',
    '準備できました。閉じてもう一度起動してください。':'Ready. Close the app and start it again.',
    '設定を復旧できないため既定値で起動しました。設定ファイルの権限を確認してください。':'Settings could not be restored, so the app started with defaults. Check the permissions of the settings file.',
    '不正な設定を隔離しました。設定画面で内容を確認してください。':'Invalid settings were set aside. Check your settings.',
    'アプリに接続できません。ウィンドウを閉じて再起動してください。':'Could not connect to the app. Close the window and start it again.',
    '{0} 4点中{1}点':'{0}: {1} out of 4',
    '語源・成り立ち':'Origin',
    '使い方':'Usage',
    '例文':'Example',
    'この添削について、何を知りたいですか？':'What would you like to know about this correction?',
    '添削への質問':'Question about the correction',
    '添削の調整':'Refine correction',
    '差分を表示':'Show changes',
    '修正後のみ':'Corrected only',
    '添削の表示':'Correction view',
    '直すところはありません':'Nothing to correct',
    '良い点':'Good points',
    '改善点':'Points to improve',
    'もっと自然な言い方':'A more natural way to say it',
    '覚えておきたい表現':'Phrases to remember',
    '例文を読み上げ':'Read examples',
    'おまかせ':'Any topic',
    '特訓 {0}':'Practice: {0}',
    '特訓・{0}':'Practice, {0}',
    '{0} について出題':'Question about {0}',
    '1問出題':'One question',
    '問題を考えています':'Preparing a question',
    '英訳を入力':'Enter your English translation',
    '英訳の解答欄':'Your English translation',
    '回答する':'Answer',
    '別の問題':'Another question',
    '解答':'Answer',
    '答え合わせをしています':'Checking your answer',
    '次の文を英語にしてください':'Put this sentence into English',
    '答え合わせ':'Answer check',
    'あなたの解答の添削':'Corrections to your answer',
    '模範解答':'Model answer',
    '模範解答を読み上げ':'Read model answer',
    '次の問題':'Next question',
    '{0}行×{1}列':'{0|row|rows} × {1|column|columns}',
    'Excel範囲 {0}（枠幅取得済）':'Excel range, {0} (cell widths detected)',
    '表の範囲 {0}':'Table, {0}',
    '複数行（行ごとに翻訳）':'Multiple lines (translated line by line)',
    '短め部分訳（{0}）':'Short ({0})',
    '長さを変えて訳しています':'Translating at a different length',
    '枠目安':'the cell width',
    '目安':'the target length',
    '{0}・{1}/{2}セル{3}（全体 原文比 {4}%）':'{0}, {1} of {2} cells {3} ({4}% of the source overall)',
    '枠目安内':'within the cell width',
    '目安内':'within the target',
    '枠目安 {0}字に対し {1}字（原文比 {2}%・':'{1} characters for a cell width of {0} ({2}% of the source, ',
    '原文幅 {0} / 訳文幅 {1}（原文比 {2}%・':'Width {0} / {1} ({2}% of the source, ',
    '枠目安 {0}字に対し {1}字':'{1} characters for a cell width of {0}',
    '目安幅 {0} に対し {1}':'{1} for a target width of {0}',
    '訳文幅 {0}':'Translation width {0}',
    '原文：{0}':'Source: {0}',
    '原文：{0}\n{1}（原文比 {2}%・{3}）':'Source: {0}\n{1} ({2}% of the source, {3})',
    '訳した表':'Translated table',
    '色の付いたセルは{0}を超えています':'Shaded cells exceed {0}',
    '貼り付け先も同じ範囲（{0}）を選択します':'Select the same range ({0}) where you paste',
    '{0}個のセルを訳せず、原文のまま残しました。':'{0|cell|cells} could not be translated and kept the source text.',
    '訳せなかった語が残っているセルがあります。原文と見比べてください。':'Some cells still contain words that could not be translated. Compare them with the source.',
    '原文の{0}にあたる表現が、訳文に見当たらないセルがあります。原文と見比べてください。':'In some cells, something that expresses {0} in the source is missing from the translation. Compare them with the source.',
    'コピー済（{0}のまま貼付）':'Copied (paste as {0})',
    '見つかった履歴':'Matching history',
    '最近の履歴':'Recent history',
    '一致する履歴がありません':'No matching history',
    '始める':'Start',
    'オンにすると、ほかのアプリを使っているときも画面範囲を翻訳できます':'When on, you can translate a screen area while using other apps',
    'ほかのアプリを使っているときも、このキーで画面範囲を翻訳できます':'Press these keys to translate a screen area while using other apps',
    '今は使えません。ほかのアプリが同じキーを使っている可能性があります':'Not available now. Another app may be using the same keys',
    '名前と指示を入力してください。使えない記号が入っている場合は取り除いてください。':'Enter a name and instructions. Remove any characters that cannot be used.',
    '同じ名前の文体があります。別の名前を付けてください。':'A style with this name already exists. Choose another name.',
    'カスタム文体は 50 件までです。使っていないものを削除してください。':'You can have up to 50 custom styles. Delete ones you no longer use.',
    'この文体は見つかりません。設定を開き直してください。':'This style was not found. Reopen the settings.',
    '保存した文体を読み込めないため変更できません。保存先のファイルを確認してください。':'Saved styles could not be read, so changes are not possible. Check the file in the save location.',
    '文体を保存できません。保存先の権限を確認してください。':'The style could not be saved. Check the permissions of the save location.',
    '{0}を編集':'Edit {0}',
    '{0}を削除':'Delete {0}',
    '「{0}」を削除しますか？':'Delete "{0}"?',
    'この文体を削除しますか？':'Delete this style?',
    'カスタム文体はありません':'No custom styles',
    '名前を入力してください。使えない記号が入っている場合は取り除いてください。':'Enter a name. Remove any characters that cannot be used.',
    'カスタムテーマは 20 件までです。使っていないものを削除してください。':'You can have up to 20 custom themes. Delete ones you no longer use.',
    'このテーマは見つかりません。設定を開き直してください。':'This theme was not found. Reopen the settings.',
    '保存したテーマを読み込めないため変更できません。保存先のファイルを確認してください。':'Saved themes could not be read, so changes are not possible. Check the file in the save location.',
    'テーマを保存できません。保存先の権限を確認してください。':'The theme could not be saved. Check the permissions of the save location.',
    '登録用語 {0} 件':'{0|term|terms}',
    'この用語を削除しますか？':'Delete this term?',
    '一致する用語がありません':'No matching terms',
    '登録用語はありません':'No terms',
    '用語集を更新できません。保存先の権限を確認してください。':'The glossary could not be updated. Check the permissions of the save location.',
    '用語集を読み込めません。ファイルの形式と権限を確認してください。':'The glossary could not be read. Check the file format and permissions.',
    '入力に誤りがあります。空白や改行を除いて用語と訳語を入力してください。':'The input contains an error. Enter a term and its translation without extra spaces or line breaks.',
    'すでに登録されています。一覧から編集してください。':'This term already exists. Edit it from the list.',
    '用語が見つかりません。設定を開き直してください。':'The term was not found. Reopen the settings.',
    '全体':'General',
    '新しく始める':'Start new',
    '入力と編集':'Input and editing',
    '改行':'New line',
    '調整・質問をやめる':'Stop refining or asking',
    'PDFの訳文を印刷':'Print the PDF translation',
    'ほかのアプリの上で':'While using other apps',
    '文章と資料の翻訳':'Translating text and documents',
    'YakuLingo は、仕事の文章と資料を業務版 M365 Copilot で訳すアプリです。':'YakuLingo translates your work text and documents with Microsoft 365 Copilot for work.',
    'Excelの表・方眼紙をレイアウトを保って日英PDF化':'Excel tables and grid sheets to Japanese and English PDFs, layout kept',
    '枠に収まるよう文字サイズと訳の長さを調整します。結果は編集画面で直せます。':'Font size and wording are adjusted to fit the cells. You can edit the result in the workbench.',
    '意味のずれを戻し訳で確認':'Check meaning with back-translation',
    '直せる点と誤りを分けて示します。':'Improvements and errors are shown separately.',
    '文章の数値は伏せて送信':'Numbers in text are masked',
    '訳文に戻すときに元の数値を入れます。':'The original numbers are put back into the translation.',
    '見やすい色を選んでください':'Choose colors that are easy to read',
    'あとから設定でいつでも変えられます。':'You can change them at any time in Settings.',
    '接続済み':'Connected',
    '仕事の設定を確かめます':'Check your work settings',
    '入力した文章とファイルは、業務版 M365 Copilot に送って翻訳します。':'Your text and files are sent to Microsoft 365 Copilot for work for translation.',
    '準備ができました':'Ready',
    '文章を貼り付けるか、ファイルを画面にドロップしてください。':'Paste some text, or drop a file onto the window.',
    'ファイルを翻訳':'Translate a file',
    '画面のどこにでもドロップできます':'Drop it anywhere on the window',
    '画面の一部を翻訳':'Translate part of the screen',
    'Ctrl + 4 で範囲を選びます':'Press Ctrl + 4 and select an area',
    '使い方の一覧':'See all shortcuts',
    '設定の「ショートカット」にあります':'Under Shortcuts in Settings',
    'はじめる':'Get started',
    '{0} 図形「{1}」':'{0}, shape {1}',
    '_英語(原本)':'_English (original)',
    '_日本語':'_Japanese',
    '_日本語(翻訳)':'_Japanese (translated)',
    '_英語':'_English',
    '_日英PDF':'_JA-EN PDFs',
    '自動調整した枠を順に開く':'Open auto-adjusted cells one by one',
    '短縮した訳の枠を順に開く':'Open shortened translations one by one',
    'いちばん小さい文字の枠を順に開く':'Open cells with the smallest text one by one',
    '{0}ページ維持':'{0|page|pages}, count kept',
    '{0}ページに増加（原本 {1}ページ）':'{0|page|pages}, up from {1}',
    '自動調整 {0}箇所':'{0} auto-adjusted',
    '短縮訳 {0}件':'{0} shortened',
    '最小実効 {0}pt':'Smallest text {0}pt',
    '印刷倍率 {0}%':'Print scale {0}%',
    '画像チェック済':'Image checked',
    '枠からのはみ出し {0}件':'{0} overflowing',
    '未翻訳 {0}件':'{0} untranslated',
    'ワークベンチを開く':'Open workbench',
    '原本の1ページ目':'First page of the original',
    '翻訳の1ページ目':'First page of the translation',
    '日英PDFを作成しました':'Japanese and English PDFs created',
    '日英PDFを作成しました。確認が必要な箇所があります':'Japanese and English PDFs created. Some points need checking',
    '翻訳したExcelを作成しました':'Translated Excel file created',
    'まだ反映していない手直しが {0} 件あります。書き出すファイルには入りません。':'{0|edit has|edits have} not been applied yet and will not be in the exported file.',
    'このまま書き出す':'Export anyway',
    '日英PDFを1つのZIPに書き出しました':'Both PDFs were exported in one ZIP file',
    '（英 / 日）':' (EN / JA)',
    '確かめてほしい点が {0} 件あります':'{0|point|points} to check',
    '大幅な短縮（意味の省略がないか確認）':'Heavily shortened (check that no meaning was lost)',
    'ほか {0} 件':'and {0} more',
    'ExcelとPDFに反映（{0}件）':'Apply to Excel and PDF ({0})',
    'ExcelとPDFに反映':'Apply to Excel and PDF',
    '{0} ページ':'{0|page|pages}',
    '{0} {1} ページ':'{0}, page {1}',
    'このページはありません':'This page does not exist',
    '原本':'Original',
    '並べ方':'Arrangement',
    '並べて比較':'Side by side',
    '幅に合わせる':'Fit to width',
    'グラフ':'Chart',
    '画像':'Image',
    '図形 {0}':'Shape {0}',
    '枠に収まっていません':'Does not fit the cell',
    '訳せなかった項目があり、原文のまま残しています。':'Some items could not be translated and were left in the source language.',
    '訳の抜けや条件の違いが疑われる箇所があります。原文と見比べてください。':'Possible omissions or changed conditions. Compare them with the source.',
    '訳の抜け・条件の違いの疑い':'Possible omission or changed condition',
    '文字を小さくしても枠に収まらない箇所があります。訳文を短くするか、行の高さを広げてください。':'Some text does not fit its cell even at a smaller size. Shorten the translation or increase the row height.',
    '画像チェックで、文字の収まりを目で確かめてほしい箇所があります。':'The image check asks you to look at how the text fits in some places.',
    '文字の収まりを要確認':'Check how the text fits',
    '文字ごとの色や太字が多い箇所は、書式を1種類にまとめました。':'Mixed colors or bold text were merged into one format in some places.',
    '書式を1種類に統一':'Merged into one format',
    'シート':'Sheets',
    '調整箇所を表示':'Show adjusted cells',
    '自動調整なし':'No auto-adjustments',
    '枠をクリックすると訳文や文字サイズを手直しできます':'Click a cell to edit its translation or font size',
    '見出し・項目':'Heading or item',
    '本文':'Body text',
    '注記':'Note',
    '表題':'Title',
    '{0}を下げる':'Decrease {0}',
    '{0}を上げる':'Increase {0}',
    '{0} 文字（1枠の目安 {1} 文字）':'{0|character|characters} (about {1} per cell)',
    '{0} 文字':'{0|character|characters}',
    '例: 略語を使わずに':'e.g. Avoid abbreviations',
    '訳し方の指示':'Translation instructions',
    '枠の手直し':'Edit cell',
    '図形の文字':'Text in shape',
    '文字':'Text',
    '有効枠 {0} × {1}pt':'Usable area {0} × {1}pt',
    '自動調整あり':'Auto-adjusted',
    '大幅に短縮した訳':'Heavily shortened',
    'もっと短く訳す':'Make it shorter',
    '別の訳を提案':'Suggest another',
    'この指示で訳す':'Translate with these instructions',
    '直前の訳に戻す':'Restore the previous translation',
    '文字サイズ (pt)':'Font size (pt)',
    '文字サイズ':'font size',
    '折り返して全体を表示':'Wrap to show all text',
    '縮小して全体を表示':'Shrink to show all text',
    '行の高さ (pt)':'Row height (pt)',
    '行の高さ':'row height',
    '自動設定に戻す':'Reset to automatic',
    '手直しを準備しています':'Preparing your edits',
    '手直しを反映しています':'Applying your edits',
    '訳し直して、ExcelとPDFに反映しました':'Retranslated and applied to Excel and PDF',
    'ExcelとPDFに反映しました':'Applied to Excel and PDF',
    '読み込んでいます':'Loading',
    '{0} / {1} ページを読み込み中':'Loading page {0} of {1}',
    '翻訳できる内容がありません。文字や画像のある PDF を選んでください。':'There is nothing to translate. Choose a PDF with text or images.',
    '{0} ページは、数値を含む画像のまま業務版 M365 Copilot に送信します。':'Pages sent to Microsoft 365 Copilot for work as images, including their numbers: {0}',
    '暗号化された PDF です。パスワード保護を解除してから選び直してください。':'This PDF is encrypted. Remove the password protection and choose it again.',
    'ページがありません。1 ページ以上の PDF を選んでください。':'The file has no pages. Choose a PDF with at least one page.',
    'PDF を読み込めません。破損していない PDF を選び直してください。':'The PDF could not be loaded. Choose one that is not damaged.',
    '翻訳を準備しています':'Preparing the translation',
    '翻訳しています（ページ {0} / {1}、段落 {2} / {3}）':'Translating (page {0} of {1}, paragraph {2} of {3})',
    '画像を準備しています {0} / {1}':'Preparing images {0} / {1}',
    '途中までの訳を残しています':'The translation so far has been kept',
    'PDFを翻訳しました':'PDF translated',
    '要確認 {0} ページ':'{0|page|pages} to check',
    '原文と並べて見る':'Compare with the source',
    'もう一度翻訳すると、今の訳文と手直しを上書きします。':'Translating again will overwrite the current translation and your edits.',
    '翻訳し直しますか？':'Translate again?',
    '空白':'Blank',
    '未翻訳':'Untranslated',
    '要確認':'Check',
    '要確認:':'Check:',
    'ほかの状態':'More status',
    '訳文なし':'No translation',
    '翻訳済・画像':'Translated image',
    '翻訳済':'Translated',
    '{0} ページに未翻訳・未読の文字または不一致があります。原文と訳文を確認してください。':'Untranslated text, unread text or mismatches on these pages: {0}. Compare the source with the translation.',
    'ページを描画できません。PDF を選び直してください。':'The page could not be drawn. Choose the PDF again.',
    '空白ページです':'This page is blank',
    'このページはまだ翻訳していません':'This page has not been translated yet',
    '文字を読み取れませんでした。元のページを確認してください。':'No text could be read. Check the original page.',
    '要確認・読み順':'Check the reading order',
    '要確認・数値または訳抜け':'Check numbers or missing text',
    '編集':'Edit',
    '段落 {0} を編集':'Edit paragraph {0}',
    '画像から抽出':'Read from image',
    '編集済':'Edited',
    '画像のページは、読み取った文字を順に組んでいます':'Text read from image pages is laid out in order',
    '改行の数が原文と違う段落は、元の範囲にまとめて置いています':'Paragraphs whose line breaks differ from the source are placed together in the original area',
    '訳文のページを描画できません。「テキスト」表示で確認してください。':'The translated page could not be drawn. Check it in the Text view.',
    '段落 {0} を編集 {1}':'Edit paragraph {0}: {1}',
    'ページ {0}':'Page {0}',
    '要確認または未翻訳のページが {0} 件あります（{1} ページ）。':'{0|page is|pages are} untranslated or need checking (pages: {1}).',
    'このまま続ける':'Continue anyway',
    '確認が済んでいません':'Some pages are not checked',
    '書き出し中 {0} / {1}':'Exporting {0} / {1}',
    'PDFを書き出しました':'PDF exported',
    '訳文だけ':'Translation only',
    '原文と訳文':'Source and translation',
    '印刷・文字を選べるPDF':'Printable PDF with selectable text',
    '{0}を段落順に並べます (Ctrl+P)':'{0}, in paragraph order (Ctrl+P)',
    'テキスト (.txt)':'Text (.txt)',
    'もう一度翻訳する':'Translate again',
    '変更を破棄しますか？入力した内容は元に戻せません。':'Discard your changes? They cannot be recovered.',
    '変更を破棄':'Discard changes',
    '訳文が空です。入力してから確定してください。':'The translation is empty. Enter some text before confirming.',
    '入力した内容は、新しい訳文に置き換わります。':'Your input will be replaced by the new translation.',
    '訳し直しています':'Retranslating',
    'キャンセルしました。入力内容は残っています。':'Canceled. Your input has been kept.',
    '翻訳結果に不足があります。もう一度翻訳してください。':'The translation is incomplete. Translate again.',
    '選択範囲が小さすぎます。縦横とも8ピクセル以上の範囲を選んでください。':'The selected area is too small. Select at least 8 pixels in each direction.',
    '画面を取得できませんでした。対象の画面を表示して範囲を選び直してください。':'The screen could not be captured. Show the target screen and select the area again.',
    '範囲選択の時間が切れました。もう一度範囲を選んでください。':'Time ran out while selecting an area. Select it again.',
    '画像を読み取れませんでした。別の画像を選んでください。':'The image could not be read. Choose another image.',
    '範囲の選択をやめました。もう一度選ぶには「スナップショット」を押してください。':'Selection canceled. Press Snapshot to select again.',
    '画面上で範囲を選んでください':'Select an area on the screen',
    '画面範囲の翻訳':'Screen area translation',
    '画像の文字を読み取っています':'Reading text in the image',
    '画像の文字を読み取って翻訳しています':'Reading and translating text in the image',
    '画像の訳':'Image translation',
    '訳文を重ねた画像':'Image with the translation overlaid',
    '原文の画像':'Source image',
    '画像に重ねて表示':'Overlay',
    '原文画像':'Source image',
    'テキスト比較':'Compare text',
    '重ね画像を保存':'Save overlaid image',
    '画面の訳':'Screen translation',
    '否定・条件':'negation or conditions',
    '{0}を原文と照合してください。':'Compare these with the source: {0}.',
    '訳文をコピー':'Copy translation',
    '文体お任せ':'Automatic',
    '原文の内容と文脈に合わせて文体を選びます。':'Chooses a style to suit the content and context.',
    'フォーマル':'Formal',
    '礼儀正しく、格式のある丁寧な表現にします。':'Polite, dignified and formal wording.',
    'メールや社内文書に合う、簡潔で礼儀正しく明確な文章にします。':'Brief, polite and clear writing for email and internal documents.',
    'お客様向け':'For customers',
    'お客様に送る文として、配慮の行き届いた柔らかい敬語にします。':'Warm and considerate wording for messages to customers.',
    'カジュアル':'Casual',
    '親しい相手に話すような、肩の力の抜けた自然な表現にします。':'Relaxed, natural wording, as if talking to a friend.',
    'SNS・チャット':'Social and chat',
    '投稿やチャットに合う、短くテンポのよい口語にします。':'Short, lively, conversational wording for posts and chats.',
    '学術・論文':'Academic',
    '客観的で論理的な文体と、分野の専門語を使います。':'Objective, logical writing that uses the terms of the field.',
    '技術文書':'Technical',
    '手順書や仕様書に合う、あいまいさのない正確で簡潔な表現にします。':'Precise, concise and unambiguous wording for procedures and specifications.',
    'やさしい言葉':'Plain language',
    '専門用語や難しい言葉を避け、だれにでも分かる平易な文にします。':'Simple sentences anyone can understand, without jargon.',
    '表や図形の狭い枠に収まるよう、意味を落とさず短くします。':'Shortened to fit narrow cells and shapes in tables, without losing the meaning.',
    '経営会議資料':'Management report',
    '社内の正式な報告資料にふさわしい、改まった文体にします。':'A formal style suited to official internal reports.',
    '）':')',
    '目安超過':'over the target',
    '枠目安超過':'over the cell width',
    '文法・語法':'Grammar and usage',
    '自然な表現':'Natural phrasing',
    'トーン':'Tone',
    '伝わりやすさ':'Clarity',
    '正解です':'Correct',
    '惜しいです':'Almost right',
    'もう一度考えてみましょう':'Give it another try',
    '警告':'Warning',
    '{0}月{1}日':(month,day)=>['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'][month-1]+' '+day
});
const placesInEnglish=text=>text.replace(/、/g,', ').replace(/ ほか$/,' and more').replace(/(\d+)行(\d+)列/g,'row $1, column $2').replace(/^単文$/,'the sentence');
const serverPatterns=[
    [/^大幅な短縮（意味の省略がないか確認）: (.+)$/s,at=>'Heavily shortened (check that no meaning was lost): '+placesInEnglish(at)],
    [/^訳文で「(.+?)」が抜けていないか確認してください: (.+)$/s,(what,at)=>'Check that the translation does not omit '+what.split('・').map(name=>english[name]||name).join(', ')+': '+placesInEnglish(at)],
    [/^訳せなかった項目が (\d+) 件あり、原文のまま残しています（(.+)）。$/s,(count,at)=>'Items left in the source language because they could not be translated: '+count+' ('+placesInEnglish(at)+').'],
    [/^訳の抜けや条件の違いが疑われる箇所が (\d+) 件あります。原文と見比べてください（(.+)）。$/s,(count,at)=>'Possible omissions or changed conditions: '+count+'. Compare them with the source ('+placesInEnglish(at)+').'],
    [/^翻訳後のページ数が原本より増えました（原本 (\d+) ページ、翻訳後 (\d+) ページ）。$/,(before,after)=>'The translation has more pages than the original (original '+before+', translation '+after+').'],
    [/^文字を小さくしても枠に収まらない箇所が (\d+) 件あります。訳文を短くするか、行の高さを広げてください（(.+)）。$/s,(count,at)=>'Text that does not fit its cell even at a smaller size: '+count+'. Shorten the translation or increase the row height ('+placesInEnglish(at)+').'],
    [/^原本の文字サイズ、印刷倍率、または指定した文字サイズにより、紙面で 6\.5pt を下回る文字が (\d+) 件あります。$/,count=>'Text printed smaller than 6.5pt because of the original font size, print scale or chosen font size: '+count+'.'],
    [/^画像チェックで、文字の収まりを目で確かめてほしい箇所が (\d+) 件あります（(.+)）。$/s,(count,at)=>'Places the image check asks you to look at for fit: '+count+' ('+placesInEnglish(at)+').'],
    [/^文字ごとの色や太字が多く、書式を 1 種類にまとめた箇所が (\d+) 件あります（(.+)）。$/s,(count,at)=>'Places where mixed colors or bold text were merged into one format: '+count+' ('+placesInEnglish(at)+').'],
    [/^訳せなかった箇所が (\d+) か所あり、原文のまま残しています。$/,count=>'Places left in the source language because they could not be translated: '+count+'.'],
    [/^枠からのはみ出し[:： ]*(.*)$/s,at=>'Overflowing cells'+(at?': '+placesInEnglish(at):'')],
    [/^原文の(否定|条件|比較|除外|税抜|税込)(?:（.+?）)?に当たる(?:語|表現)が、訳文に見当たりません。(見比べて確かめてください。)?$/,(what,advice)=>'Words that express '+english[what]+' in the source are missing from the translation.'+(advice?' Compare the two.':'')],
    [/^原文と訳文で、数値がそろっていません（(.+)）。$/s,at=>'Numbers in the source and translation do not match ('+at.replace(/、/g,', ')+').']
];
Object.assign(english,{
    'PDF を作れませんでした。翻訳した Excel ファイルは保存できます。':'The PDF could not be created. You can still save the translated Excel file.',
    'この PC の Excel を使えないため、PDF は近似表示です。実際の印刷と少し異なることがあります。':'Excel is not available on this PC, so the PDF is approximate and may differ slightly from the printed result.',
    '画像での仕上がりチェックを完了できませんでした。PDF の文字切れを目で確かめてください。':'The image check could not be completed. Look through the PDF for cut-off text.',
    '長い訳文の言い直しを完了できませんでした。収まらない箇所は編集画面で直せます。':'Some long translations could not be reworded. You can fix text that does not fit in the editor.',
    'シートが大きいため、編集画面には一部だけを表示しています。保存するファイルにはすべて入っています。':'The sheet is large, so the editor shows only part of it. The saved file contains everything.',
    'プレビュー画像は先頭の 30 ページまでです。PDF にはすべてのページが入っています。':'Preview images cover the first 30 pages. The PDF contains every page.',
    '訳す文が見つからなかったため、元の内容のままです。':'No text to translate was found, so the content is unchanged.',
    '元の文字コードで表せない文字があるため、UTF-8 で保存しました。':'Saved as UTF-8 because some characters cannot be written in the original encoding.',
    '見比べて確かめてください。':'Compare the two.',
    '自動の判定を読み取れませんでした。戻し訳を原文と見比べて確かめてください。':'The automatic check could not be read. Compare the back-translation with the source.',
    '訳文の伝わり方が原文と違う可能性があります。戻し訳を原文と見比べて確かめてください。':'The translation may come across differently from the source. Compare the back-translation with the source.'
});
function serverEnglish(message){
    if(Object.hasOwn(english,message))return english[message];
    for(const [pattern,write] of serverPatterns){
        const found=pattern.exec(message);
        if(found)return write(...found.slice(1));
    }
    return message;
}
/* ---- 英語の文言おわり */

/* ---- 位置や大きさは style 属性に書かず、同じ画面のスタイルシートの規則にする */
const looks=new CSSStyleSheet();
document.adoptedStyleSheets=[...document.adoptedStyleSheets,looks];
function dropLook(rule){
    const at=[...looks.cssRules].indexOf(rule);
    if(at>=0)looks.deleteRule(at);
}
function addLook(selector){
    return looks.cssRules[looks.insertRule(selector+'{}',looks.cssRules.length)];
}
const placed=new WeakMap(),displaced=new FinalizationRegistry(dropLook);
let placeSerial=0;
function place(node,look){
    let rule=placed.get(node);
    if(!rule){
        node.dataset.place=++placeSerial;
        rule=addLook('[data-place="'+placeSerial+'"]');
        placed.set(node,rule);
        displaced.register(node,rule);
    }
    for(const [key,value] of Object.entries(look))rule.style.setProperty(key,value,'important');
}
const token=document.querySelector('meta[name=session]').content;
document.querySelector('meta[name=session]').remove();
history.replaceState(null,'','/');
hydrateIcons(document);
bindPage();
const root=document.documentElement;
const system=matchMedia('(prefers-color-scheme: dark)');
const mobile=matchMedia('(max-width: 767px)');
const source=byId('source'),stream=byId('stream'),dialog=byId('ask');
const motion=byId('motion'),preset=byId('preset');
let busy=false,leaving=false,view='chat',candidate;

/* ---- 小さな道具 */
function h(tag,options,...children){
    const node=document.createElement(tag);
    for(const [key,value] of Object.entries(options||{})){
        if(value instanceof Phrase)say(node,value,key);
        else put(node,key,value);
    }
    node.append(...children.flat(Infinity).filter(child=>child!==null && child!==undefined && child!==false)
        .map(child=>child instanceof Phrase?wording(child):child));
    return node;
}
function button(label,name,className,onclick){
    return h('button',{type:'button',className:'btn '+className,onclick},name && icon(name),label && h('span',{textContent:t(label)}));
}
function iconButton(label,name,className,onclick){
    return h('button',{type:'button',className:'icon-btn '+className,title:t(label),'aria-label':t(label),onclick},icon(name));
}
function notifyAt(status,message,kind){
    status.setAttribute('role',kind==='bad'?'alert':'status');
    status.dataset.kind=kind;
    delete status.dataset.about;
    say(status,t(message));
}
function report(message,kind='info'){
    notifyAt(byId('status'),message,kind);
}
// 選んだファイルへの断りは、文章を打ち始めたら用済みになる。接続や保存の失敗は残す。
function reportFile(message){
    report(message,'bad');
    byId('status').dataset.about='file';
}
function toast(message,name='check'){
    const node=h('div',{className:'toast'},icon(name),h('span',{textContent:t(message)}));
    byId('toasts').append(node);
    setTimeout(()=>node.remove(),2600);
}
function ask(message,ok,title='確認',danger=false){
    if(dialog.open)return Promise.resolve(false);
    const previous=document.activeElement;
    say(byId('askTitle'),t(title));
    say(byId('askMessage'),t(message));
    say(byId('askOK'),t(ok));
    byId('askOK').className='btn '+(danger?'danger':'primary');
    return new Promise(resolve=>{
        const finish=accepted=>{
            dialog.close();
            dialog.onclick=dialog.oncancel=byId('askOK').onclick=byId('askCancel').onclick=null;
            byId('askMessage').textContent='';
            if(previous.isConnected)previous.focus();
            resolve(accepted);
        };
        dialog.oncancel=event=>{event.preventDefault();finish(false);};
        dialog.onclick=event=>{if(outside(dialog,event))finish(false);};
        byId('askCancel').onclick=()=>finish(false);
        byId('askOK').onclick=()=>finish(true);
        dialog.showModal();
    });
}
// 重ねて開かず、押した場所の中で確かめる。開いているのは 1 つだけ。
// 主ボタンは、いま決める場所の 1 つだけにする。
function demote(buttons,quiet=true){
    for(const node of buttons){node.classList.toggle('primary',!quiet);node.classList.toggle('outline',quiet);}
}
let inlineAsk;
function askInline(message,ok,{host,after,cover=false,danger=false,back='キャンセル'}){
    const trigger=inlineAsk?inlineAsk.trigger:document.activeElement;
    inlineAsk?.finish(false,false);
    const covered=cover?[...host.children]:[];
    const lead=danger?[]:[...(host||after).closest('.viewer,.drawer,.pane')?.querySelectorAll('.btn.primary')||[]];
    demote(lead);
    const cancel=button(back,'','outline sm inline-ask-cancel',()=>inlineAsk.finish(false));
    const box=h('div',{className:'inline-ask'+(cover?' cover':''),role:'region','aria-label':t(message)},h('p',{className:'inline-ask-msg',textContent:t(message)}),
        cancel,button(ok,'','sm inline-ask-ok '+(danger?'danger':'primary'),()=>inlineAsk.finish(true)));
    return new Promise(resolve=>{
        inlineAsk={box,trigger,finish(accepted,focus=true){
            inlineAsk=null;
            box.remove();
            for(const node of covered)node.inert=false;
            demote(lead,false);
            if(focus && trigger?.isConnected)trigger.focus();
            resolve(accepted);
        }};
        for(const node of covered)node.inert=true;
        if(after)after.after(box);
        else host.append(box);
        if(!cover)box.scrollIntoView({block:'nearest'});
        cancel.focus({preventScroll:true});
    });
}
// 描き直しや移動で場所が消えるときは、取りやめとして閉じる。
function dropAsk(scope){
    if(inlineAsk && scope.contains(inlineAsk.box))inlineAsk.finish(false,false);
}
window.addEventListener('keydown',event=>{
    if(event.key!=='Escape' || !inlineAsk || event.isComposing)return;
    event.preventDefault();
    event.stopImmediatePropagation();
    inlineAsk.finish(false);
},true);
window.addEventListener('viewchange',()=>inlineAsk?.finish(false,false));
// 面を押せる行で、なぞって文字を選んだところかどうか。前から残っている選択では、行の操作を止めない。
let pressed={x:0,y:0};
window.addEventListener('pointerdown',event=>{pressed={x:event.clientX,y:event.clientY};},true);
const selecting=(row,event)=>event.detail>0 && !event.target.closest('button') && Math.hypot(event.clientX-pressed.x,event.clientY-pressed.y)>4 && !getSelection().isCollapsed && row.contains(getSelection().anchorNode);
function outside(target,event){
    if(event.target!==target)return false;
    const box=target.getBoundingClientRect();
    return event.clientX<box.left || event.clientX>box.right || event.clientY<box.top || event.clientY>box.bottom;
}
function modalOpen(){
    return Boolean(document.querySelector('dialog[open]'));
}
const copiedLabels=new Map();
function copyButton(className,run){
    const node=button('コピー','copy',className,()=>run(node));
    say(node.querySelector('span'),t('コピー済'),'data-wide');
    return node;
}
// 印と短い語だけを替え、ボタンの幅は変えない。読み上げには spoken を渡す。
function copyFeedback(target,spoken='コピーしました'){
    const label=target.querySelector('span'),mark=target.querySelector('svg');
    const entry=copiedLabels.get(label);
    if(entry)clearTimeout(entry.timer);
    const kept=entry?entry.kept:[...label.childNodes];
    say(label,t('コピー済'));
    say(target,t(spoken),'aria-label');
    drawIcon(mark,'check');
    copiedLabels.set(label,{kept,timer:setTimeout(()=>{
        label.replaceChildren(...kept);
        say(target,'','aria-label');
        target.removeAttribute('aria-label');
        drawIcon(mark,'copy');
        copiedLabels.delete(label);
    },1600)});
}
async function copyText(target,text){
    try{await navigator.clipboard.writeText(text);copyFeedback(target);}
    catch{report('コピーが許可されていません。文章を選んで Ctrl+C でコピーしてください。','warn');}
}
async function api(path,body,method=body?'POST':'GET'){
    const response=await fetch('/api/'+path,{
        method,cache:'no-store',
        headers:{'X-Yaku-Session':token,'Content-Type':'application/json'},
        body:JSON.stringify(body)
    });
    const data=await response.json();
    if(!response.ok || data.code){
        const error=new Error(data.code);
        if(data.partial)error.partial=data.partial;
        throw error;
    }
    return data;
}
function bytesOf(base64){
    return Uint8Array.from(atob(base64),ch=>ch.charCodeAt(0));
}
function toBase64(blob){
    return new Promise((resolve,reject)=>{
        const reader=new FileReader();
        reader.onload=()=>resolve(reader.result.slice(reader.result.indexOf(',')+1));
        reader.onerror=()=>reject(new Error('file_read'));
        reader.readAsDataURL(blob);
    });
}
function saveBlob(blob,name){
    const link=document.createElement('a');
    link.href=URL.createObjectURL(blob);
    link.download=name;
    link.click();
    setTimeout(()=>URL.revokeObjectURL(link.href),2000);
}
const baseName=name=>name.replace(/\.[^.]+$/,'');
const clip=(text,length)=>{
    const line=String(text).replace(/\s+/g,' ').trim();
    return line.length>length?line.slice(0,length)+'…':line;
};

/* ---- 設定。サーバーに保存する値と、この画面だけの値 */
let prefs={unitMode:'oku',theme:'system',preset:'space',uiLang:'ja',trayResident:'off',motion:'on',sidebar:'wide',ocrConfirm:'on',onboarding:'done',
    sendKey:'enter',autoCopy:'off',writingStyle:'business',manner:'natural',notesLevel:'off',autoBackCheck:'off',
    useGlossary:'on',ttsRate:'normal',globalHotkey:'on',xlsxLayoutMode:'grid_pdf_fit',xlsxVisionCheck:'on'};
const locals={detailLevel:'standard',learnKind:'correction',level:'intermediate',plainStyle:'full',fitLevel:'compact',lineByLine:'on'};
let hotkeyReady=false;
const presets=[['space','夜空'],['washi','和紙'],['grove','若葉'],['ocean','海'],['ember','茜'],['iris','菖蒲']];
function swatch(name){
    const node=document.createElementNS(svgSpace,'svg');
    node.setAttribute('class','swatch');
    node.setAttribute('data-preset',name);
    node.setAttribute('viewBox','0 0 170 92');
    node.setAttribute('preserveAspectRatio','xMidYMid slice');
    node.setAttribute('aria-hidden','true');
    node.innerHTML='<path class="s-bg" d="M0 0h170v92H0z"/><rect class="s-primary" x="9" y="12" width="28" height="9" rx="4.5"/><path class="s-line" d="M11 32h20v2H11zM11 41h24v2H11zM11 50h16v2H11z"/><path class="s-surface" d="M46 20a8 8 0 0 1 8-8h116v80H46z"/><rect class="s-tint" x="108" y="22" width="50" height="13" rx="6.5"/><rect class="s-card" x="57" y="43" width="101" height="37" rx="7"/><path class="s-line" d="M65 53h62v2H65zM65 61h46v2H65z"/><circle class="s-primary" cx="147" cy="70" r="5"/>';
    return node;
}
preset.append(...presets.map(([value,label])=>h('label',{},h('input',{type:'radio',name:'preset',value}),swatch(value),h('span',{textContent:t(label)}))));
let customThemes=[],themeDraft=false;
function syncTheme(){
    root.dataset.theme=prefs.theme==='system'?(system.matches?'dark':'light'):prefs.theme;
    root.dataset.preset=themeDraft?'custom:draft':prefs.preset;
    root.dataset.motion=prefs.motion;
}
function themeName(id){
    const known=presets.find(([value])=>value===id);
    return known?t(known[1]):customThemes.find(item=>item.id===id)?.name||t('カスタム');
}
system.addEventListener('change',syncTheme);
const reduced=matchMedia('(prefers-reduced-motion: reduce)');
const still=()=>prefs.motion==='off' || reduced.matches;
const settingValue=key=>key in locals?locals[key]:prefs[key];
function syncControls(scope=document){
    for(const group of scope.querySelectorAll('.seg[data-setting]')){
        for(const choice of group.querySelectorAll('[data-value]')){
            const chosen=choice.dataset.value===settingValue(group.dataset.setting);
            choice.setAttribute('role','radio');
            choice.setAttribute('aria-checked',String(chosen));
            choice.tabIndex=chosen?0:-1;
        }
    }
    for(const input of scope.querySelectorAll('input[data-setting]'))input.checked=settingValue(input.dataset.setting)===(input.dataset.on||'on');
}
function applyPrefs(){
    setLanguage(prefs.uiLang==='en'?'en':'ja');
    syncTheme();
    syncControls();
    motion.checked=prefs.motion==='on';
    byId('ocrConfirm').checked=prefs.ocrConfirm!=='off';
    for(const input of document.querySelectorAll('input[name=preset]'))input.checked=input.value===prefs.preset;
    say(byId('themeNow'),t('今は「{0}」です',themeName(prefs.preset)));
    say(byId('sendKeyHint'),prefs.sendKey==='enter'?t('Shift+Enter で改行します。Ctrl+Enter でも送信できます'):t('Ctrl+Enter で送信します'));
    byId('unitSample').textContent=prefs.unitMode==='oku'?'1,200 oku':'120bn';
    byId('gridVision').disabled=prefs.xlsxLayoutMode!=='grid_pdf_fit';
    document.body.classList.toggle('compact',prefs.sidebar==='compact');
    syncLanguages();
    window.dispatchEvent(new Event('prefs'));
}
let pendingSettings=Promise.resolve();
function saveSettings(changes){
    pendingSettings=pendingSettings.then(()=>api('settings',changes)).then(()=>{
        if(byId('settingsStatus').dataset.kind==='bad')notifyAt(byId('settingsStatus'),'','info');
        return true;
    }).catch(()=>{
        const message='設定を保存できません。保存先の権限を確認してください。';
        notifyAt(byId('settingsStatus'),message,'bad');
        report(message,'bad');
        return false;
    });
    return pendingSettings;
}
function setPref(key,value){
    if(key in locals){
        locals[key]=value;
        syncControls();
        syncComposer();
        return Promise.resolve(true);
    }
    if(prefs[key]===value){
        if(key==='preset' && root.dataset.preset!==value)applyPrefs();
        return pendingSettings;
    }
    prefs[key]=value;
    applyPrefs();
    return saveSettings({[key]:value});
}
motion.onchange=()=>setPref('motion',motion.checked?'on':'off');
preset.onchange=event=>pickTheme(event.target.value);
byId('ocrConfirm').onchange=event=>setPref('ocrConfirm',event.target.checked?'on':'off');
document.addEventListener('click',event=>{
    const choice=event.target.closest('.seg[data-setting] [data-value]');
    if(choice)setPref(choice.closest('.seg').dataset.setting,choice.dataset.value);
});
document.addEventListener('change',event=>{
    const {setting,on='on',off='off'}=event.target.dataset||{};
    if(setting)setPref(setting,event.target.checked?on:off);
});
document.addEventListener('keydown',event=>{
    const step={ArrowRight:1,ArrowDown:1,ArrowLeft:-1,ArrowUp:-1}[event.key];
    const group=step && event.target.closest('[role=radiogroup]');
    if(!group)return;
    const choices=[...group.querySelectorAll('[role=radio]')];
    const next=choices[(choices.indexOf(event.target)+step+choices.length)%choices.length];
    event.preventDefault();
    next.click();
    next.focus();
});

/* ---- 浮かぶ一覧とヒント */
let pop;
function openPop(anchor,node){
    if(pop && pop.anchor===anchor){pop.node.hidePopover();return false;}
    if(anchor.closedAt && performance.now()-anchor.closedAt<200)return false;
    if(pop)pop.node.hidePopover();
    node.classList.add('pop');
    node.popover='auto';
    (anchor.closest('dialog')||document.body).append(node);
    node.showPopover();
    const near=anchor.getBoundingClientRect(),box={width:node.offsetWidth,height:node.offsetHeight};
    const below=near.bottom+6+box.height<=innerHeight-8 || near.top<innerHeight-near.bottom;
    place(node,{left:Math.max(8,Math.min(near.left,innerWidth-box.width-8))+'px',
        top:Math.max(8,below?Math.min(near.bottom+6,innerHeight-box.height-8):near.top-box.height-6)+'px'});
    anchor.setAttribute('aria-expanded','true');
    const opened=pop={anchor,node};
    node.addEventListener('toggle',event=>{
        if(event.newState!=='closed')return;
        const inside=node.contains(document.activeElement) || document.activeElement===document.body;
        anchor.closedAt=performance.now();
        anchor.setAttribute('aria-expanded','false');
        node.remove();
        if(pop===opened)pop=null;
        if(inside && anchor.isConnected && !modalOpen())anchor.focus();
    });
    return true;
}
function closePop(){
    if(pop)pop.node.hidePopover();
}
// 開いた位置は固定なので、窓の大きさが変わったら閉じる。
window.addEventListener('resize',closePop);
function openMenu(anchor,items,options={}){
    const list=options.role==='listbox';
    const node=h('div',{className:options.className||'',role:options.role||'menu','aria-label':anchor.getAttribute('aria-label')||''});
    for(const item of items){
        if(item==='rule'){node.append(h('hr'));continue;}
        const row=h('button',{type:'button',className:'item'+(item.bad?' bad':''),role:list?'option':'menuitem',disabled:Boolean(item.disabled)},
            item.icon && icon(item.icon),
            h('span',{},h('span',{textContent:item.label}),item.note && h('small',{textContent:item.note})),
            item.selected && icon('check'));
        if(list)row.setAttribute('aria-selected',String(Boolean(item.selected)));
        row.onclick=()=>{closePop();anchor.closedAt=0;item.run();};
        node.append(row);
    }
    node.onkeydown=event=>{
        const rows=[...node.querySelectorAll('.item:enabled')],at=rows.indexOf(document.activeElement);
        const to={ArrowDown:at+1,ArrowUp:at-1,Home:0,End:rows.length-1}[event.key];
        if(to===undefined)return;
        event.preventDefault();
        rows[(to+rows.length)%rows.length].focus();
    };
    if(openPop(anchor,node))(node.querySelector('[aria-selected=true]')||node.querySelector('.item:enabled')).focus();
}
const tip=byId('tip');
function hint(anchor,text){
    const show=()=>{
        const message=text();
        if(!message)return;
        say(tip,message);
        tip.showPopover();
        const box=anchor.getBoundingClientRect();
        place(tip,{left:Math.max(8,Math.min(box.left+box.width/2-tip.offsetWidth/2,innerWidth-tip.offsetWidth-8))+'px',
            top:Math.max(8,box.top-tip.offsetHeight-6)+'px'});
    };
    const hide=()=>{if(tip.matches(':popover-open'))tip.hidePopover();};
    anchor.addEventListener('pointerenter',show);
    anchor.addEventListener('pointerleave',hide);
    anchor.addEventListener('focusin',show);
    anchor.addEventListener('focusout',hide);
}

/* ---- サイドバー */
const toggle=byId('toggle');
function drawer(open){
    const wasOpen=document.body.classList.contains('open');
    const shown=mobile.matches && open;
    document.body.classList.toggle('open',shown);
    byId('frame').inert=shown;
    toggle.setAttribute('aria-expanded',String(mobile.matches?shown:prefs.sidebar!=='compact'));
    if(shown)byId('close').focus();
    else if(wasOpen)toggle.focus();
}
toggle.onclick=()=>{
    if(!mobile.matches)setPref('sidebar',prefs.sidebar==='compact'?'wide':'compact');
    drawer(true);
};
byId('close').onclick=byId('shade').onclick=()=>drawer(false);
mobile.addEventListener('change',()=>drawer(false));

/* ---- 会話。履歴はこの画面のメモリだけに置く */
const modeNames={translate:t('翻訳'),chat:t('チャット'),learn:t('学習')};
const settingNames={translate:t('翻訳の設定'),chat:t('チャットの設定'),learn:t('学習の設定')};
const modeIcons={translate:'translate',chat:'chat-circle-dots',learn:'graduation-cap'};
const newNames={translate:t('新しく翻訳'),chat:t('新しく会話'),learn:t('新しく学習')};
let chats=[],chat,serial=0,renaming=false,booted=false;
function createChat(mode){
    return {id:++serial,mode,title:'',turns:[],node:h('div',{className:'thread'}),draft:'',fit:'',excel:null,updated:new Date()};
}
function showChat(next){
    if(chat)chat.draft=source.value;
    if(chat!==next){
        setQuote(null);
        setAttachment(null);
        report('');
        stopSpeech();
    }
    chat=next;
    stream.replaceChildren(chat.node);
    source.value=chat.draft;
    setMode(chat.mode);
    showView('chat');
    syncBlank();
    renderHistory();
    drawer(false);
    stream.scrollTop=stream.scrollHeight;
    syncLatest();
}
function newChat(){
    if(chat.turns.length)showChat(createChat(chat.mode));
    else{
        source.value=chat.fit='';
        chat.excel=null;
        setQuote(null);
        setAttachment(null);
        report('');
        showView('chat');
        drawer(false);
    }
    window.dispatchEvent(new Event('newchat'));
    source.focus();
}
byId('new').onclick=newChat;
function dayLabel(date){
    return date.toDateString()===new Date().toDateString()?t('今日'):t('{0}月{1}日',date.getMonth()+1,date.getDate());
}
function renderHistory(){
    if(renaming)return;
    const list=byId('history');
    list.replaceChildren();
    // 起動の読み込みが済むまでは、履歴の有無をまだ言わない。
    if(!chats.length){list.append(...(booted?[h('p',{className:'empty',textContent:t('履歴はまだありません')})]:Array.from({length:3},()=>h('div',{className:'past skel-row','aria-hidden':'true'},h('i')))));syncTitle();return;}
    let day;
    for(const item of [...chats].sort((a,b)=>b.updated-a.updated)){
        const label=dayLabel(item.updated);
        if(String(label)!==day)list.append(h('h3',{textContent:label}));
        day=String(label);
        const open=h('button',{type:'button',title:item.title,onclick:()=>{showChat(item);source.focus();}},icon(modeIcons[item.turns.at(-1).mode]),h('span',{textContent:item.title}));
        if(item===chat)open.setAttribute('aria-current','true');
        const more=iconButton(t('「{0}」の操作',item.title),'dots-three','',()=>openMenu(more,[
            {label:t('名前を変更'),icon:'pencil-simple',run:()=>renameChat(item,row)},
            {label:t('削除'),icon:'trash',bad:true,disabled:work?.chat===item,run:()=>removeChat(item)}
        ]));
        more.setAttribute('aria-haspopup','menu');
        const row=h('div',{className:'past'},open,more);
        list.append(row);
    }
    syncTitle();
}
function syncTitle(){
    say(byId('sessionName'),chat.title);
}
function renameChat(item,row){
    const input=h('input',{className:'field',value:String(item.title),maxLength:80,'aria-label':t('履歴の名前')});
    let done=false;
    const finish=keep=>{
        if(done)return;
        done=true;
        renaming=false;
        const name=input.value.trim();
        if(keep && name && name!==String(item.title))item.title=name;
        renderHistory();
    };
    input.onblur=()=>finish(true);
    input.onkeydown=event=>{
        if(event.isComposing)return;
        if(event.key==='Enter'){event.preventDefault();finish(true);}
        if(event.key==='Escape'){event.preventDefault();event.stopPropagation();finish(false);}
    };
    renaming=true;
    row.replaceChildren(input);
    input.focus();
    input.select();
}
async function removeChat(item){
    if(!await ask(t('「{0}」と結果を消します。元に戻せません。',clip(item.title,40)),'履歴を削除',t('{0}を削除しますか？',modeNames[item.mode]),true))return;
    chats=chats.filter(other=>other!==item);
    for(const turn of item.turns)turn.release?.();
    if(item===chat)showChat(createChat(item.mode));
    else renderHistory();
    toast('削除しました');
}
// モードごとの見出し。並びは modeNames と同じ。
const headlines=['文章・資料を翻訳','翻訳や表現を相談','英語表現を練習'];
let headlineAt=0;
function drawHeadline(){
    byId('headline').textContent=t(headlines[headlineAt]);
}
function syncBlank(){
    byId('chatView').classList.toggle('blank',!chat.turns.length);
}
const views={chat:byId('chatView'),pdf:byId('pdfPanel'),bench:byId('benchPanel')};
function showView(name){
    view=name;
    for(const [key,node] of Object.entries(views))node.hidden=key!==name;
    window.dispatchEvent(new Event('viewchange'));
}

/* ---- 会話の一往復 */
function addTurn(title,...bubble){
    const last=chat.turns.at(-1);
    const turn={chat,mode:chat.mode,node:h('article',{className:'turn'}),card:null};
    if(last && last.mode!==turn.mode)chat.node.append(h('div',{className:'divider'},h('span',{textContent:t('{0}に切り替え',modeNames[turn.mode])})));
    if(bubble.length)turn.node.append(h('div',{className:'bubble'},...bubble));
    if(!chat.title)chat.title=title instanceof Phrase?title:clip(title,40)||modeNames[turn.mode];
    chat.turns.push(turn);
    chat.node.append(turn.node);
    if(!chats.includes(chat))chats.push(chat);
    touch(turn);
    syncBlank();
    stream.scrollTop=stream.scrollHeight;
    return turn;
}
function touch(turn){
    turn.chat.updated=new Date();
    turn.chat.mode=turn.mode;
    renderHistory();
}
function setCard(turn,node){
    if(turn.card)turn.card.replaceWith(node);
    else turn.node.append(node);
    turn.card=node;
    if(turn.chat===chat)settle(turn);
}
function settle(turn){
    // 結果が画面より長いときは、頭から読めるように始まりをそろえる。
    const top=turn.node.offsetTop-stream.offsetTop-14;
    stream.scrollTop=Math.min(top,stream.scrollHeight-stream.clientHeight);
    syncLatest();
}
function syncLatest(){
    byId('toLatest').hidden=!chat?.turns.length || stream.scrollHeight-stream.scrollTop-stream.clientHeight<120;
}
stream.addEventListener('scroll',syncLatest,{passive:true});
byId('toLatest').onclick=()=>stream.scrollTo({top:stream.scrollHeight,behavior:still()?'auto':'smooth'});
function langBadge(code){
    return h('b',{className:'lang',textContent:code});
}
function cardTab(...parts){
    return h('div',{className:'tab'},...parts);
}
const directionNames={auto:'自動判定',ja_to_en:'日本語から英語',en_to_ja:'英語から日本語'};
function directionTab(direction,label){
    return cardTab(h('span',{textContent:t(directionNames[direction])}),label && h('em',{textContent:label}));
}
function alertBox(kind,name,...children){
    return h('div',{className:'alert '+kind},icon(name,true),h('div',{},...children));
}
function meter(value,total,label){
    const node=document.createElementNS(svgSpace,'svg');
    node.setAttribute('class','meter');
    node.setAttribute('viewBox','0 0 100 4');
    node.setAttribute('preserveAspectRatio','none');
    node.setAttribute('role','img');
    say(node,t(label),'aria-label');
    node.innerHTML='<rect class="track" width="100" height="4" rx="2"/><rect class="bar-fill" height="4" rx="2"/>';
    node.lastElementChild.setAttribute('width',String(Math.max(0,Math.min(100,value/total*100))));
    return node;
}
const stepLabels={translate:'翻訳しています',audit:'数値と書式を確かめています',back_check:'戻し訳を作っています',compare:'原文と戻し訳を比べています',
    refine:'訳文を直しています',ask:'回答を準備しています',alternatives:'別の訳を考えています',chat:'回答を書いています',learn:'内容を見ています',
    shorten:'訳文を短くしています',render_source:'原本のPDFを作っています',layout:'枠に収まるよう整えています',render:'仕上がりのPDFを作っています',
    vision:'仕上がりを画像で確かめています',rewrite:'言い回しを直しています'};
function waitLabel({step,progress}){
    if(!step)return t('Copilot に接続しています');
    if(['warming','queued','preparing'].includes(progress?.stage))return t('新しいチャットを準備しています');
    return t(stepLabels[step]||'処理しています');
}
let work,workTimer;
function setBusy(value){
    busy=value;
    byId('send').hidden=value;
    byId('cancel').hidden=!value;
    byId('progress').hidden=!value;
    byId('signin').disabled=value;
    syncComposer();
    window.dispatchEvent(new Event('busychange'));
}
function startWork(label,turn){
    work={chat:turn?.chat,label:'',started:performance.now(),marks:new Set()};
    byId('cancel').disabled=true;
    const seconds=h('span',{'aria-hidden':'true'});
    byId('progress').replaceChildren(h('span'),seconds);
    work.marks.add(seconds);
    setWork(label);
    workTimer=setInterval(tickWork,1000);
    setBusy(true);
}
function setWork(label){
    if(String(work.label)===String(label))return;
    work.label=t(label);
    say(byId('progress').firstElementChild,work.label);
    if(work.line)say(work.line,work.label);
    tickWork();
}
function tickWork(){
    const text=String(t('（{0} 秒）',Math.floor((performance.now()-work.started)/1000)));
    for(const mark of work.marks)mark.textContent=text;
}
function endWork(){
    clearInterval(workTimer);
    work=null;
    byId('progress').replaceChildren();
    setBusy(false);
    renderHistory();
}
const succeeded=['completed','succeeded'];
async function runJob(kind,body,onTick,cancel=byId('cancel')){
    cancel.hidden=false;
    cancel.disabled=true;
    try{
        const {id}=await api('jobs/'+kind,body);
        const route='jobs/'+id;
        cancel.onclick=async()=>{
            cancel.disabled=true;
            if(work)setWork('キャンセルしています');
            try{await api(route+'/cancel',{});}
            catch{if(cancel.onclick)cancel.disabled=false;}
        };
        cancel.disabled=false;
        for(;;){
            const answer=await api(route);
            if(succeeded.includes(answer.status))return answer;
            if(answer.status!=='running')throw new Error(answer.status);
            if(!cancel.disabled)onTick?.(answer);
            await new Promise(resolve=>setTimeout(resolve,300));
        }
    }finally{
        cancel.onclick=null;
        if(cancel!==byId('cancel'))cancel.hidden=true;
    }
}
// 一往復の結果を待ち、カードを差し替える。task は画面に置くカードを返す。
async function perform(turn,label,task,tab){
    if(busy)return;
    const seconds=h('span',{'aria-hidden':'true'}),line=h('span',{textContent:t(label)});
    const partial=h('div',{className:'card-text partial',hidden:true}),bar=h('div',{className:'meter-line',hidden:true});
    const spinner=icon('circle-notch');
    spinner.classList.add('spin');
    // 訳文が入る場所を、同じ高さの行で先に取っておく。
    const lines=h('div',{className:'skel-text','aria-hidden':'true'},h('i'),h('i'));
    const card=h('div',{className:'card'+(tab?'':' plain')},tab,partial,lines,h('div',{className:'wait'},spinner,h('span',{},line,seconds)),bar);
    report('');
    setCard(turn,card);
    startWork(label,turn);
    work.line=line;
    work.marks.add(seconds);
    tickWork();
    const tick=answer=>{
        let text=answer.label||waitLabel(answer);
        if(answer.batch?.total>1){
            text=t('{0} {1} / {2}',text,answer.batch.done,answer.batch.total);
            bar.hidden=false;
            bar.replaceChildren(meter(answer.batch.done,answer.batch.total,'進み具合'));
        }
        say(line,text);
        setWork(text);
        if(answer.preview?.displayText && partial.textContent!==answer.preview.displayText){
            lines.remove();
            partial.hidden=false;
            partial.textContent=answer.preview.displayText;
            if(turn.chat===chat)stream.scrollTop=stream.scrollHeight;
        }
    };
    try{
        const done=await task(tick,card);
        if(leaving)return;
        touch(turn);
        setCard(turn,done);
        return true;
    }catch(error){
        if(leaving)return;
        setCard(turn,failureCard(error,()=>perform(turn,label,task,tab)));
        return false;
    }finally{
        endWork();
        void refreshBridge();
    }
}
const failureGuide=new Map([
    ['review_expired','戻し訳の対象が見つかりません。翻訳し直してから確認してください。'],
    ['security_check','セキュリティ確認が必要です。Copilot の画面で確認を済ませて再試行してください。'],
    ['service_busy','Copilot が混雑しています。少し待ってから再試行してください。'],
    ['limit_reached','Copilot の利用上限に達しました。利用枠が回復してから再試行してください。'],
    ['model_limit','モデルの上限に達しました。時間をおいて再試行してください。'],
    ['timeout','時間内に終わりませんでした。入力を小さく分けて再試行してください。'],
    ['stall_timeout','応答の途中で進行が止まりました。接続を確認してから再試行してください。'],
    ['cdp_disconnected','Edge との接続が切れました。アプリを開き直してください。'],
    ['model_unavailable','指定したモデルを利用できません。業務版 Copilot の利用状態を確認してください。'],
    ['upload_failed','添付ファイルを送信できませんでした。サイズを小さくして再試行してください。'],
    ['truncated','応答が途中で途切れました。範囲を小さくして再試行してください。'],
    ['translation_audit','訳文の数値や書式を確認できませんでした。原文を短く分けて再試行してください。'],
    ['invalid_item_ids','原文と訳文の対応が崩れました。対象を分割して再試行してください。'],
    ['pass2_issues','訳文の内容確認で問題が見つかりました。原文を確認して再試行してください。'],
    ['signin_required','サインインが必要です。業務版 M365 Copilot にサインインしてください。'],
    ['cancelled','キャンセルしました。再開するにはもう一度送信してください。'],
    ['invalid_ocr_output','原文と訳文を読み分けられませんでした。文字がはっきり見える範囲を選び直してください。'],
    ['update_disabled','公開 GitHub からの更新は無効です。標準の共有フォルダから起動してください。'],
    ['refused','Copilot が回答を拒否しました。入力内容を見直してください。'],
    ['incomplete','応答の完了を確認できませんでした。原文を分けて再試行してください。'],
    ['cdp_error','Edge の操作に失敗しました。Copilot の画面を確認し、アプリを開き直してください。'],
    ['chat_not_ready','新しいチャットを準備できませんでした。サインイン状態を確認して再試行してください。'],
    ['profile_in_use','専用の Edge プロファイルが使用中です。先に開いた翻訳画面を閉じてください。'],
    ['edge_missing','Microsoft Edge が見つかりません。管理者にインストールを依頼してください。'],
    ['input_failed','原文を入力できませんでした。Copilot の入力欄を確認して再試行してください。'],
    ['send_failed','送信に失敗しました。ネットワーク接続を確認して再試行してください。'],
    ['shorten_logic','短縮すると意味が変わる可能性があります。簡潔以外の文体を選んでください。'],
    ['shorten_audit','短縮した訳文の数値や書式が一致しません。簡潔以外の文体で再試行してください。'],
    ['numeric_mask_leak','数値を保護できず送信を中止しました。原文の数値表記を確認してください。'],
    ['invalid_mode_output','Copilot の返事を読み取れませんでした。もう一度送信してください。'],
    ['empty_translation','訳文が空でした。原文を確認してもう一度送信してください。'],
    ['text_too_long','文章が長すぎます。いくつかに分けて送信してください。'],
    ['style_not_found','選んだ文体が見つかりません。文体を選び直してください。'],
    ['invalid_input','入力を受け付けられませんでした。内容を見直して送信してください。'],
    ['invalid_options','選んだ条件を受け付けられませんでした。言語と文体を選び直してください。'],
    ['request_failed','送信できませんでした。ファイルを小さくして再試行してください。'],
    ['file_type','対応していない形式です。Excel・CSV・PDF・テキスト・画像を選んでください。'],
    ['file_read','ファイルを読み込めませんでした。ほかのアプリで開いていないか確認してください。'],
    ['large','ファイルが大きすぎます。分割してから選び直してください。'],
    ['invalid_workbook','Excel ファイルを読み取れませんでした。Excel で開いて保存し直してください。'],
    ['workbook_integrity','訳した Excel に欠けが見つかったため中止しました。もう一度送信してください。'],
    ['workbook_interrupted','Excel の処理が途中で止まりました。もう一度送信してください。'],
    ['invalid_text_file','ファイルの文字を読み取れませんでした。UTF-8 で保存し直してください。'],
    ['text_file_integrity','ファイルの形を保てなかったため中止しました。もう一度送信してください。'],
    ['invalid_csv','CSV を読み取れませんでした。区切りと引用符を確認してください。'],
    ['workbench_expired','このブックの控えが消えました。もう一度 Excel を翻訳してください。'],
    ['busy','別の処理が動いています。終わってからもう一度送信してください。'],
    ['export_failed','PDF を書き出せませんでした。ページを減らして再試行してください。']
]);
function failureText(error){
    return t(failureGuide.get(error.message)||'処理できませんでした。接続と入力内容を確認して再試行してください。');
}
function failureKind(code){
    return ['signin_required','security_check','model_limit','limit_reached','service_busy','cancelled'].includes(code)?'warn':'bad';
}
const needsSignin=code=>code==='signin_required' || code==='security_check';
function signinButton(){
    return button('サインイン','sign-in','outline sm',()=>signin());
}
function showFailure(error,status=byId('status')){
    notifyAt(status,failureText(error),failureKind(error.message));
    if(needsSignin(error.message))status.append(signinButton());
}
function failureCard(error,retry){
    const kind=failureKind(error.message);
    const again=button('もう一度','arrows-clockwise','outline sm',()=>{if(!busy)retry();});
    const box=alertBox(kind==='warn'?'':'bad',kind==='warn'?'warning':'x-circle',h('p',{textContent:failureText(error)}),
        h('div',{className:'row'},needsSignin(error.message) && signinButton(),again));
    box.setAttribute('role','alert');
    return h('div',{className:'card plain failed'},box);
}

/* ---- 読み上げ。Windows に入っている音声だけを使う */
let speech;
function speechLabel(target,on){
    if(on){
        target.speechFace=[...target.childNodes];
        target.replaceChildren(icon('stop-circle'),h('span',{textContent:t('停止'),'data-wide':target.textContent}));
        say(target,t('読み上げを停止'),'aria-label');
    }else{
        target.replaceChildren(...target.speechFace);
        say(target,'','aria-label');
        target.removeAttribute('aria-label');
    }
    target.setAttribute('aria-pressed',String(on));
}
function stopSpeech(){
    if(!speech)return;
    const {target,context}=speech;
    speech=null;
    context.close();
    window.speechSynthesis?.cancel();
    speechLabel(target,false);
}
function speechParts(text){
    const parts=[];
    let rest=text.trim();
    while(rest.length>3500){
        const cut=Math.max(...['\n','。','. '].map(mark=>rest.lastIndexOf(mark,3500)));
        const at=cut>1000?cut+1:3500;
        parts.push(rest.slice(0,at));
        rest=rest.slice(at);
    }
    return [...parts,rest];
}
function speakLocally(text,lang){
    const voice=window.speechSynthesis?.getVoices().find(item=>item.localService && item.lang.toLowerCase().startsWith(lang));
    if(!voice)throw new Error('no_voice');
    return new Promise((resolve,reject)=>{
        const line=new SpeechSynthesisUtterance(text);
        line.voice=voice;
        line.lang=voice.lang;
        line.rate={slow:.8,normal:1,fast:1.3}[prefs.ttsRate];
        line.onend=resolve;
        line.onerror=()=>reject(new Error('speech'));
        window.speechSynthesis.speak(line);
    });
}
async function speak(target,text,lang){
    if(speech?.target===target){stopSpeech();return;}
    stopSpeech();
    const mine=speech={target,context:new AudioContext()};
    speechLabel(target,true);
    try{
        for(const part of speechParts(text)){
            const data=await api('tts',{text:part,lang,rate:prefs.ttsRate});
            if(speech!==mine)return;
            if(!data.available){await speakLocally(part,lang);continue;}
            const node=mine.context.createBufferSource();
            node.buffer=await mine.context.decodeAudioData(bytesOf(data.audioBase64).buffer);
            if(speech!==mine)return;
            node.connect(mine.context.destination);
            node.start();
            await new Promise(resolve=>{node.onended=resolve;});
            if(speech!==mine)return;
        }
    }catch(error){
        if(speech!==mine)return;
        const message=error.message==='no_voice'
            ?t('{0}の音声がこの PC にありません。Windows の設定で音声を追加してください。',languageNames[lang])
            :'読み上げできませんでした。Windows の音声の設定を確認してください。';
        if(byId('settings').open)notifyAt(byId('settingsStatus'),message,'warn');
        else report(message,'warn');
    }
    if(speech===mine)stopSpeech();
}

/* ---- 翻訳カード */
const issueLabels={numbers:'数値',negation:'否定',condition:'条件',comparison:'比較',exclusion:'除外',taxExcluded:'税抜',taxIncluded:'税込',untranslated:'未翻訳の語'};
const issueNames=codes=>new Listed('・',codes.map(code=>t(issueLabels[code]||code)));
const verdicts={ok:['good','check-circle','問題なく伝わります'],caution:['','warning','伝わりますが、直せる点があります'],wrong:['bad','x-circle','誤りがあります']};
let writingStyles={presets:[],brief:{id:'brief',name:'簡潔（表・枠向け）'},custom:[]};
function styleName(id){
    if(id==='full')return t('標準');
    const own=writingStyles.custom.find(item=>item.id===id);
    return own?own.name:t([...writingStyles.presets,writingStyles.brief].find(item=>item.id===id)?.name||'ビジネス');
}
function textOptions(){
    return {direction:requestedDirection(),style:prefs.writingStyle,manner:prefs.manner,notesLevel:prefs.notesLevel,
        useGlossary:prefs.useGlossary==='on',unitMode:prefs.unitMode,back_check:prefs.autoBackCheck==='on'};
}
function runTranslate(text){
    const body={action:'translate',text,...textOptions()};
    const turn=addTurn(text,text);
    return translateTurn(turn,body);
}
function translateTurn(turn,body){
    const label=body.manner==='literal'?t('{0}・直訳',styleName(body.style)):styleName(body.style);
    const tab=directionTab(body.direction,label);
    return perform(turn,'Copilot に接続しています',async(tick)=>{
        const data=await runJob('text',body,tick);
        const run={text:body.text,direction:data.resolvedDirection,style:body.style,unitMode:body.unitMode,manner:body.manner,label,
            translation:data.displayText,notes:data.notes||[],alternatives:[],logic:data.logicCheck?.issues||[],
            reviewId:data.reviewId,back:data.backCheck?.verdict || data.backCheck?.failed?data.backCheck:null,backOpen:true};
        turn.run=run;
        if(prefs.autoCopy==='on')autoCopy(run);
        return translationCard(turn,run);
    },tab);
}
async function autoCopy(run){
    try{await putClipboard(run);toast('訳文をコピーしました','copy');}
    catch{toast('自動でコピーできませんでした。「コピー」を押してください','warning');}
}
function redraw(turn,run){
    const at=stream.scrollTop;
    const next=translationCard(turn,run);
    turn.card.replaceWith(next);
    turn.card=next;
    stream.scrollTop=at;
    return next;
}
function noteList(notes){
    return h('ul',{className:'notes'},notes.map(note=>h('li',{},note.term && h('b',{textContent:note.term}),h('span',{textContent:note.text}))));
}
function translationCard(turn,run){
    const target=run.direction==='en_to_ja'?'ja':'en';
    if(run.fit?.isGrid)return snippetTable(turn,run,target);
    const card=h('div',{className:'card'},directionTab(run.direction,run.label),run.fit && fitLine(turn,run),
        h('div',{className:'card-text',textContent:run.translation,lang:target}));
    const unsaid=unsaidLogic(run);
    if(run.warnings?.length)card.append(warningBox(run)||'');
    if(unsaid.length && run.back?.verdict!=='ok'){
        card.append(alertBox('','warning',h('p',{textContent:t('原文の{0}にあたる表現が、訳文に見当たりません。戻し訳で確かめてください。',issueNames(unsaid))})));
    }
    if(run.notes.length)card.append(noteList(run.notes));
    if(run.alternatives.length)card.append(alternativeList(turn,run));
    const listen=button('読み上げ','speaker-high','ghost',()=>speak(listen,run.translation,target));
    const copy=copyButton('ghost',()=>copyRun(copy,run));
    const other=!run.fit && button('別の訳','arrows-split','ghost',()=>findAlternatives(turn,run,other));
    if(other){
        other.disabled=run.text.length>3000;
        other.dataset.act='alternatives';
    }
    const back=button('戻し訳','arrow-counter-clockwise','toggle push',()=>toggleBack(turn,run));
    back.setAttribute('aria-pressed',String(Boolean(run.back && run.backOpen)));
    back.dataset.act='back';
    copy.dataset.act='copy';
    listen.dataset.act='speak';
    const refine=button('調整','pencil-simple-line','ghost',()=>setQuote({kind:'refine',run,turn}));
    const question=button('質問','question','ghost',()=>setQuote({kind:'ask',run,turn}));
    refine.dataset.act='refine';
    question.dataset.act='ask';
    if(run.back && run.backOpen)card.append(backPanel(turn,run));
    card.append(h('div',{className:'card-ops'},[copy,listen,other,refine,question,back].filter(Boolean)));
    return card;
}
function alternativeList(turn,run){
    return h('div',{className:'alts'},h('h3',{textContent:t('別の訳')}),run.alternatives.map(item=>{
        const row=h('div',{className:'alt',onclick:event=>{
            if(busy || selecting(row,event))return;
            const previous={text:run.translation,note:t('直前に使っていた訳')};
            run.alternatives=[previous,...run.alternatives.filter(other=>other!==item)];
            run.translation=item.text;
            run.reviewId=run.back=null;
            run.logic=[];
            redraw(turn,run);
            toast('訳文を差し替えました');
        }},h('p',{textContent:item.text}),item.note && h('small',{textContent:item.note}),button('この訳を使う','','outline sm'));
        return row;
    }));
}
// カードの中だけの追加処理。失敗してもカードの訳文は残す。
async function sideJob(turn,label,task,shown){
    if(busy)return;
    const seconds=h('span',{'aria-hidden':'true'}),spinner=icon('circle-notch'),line=h('span',{textContent:t(label)});
    spinner.classList.add('spin');
    const wait=h('div',{className:'wait'},spinner,h('span',{},line,seconds));
    turn.card.insertBefore(wait,turn.card.lastElementChild);
    if(turn.chat===chat)wait.scrollIntoView({block:'nearest'});
    report('');
    startWork(label,turn);
    work.line=line;
    work.marks.add(seconds);
    tickWork();
    try{await task(answer=>{const label=waitLabel(answer);say(line,label);setWork(label);});}
    catch(error){if(!leaving)showFailure(error);}
    finally{
        wait.remove();
        endWork();
        const fresh=leaving?null:redraw(turn,turn.run).querySelector(shown);
        if(fresh && turn.chat===chat)fresh.scrollIntoView({block:'nearest'});
        void refreshBridge();
    }
}
function findAlternatives(turn,run){
    return sideJob(turn,'別の訳を考えています',async tick=>{
        const data=await runJob('text',{action:'alternatives',text:run.text,direction:run.direction,style:run.style,unitMode:run.unitMode,useGlossary:prefs.useGlossary==='on'},tick);
        run.alternatives=data.alternatives;
    },'.alts');
}
function toggleBack(turn,run){
    if(run.back){
        run.backOpen=!run.backOpen;
        const next=redraw(turn,run);
        next.querySelector('[data-act=back]').focus();
        next.querySelector('.back')?.scrollIntoView({block:'nearest'});
        return;
    }
    return checkBack(turn,run);
}
function checkBack(turn,run){
    run.back=null;
    const direct={text:run.text,quotedTranslation:run.translation,direction:run.direction,unitMode:run.unitMode};
    return sideJob(turn,'戻し訳で確かめています',async tick=>{
        try{
            let data;
            try{data=await runJob('backcheck',run.reviewId?{id:run.reviewId}:direct,tick);}
            catch(error){
                if(error.message!=='review_expired')throw error;
                data=await runJob('backcheck',direct,tick);
            }
            run.back=data.backCheck;
        }catch(error){
            if(error.message==='cancelled')throw error;
            run.back={text:'',verdict:'',failed:error.message,issues:[]};
        }
        run.backOpen=true;
    },'.back');
}
function backPanel(turn,run){
    const {back}=run;
    const panel=h('div',{className:'back'},h('h3',{textContent:t('戻し訳')}));
    if(back.text)panel.append(h('p',{className:'text',textContent:back.text}));
    const again=button('もう一度確かめる','arrows-clockwise','outline sm',()=>checkBack(turn,run));
    if(back.failed || !verdicts[back.verdict]){
        const code=back.failed||'invalid_mode_output';
        panel.append(alertBox(failureKind(code)==='bad'?'bad':'',failureKind(code)==='bad'?'x-circle':'warning',
            h('p',{textContent:failureText(new Error(code))}),h('div',{className:'row'},needsSignin(code) && signinButton(),again)));
        return panel;
    }
    const [kind,name,label]=verdicts[back.verdict];
    const box=alertBox(kind,name,h('b',{textContent:serverText(back.verdictLabel||label)}));
    box.dataset.verdict=back.verdict;
    if(back.issues?.length)box.lastElementChild.append(h('ul',{},back.issues.map(text=>h('li',{textContent:serverText(typeof text==='string'?text:text.text)}))));
    if(back.verdict!=='ok'){
        box.lastElementChild.append(h('div',{className:'row'},
            back.issues?.length>0 && button('指摘に沿って直す','pencil-simple-line','outline sm',()=>{
                if(!busy)runRefine(run,('次の指摘に沿って直してください。\n'+back.issues.join('\n')).slice(0,2000),t('指摘に沿って直す'));
            }),again));
    }
    panel.append(box);
    return panel;
}
function runRefine(run,instruction,shown=instruction){
    const body={action:'refine',text:run.text,quotedTranslation:run.translation,instruction,...textOptions(),
        direction:run.direction,style:run.style,manner:run.manner||'natural',unitMode:run.unitMode};
    return translateTurn(addTurn(shown,h('span',{className:'kind',textContent:t('訳文の調整')}),shown),body);
}
function runAsk(run,instruction){
    const turn=addTurn(instruction,h('span',{className:'kind',textContent:t('訳文への質問')}),instruction);
    const body={action:'ask',text:run.text,quotedTranslation:run.translation,instruction,direction:run.direction,style:run.style,unitMode:run.unitMode,detailLevel:locals.detailLevel};
    return perform(turn,'Copilot に接続しています',async tick=>{
        const data=await runJob('text',body,tick);
        return sectionCard(data.sections,data.displayText);
    });
}
const callouts={'メモ':['note',''],'ヒント':['lightbulb',''],'重要':['seal-warning','warn'],'注意':['warning','warn']};
function sectionCard(sections,plain){
    const card=h('div',{className:'card plain'});
    for(const part of sections?.length?sections:[{kind:'prose',text:plain}]){
        if(part.kind!=='callout'){card.append(h('div',{className:'prose',textContent:part.text}));continue;}
        const [name,tone]=callouts[part.label]||callouts['メモ'];
        card.append(h('div',{className:'callout','data-tone':tone},icon(name,true),h('b',{textContent:t(part.label||'メモ')}),h('p',{textContent:part.text})));
    }
    const copy=button('コピー','copy','ghost',()=>copyText(copy,plain));
    const lang=/[ぁ-んァ-ヶ一-龯]/.test(plain)?'ja':'en';
    const listen=button('読み上げ','speaker-high','ghost',()=>speak(listen,plain,lang));
    card.append(h('div',{className:'card-ops'},copy,listen));
    return card;
}

/* ---- ファイル */
const fileIcons={xlsx:'file-xls',csv:'file-csv',text:'file-text',pdf:'file-pdf',image:'image'};
const kinds={xlsx:'xlsx',xlsm:'xlsx',csv:'csv',pdf:'pdf',png:'image',jpg:'image',jpeg:'image',webp:'image',bmp:'image'};
for(const extension of ['txt','md','json','html','htm','xml','srt','vtt'])kinds[extension]='text';
// PDF と画像の画面は後から読み込まれ、ここに受け口を置く。
const handlers={pdf:null,image:null,capture:null};
let attachment;
function sizeLabel(size){
    return size<1024*1024?Math.max(1,Math.round(size/1024))+' KB':(size/1024/1024).toFixed(1)+' MB';
}
function attachFile(file){
    if(busy || !file || modalOpen())return;
    // 断りの文は会話の画面に出るので、比較画面にいても先に戻る。
    if(view!=='chat')showView('chat');
    const kind=kinds[file.name.split('.').pop().toLowerCase()] || (file.type.startsWith('image/')?'image':null);
    if(!kind){reportFile(failureGuide.get('file_type'));return;}
    if(file.size>(kind==='pdf'?45:47)*1024*1024){
        report(t('ファイルが大きすぎます。{0} MB 以下に分割してください。',kind==='pdf'?45:47),'warn');
        return;
    }
    if(!file.size){report('ファイルが空です。中身のあるファイルを選んでください。','warn');return;}
    report('');
    setQuote(null);
    setMode('translate');
    setAttachment({file,name:file.name||t('貼り付けた画像')+'.png',kind,note:sizeLabel(file.size)});
    if(kind==='pdf')handlers.pdf.attach(attachment);
    byId('send').focus();
}
function setAttachment(next){
    if(attachment && attachment!==next)attachment.drop?.();
    attachment=next;
    syncComposer();
}
byId('detach').onclick=()=>{setAttachment(null);report('');source.focus();};
byId('attachView').onclick=()=>attachment?.open?.();
byId('attach').onclick=()=>byId('file').click();
byId('file').onchange=event=>{
    const file=event.target.files[0];
    event.target.value='';
    attachFile(file);
};
let dragDepth=0;
const dragsFile=event=>event.dataTransfer?.types.includes('Files');
window.addEventListener('dragenter',event=>{
    if(!dragsFile(event))return;
    dragDepth++;
    byId('dropCover').hidden=busy || modalOpen();
});
window.addEventListener('dragover',event=>{if(dragsFile(event))event.preventDefault();});
window.addEventListener('dragleave',()=>{if(--dragDepth<=0){dragDepth=0;byId('dropCover').hidden=true;}});
window.addEventListener('drop',event=>{
    dragDepth=0;
    byId('dropCover').hidden=true;
    if(!event.dataTransfer?.files.length)return;
    event.preventDefault();
    attachFile(event.dataTransfer.files[0]);
});
source.addEventListener('paste',event=>{
    const data=event.clipboardData,file=data?.files[0];
    if(file && !data.types.includes('text/plain')){
        event.preventDefault();
        attachFile(file);
        return;
    }
    // 入力欄への反映はブラウザーに任せる。範囲の情報は、全文を貼り付けたときだけ使える。
    if(data && chat.mode==='translate' && !quote)
        noteRange(data.getData('text/plain'),data.getData('text/html'),source.selectionStart===0 && source.selectionEnd===source.value.length);
});
function fileBubble(name,kind){
    return h('span',{className:'file'},icon(fileIcons[kind]),h('span',{textContent:name}));
}
function runFile(item){
    const grid=item.kind==='xlsx' && prefs.xlsxLayoutMode==='grid_pdf_fit';
    const vision=prefs.xlsxVisionCheck==='on';
    const turn=addTurn(item.name,fileBubble(item.name,item.kind));
    const options={direction:requestedDirection(),unitMode:prefs.unitMode,style:prefs.writingStyle,manner:prefs.manner,useGlossary:prefs.useGlossary==='on'};
    if(item.kind==='xlsx')Object.assign(options,{layoutMode:prefs.xlsxLayoutMode,visionCheck:vision});
    return perform(turn,'ファイルを準備しています',async(tick,card)=>{
        const steps=grid?gridSteps(vision):null;
        if(steps){
            card.querySelector('.skel-text').remove();
            card.append(steps.node);
        }
        const body={name:item.name,data:await toBase64(item.file),...options};
        const data=await runJob('file',body,answer=>{tick(answer);steps?.move(answer.step);});
        if(data.workbenchId || data.preview){
            const card=benchCard(turn,item.name,data);
            queueMicrotask(()=>{if(turn.chat===chat && view==='chat')turn.openBench();});
            return card;
        }
        return savedCard(item,data);
    });
}
function gridSteps(vision){
    const labels=['原本のPDFを作る','翻訳する','枠とページに収める'];
    if(vision)labels.push('仕上がりを画像で確かめる');
    const at={render_source:0,translate:1,audit:1,shorten:2,layout:2,render:2,rewrite:2,vision:3};
    const node=h('ol',{className:'steps'},labels.map(label=>h('li',{},icon('circle-notch'),h('span',{textContent:t(label)}))));
    let current=-1;
    const move=step=>{
        const next=at[step];
        if(next===undefined || next<=current)return;
        current=next;
        [...node.children].forEach((row,i)=>{
            row.className=i<current?'done':i===current?'now':'';
            drawIcon(row.firstElementChild,i<current?'check-circle':'circle-notch',i<current);
            row.firstElementChild.classList.toggle('spin',i===current);
        });
    };
    return {node,move};
}
function decodeText(bytes){
    try{return new TextDecoder('utf-8',{fatal:true}).decode(bytes);}
    catch{return new TextDecoder('shift_jis').decode(bytes);}
}
function savedCard(item,data){
    const name=item.name.replace(/(\.[^.]+)$/,t('_翻訳')+'$1');
    const bytes=bytesOf(data.data);
    const card=h('div',{className:'card plain file-card'});
    const peek=data.textPreview ?? (item.kind==='csv'?decodeText(bytes).slice(0,2000):'');
    if(peek)card.append(h('p',{className:'section-label',textContent:t('訳文のはじめの部分')}),h('div',{className:'peek',textContent:peek+(data.previewTruncated || (item.kind==='csv' && bytes.length>6000)?'\n…':'')}));
    for(const warning of data.warnings||[])card.append(alertBox('','warning',h('p',{textContent:serverText(warning)})));
    card.append(h('div',{className:'saved'},icon(fileIcons[item.kind]),h('span',{textContent:name}),
        button('ダウンロード','download-simple','strong sm',()=>saveBlob(new Blob([bytes]),name))));
    return card;
}

/* ---- コンポーザー */
const languages={src:'auto',dst:'auto'};
let quote;
function requestedDirection(){
    if(languages.src!=='auto')return languages.src==='ja'?'ja_to_en':'en_to_ja';
    return languages.dst==='auto'?'auto':languages.dst==='en'?'ja_to_en':'en_to_ja';
}
function guessDirection(text){
    // サーバーの自動判定と同じ割合で決める。
    const japanese=(text.match(/[぀-ヿ㐀-䶿一-鿿々〆ｦ-ﾟ]/g)||[]).length;
    const latin=(text.match(/[A-Za-z]/g)||[]).length;
    return latin && japanese/(japanese+latin)<.15?'en_to_ja':'ja_to_en';
}
const languageNames={auto:t('自動判定'),ja:t('日本語'),en:t('英語')};
// 訳文の側は、日本語なら英語、英語なら日本語になることを名前で示す。
const targetNames={...languageNames,auto:t('日英自動')};
const isPlain=()=>attachment?.kind==='pdf' || attachment?.kind==='image';
function syncLanguages(){
    for(const [id,name] of [['srcLang',languageNames[languages.src]],['dstLang',targetNames[languages.dst]]])byId(id).replaceChildren(h('span',{textContent:name}),icon('caret-down'));
    byId('swap').setAttribute('aria-disabled',String(languages.src==='auto'));
    const style=isPlain()?locals.plainStyle:prefs.writingStyle;
    byId('stylePick').replaceChildren(h('span',{textContent:isPlain() && style==='brief'?t('簡潔'):styleName(style)}),icon('caret-down'));
}
function pickSource(value){
    languages.src=value;
    if(value!=='auto')languages.dst=value==='ja'?'en':'ja';
    else languages.dst='auto';
    syncLanguages();
}
function pickTarget(value){
    languages.dst=value;
    if(value==='auto')languages.src='auto';
    else if(languages.src!=='auto')languages.src=value==='ja'?'en':'ja';
    syncLanguages();
}
byId('srcLang').onclick=()=>openMenu(byId('srcLang'),['auto','ja','en'].map(value=>({
    label:languageNames[value],selected:languages.src===value,run:()=>pickSource(value)})),{role:'listbox'});
byId('dstLang').onclick=()=>openMenu(byId('dstLang'),['auto','en','ja'].map(value=>({
    label:targetNames[value],note:value==='auto'?t('日本語は英語に、英語は日本語に訳します'):'',
    selected:languages.dst===value,run:()=>pickTarget(value)})),{role:'listbox'});
let turns=0;
byId('swap').onclick=()=>{
    if(languages.src==='auto')return;
    pickSource(languages.src==='ja'?'en':'ja');
    place(byId('swap').firstElementChild,{transform:'rotate('+(++turns*180)+'deg)'});
};
hint(byId('swapWrap'),()=>languages.src==='auto'?t('「自動判定」のときは入れ替えできません'):t('原文と訳文の言語を入れ替え'));
byId('stylePick').onclick=()=>{
    if(isPlain()){
        openMenu(byId('stylePick'),[
            {label:t('標準'),note:t('全文を省略せずに訳します'),selected:locals.plainStyle==='full',run:()=>setPref('plainStyle','full')},
            {label:t('簡潔'),note:t('意味を保って短く訳します'),selected:locals.plainStyle==='brief',run:()=>setPref('plainStyle','brief')}
        ],{role:'listbox',className:'styles'});
        return;
    }
    const own=new Set(writingStyles.custom);
    const row=item=>({label:own.has(item)?item.name:t(item.name),note:own.has(item)?item.description:styleNote(item),selected:item.id===prefs.writingStyle,run:()=>setPref('writingStyle',item.id)});
    openMenu(byId('stylePick'),[...writingStyles.presets.map(row),row(writingStyles.brief),
        ...(writingStyles.custom.length?['rule',...writingStyles.custom.map(row)]:[]),
        'rule',{label:t('文体を管理'),icon:'text-aa',run:()=>openSettings('styles')}],{role:'listbox',className:'styles'});
};
const quoteTexts={refine:['どう直しましょうか？','調整をやめる','例: もっと短く、社外向けに'],ask:['この訳について、何を知りたいですか？','質問をやめる','例: なぜこの単語を選んだのですか？']};
function setQuote(next){
    quote=next;
    syncComposer();
    if(next){
        say(byId('quoteAsk'),t(next.title||quoteTexts[next.kind][0]));
        byId('quoteText').textContent=clip(next.run?.translation||next.text,120);
        say(byId('quoteCancel'),t(quoteTexts[next.kind][1]));
        source.focus();
    }
}
byId('quoteCancel').onclick=()=>{setQuote(null);source.focus();};
const placeholders={
    translate:'翻訳する文章を入力',chat:'英語や言い回しについて相談',
    correction:'添削する英文を入力',explain:'意味や使い方を知りたいフレーズを入力',quiz:'練習したい話題（空のままでも出題します）'};
function syncComposer(){
    if(!chat)return;
    const mode=chat.mode;
    byId('quote').hidden=!quote;
    byId('langBar').hidden=mode!=='translate' || Boolean(quote);
    byId('learnBar').hidden=mode!=='learn' || Boolean(quote);
    byId('levelPick').hidden=locals.learnKind!=='quiz';
    byId('levelPick').replaceChildren(h('span',{textContent:levelNames[locals.level]}),icon('caret-down'));
    syncSnippet(mode==='translate' && !quote && !attachment);
    const holder=t(quote?quoteTexts[quote.kind][2]:mode==='learn'?placeholders[locals.learnKind]:mode==='translate' && chat.fit?'Excelの範囲か、短く訳す文を貼り付け':placeholders[mode]);
    say(source,holder,'placeholder');
    say(source,holder,'aria-label');
    byId('attachment').hidden=!attachment;
    byId('starters').hidden=Boolean(source.value || attachment || quote);
    source.hidden=Boolean(attachment);
    byId('gridBar').hidden=attachment?.kind!=='xlsx';
    byId('attach').disabled=busy;
    say(byId('modeSettings'),settingNames[mode],'title');
    say(byId('modeSettings'),settingNames[mode],'aria-label');
    if(attachment){
        drawIcon(byId('attachIcon'),fileIcons[attachment.kind]);
        byId('attachName').textContent=attachment.name;
        say(byId('attachNote'),attachment.note||'');
        byId('attachView').hidden=!attachment.open;
    }
    const quiz=mode==='learn' && locals.learnKind==='quiz' && !quote;
    byId('send').disabled=attachment?Boolean(attachment.pending):!source.value.trim() && !quiz;
    say(byId('send').firstElementChild,attachment?t('翻訳する'):quiz && !source.value.trim()?t('出題する'):'');
    syncLanguages();
}
source.addEventListener('input',()=>{
    const {kind,about}=byId('status').dataset;
    if(kind!=='bad' || about==='file')report('');
    keepRange();
    syncComposer();
});
const levelNames={beginner:t('初級'),intermediate:t('中級'),advanced:t('上級')};
const learnKinds={correction:t('添削'),explain:t('解説'),quiz:t('特訓')};
byId('learnKind').dataset.setting='learnKind';
byId('learnKind').append(...Object.entries(learnKinds).map(([value,label])=>h('button',{type:'button','data-value':value,textContent:label})));
byId('levelPick').onclick=()=>openMenu(byId('levelPick'),Object.entries(levelNames).map(([value,label])=>({
    label,selected:locals.level===value,run:()=>setPref('level',value)})),{role:'listbox'});

const modeButtons=[...document.querySelectorAll('#modes button')];
const modeThumb=byId('modeThumb');
function syncModes(){
    for(const item of modeButtons){
        const chosen=item.dataset.mode===chat.mode;
        item.setAttribute('aria-checked',String(chosen));
        item.tabIndex=chosen?0:-1;
        drawIcon(item.querySelector('svg'),modeIcons[item.dataset.mode],chosen);
    }
    moveThumb();
}
function moveThumb(){
    const now=modeButtons.find(item=>item.dataset.mode===chat?.mode);
    if(now?.offsetWidth)place(modeThumb,{width:now.offsetWidth+'px',transform:'translateX('+now.offsetLeft+'px)'});
}
// 文字の幅は、言語・書体・画面の幅で変わる。
const modeSizes=new ResizeObserver(moveThumb);
for(const item of modeButtons)modeSizes.observe(item);
let fadeTimer;
function setMode(mode){
    if(chat.mode!==mode){
        cancelPaste();
        setQuote(null);
        if(mode!=='translate')setAttachment(null);
        report('');
    }
    chat.mode=mode;
    if(root.dataset.mode!==mode){
        root.dataset.fade='mode';
        root.dataset.mode=mode;
        clearTimeout(fadeTimer);
        fadeTimer=setTimeout(()=>{delete root.dataset.fade;},300);
    }
    headlineAt=Object.keys(modeNames).indexOf(mode);
    drawHeadline();
    say(byId('newLabel'),newNames[mode]);
    say(byId('new'),t('{0} (Ctrl+N)',newNames[mode]),'title');
    syncModes();
    syncComposer();
    renderStarters();
}
for(const item of modeButtons)item.onclick=()=>{setMode(item.dataset.mode);if(!mobile.matches)source.focus();};
function fillSource(text){
    source.value=text;
    source.focus();
    source.setSelectionRange(text.length,text.length);
    syncComposer();
}
const starters={
    translate:()=>[
        ['クリップボードから貼り付け','clipboard-text',pasteClipboard],
        ['Excel・PDF・文書を選択','file-text',()=>byId('file').click()],
        ['Excel範囲を短め設定で貼り付け','scissors',()=>startSnippet()]
    ],
    chat:()=>[
        ['ニュアンスの違いを聞く','chat-circle-dots',()=>fillSource(t('次の2つの表現は、どうニュアンスが違いますか？')+'\n')],
        ['状況に合う表現を相談','lightbulb',()=>fillSource(t('次の状況に合う英語の表現を教えてください。')+'\n')],
        ['受け取った文への返信を考える','arrow-bend-up-left',()=>fillSource(t('次の文への返信を考えてください。')+'\n')]
    ],
    learn:()=>[
        ['書いた英文を添削してもらう','highlighter',()=>learnStart('correction')],
        ['フレーズの成り立ち・語源を聞く','book-bookmark',()=>learnStart('explain')],
        ['和文英訳を1問出してもらう','exam',()=>{learnStart('quiz');submit();}]
    ]
};
function learnStart(kind){
    setPref('learnKind',kind);
    source.focus();
}
function renderStarters(){
    byId('starters').replaceChildren(...starters[chat.mode]().map(([label,name,run])=>h('button',{type:'button',onclick:()=>{if(!busy)run();}},icon(name),h('span',{textContent:t(label)}))));
}
// 同じ読み取り結果から文章と書式を取得する。許可直後に改めて readText を要求しない。
async function readClipboard(){
    if(!navigator.clipboard.read)return {text:await navigator.clipboard.readText(),html:''};
    let items;
    try{items=await navigator.clipboard.read({unsanitized:['text/html']});}
    catch(error){
        if(!['TypeError','NotSupportedError'].includes(error.name))throw error;
        items=await navigator.clipboard.read();
    }
    for(const item of items){
        if(item.types.includes('text/plain')){
            const text=await (await item.getType('text/plain')).text();
            let html='';
            if(item.types.includes('text/html')){
                try{html=await (await item.getType('text/html')).text();}catch{/* 書式が取れなくても文章は貼り付ける。 */}
            }
            return {text,html};
        }
        const type=item.types.find(name=>name.startsWith('image/'));
        if(type)return {image:new File([await item.getType(type)],t('貼り付けた画像')+'.png',{type}),text:'',html:''};
    }
    return {text:'',html:''};
}
// 許可の応答そのものには期限を設けない。失敗時だけ Edge のフォーカス復帰を待つ。
async function retryClipboard(error){
    if(error.name!=='NotAllowedError')return false;
    if(!document.hasFocus())await new Promise(resolve=>{
        const done=()=>{clearTimeout(timer);window.removeEventListener('focus',done);resolve();};
        const timer=setTimeout(done,1500);
        window.addEventListener('focus',done);
    });
    if(!document.hasFocus())return false;
    try{return (await navigator.permissions.query({name:'clipboard-read'})).state==='granted';}
    catch{return false;}
}
let pasteTicket=0;
function cancelPaste(){pasteTicket++;}
source.addEventListener('input',cancelPaste);
window.addEventListener('newchat',cancelPaste);
window.addEventListener('viewchange',cancelPaste);
async function pasteClipboard(short=false){
    const ticket=++pasteTicket,owner=chat;
    const current=()=>ticket===pasteTicket && chat===owner && chat.mode==='translate' && (!short || chat.fit==='on') &&
        !busy && !source.value && !attachment && !quote;
    report('');
    try{
        let clip;
        try{clip=await readClipboard();}
        catch(error){
            if(!current() || !await retryClipboard(error) || !current())throw error;
            clip=await readClipboard();
        }
        if(!current())return;
        const {image,text,html}=clip;
        if(image && !short){attachFile(image);return;}
        if(!text.trim()){
            report('クリップボードに文章がありません。文章やセルをコピーしてから、もう一度押してください。','warn');
            source.focus();
            return;
        }
        noteRange(text,html,true);
        fillSource(text);
    }catch{
        if(!current())return;
        report('クリップボードを読み取れませんでした。入力欄で Ctrl+V を押して貼り付けてください。','warn');
        source.focus();
    }
}
function seg(key,choices,label){
    return h('div',{className:'seg','data-setting':key,role:'radiogroup','aria-label':t(label)},choices.map(([value,name])=>h('button',{type:'button','data-value':value,textContent:t(name)})));
}
function panelLine(label,note,control,wrap='div'){
    return h(wrap,{className:'line'},h('div',{},h('span',{textContent:t(label)}),note && h('small',{textContent:t(note)})),control);
}
const switchFor=key=>h('input',{type:'checkbox',role:'switch','data-setting':key});
const unitChoices=[['oku','億 (1,200 oku)'],['bn','十億 (120bn)']];
const levels=[['concise','簡潔'],['standard','標準'],['detailed','詳しく']];
byId('modeSettings').onclick=()=>{
    const mode=chat.mode,panel=h('div',{className:'panel',role:'dialog','aria-label':settingNames[mode]},h('h3',{textContent:settingNames[mode]}));
    const units=()=>panelLine('金額の単位','1,200億円の英語での書き方',seg('unitMode',unitChoices,'金額の単位'));
    if(mode==='translate')panel.append(
        panelLine('訳し方','',seg('manner',[['natural','自然'],['literal','直訳']],'訳し方')),
        panelLine('訳注','',seg('notesLevel',[['off','オフ'],...levels],'訳注')),
        panelLine('自動で戻し訳','翻訳のたびに意味のずれを確かめます',switchFor('autoBackCheck'),'label'),
        panelLine('用語集を使う','登録した訳語にそろえます',switchFor('useGlossary'),'label'),
        units());
    else if(mode==='chat')panel.append(panelLine('回答の詳しさ','',seg('detailLevel',levels,'回答の詳しさ')),units());
    else panel.append(
        panelLine('学習の種類','',seg('learnKind',Object.entries(learnKinds),'学習の種類')),
        panelLine('特訓のレベル','',seg('level',Object.entries(levelNames),'特訓のレベル')),
        panelLine('解説の詳しさ','',seg('detailLevel',levels,'解説の詳しさ')));
    syncControls(panel);
    if(openPop(byId('modeSettings'),panel))panel.querySelector('[aria-checked=true],input').focus();
};
function submit(){
    if(busy || modalOpen())return;
    if(attachment){
        const item=attachment;
        if(item.pending)return;
        if(item.kind==='pdf' || item.kind==='image')return handlers[item.kind].send(item);
        setAttachment(null);
        return runFile(item);
    }
    const text=source.value.trim()?source.value:'',mode=chat.mode,quiz=mode==='learn' && locals.learnKind==='quiz' && !quote;
    if(!text && !quiz){source.focus();return;}
    const limit=quote?2000:quiz?300:{translate:100000,chat:8000,learn:3000}[mode];
    if(text.length>limit){report(t('文章が長すぎます。{0} 文字以内に分けてください（今は {1} 文字です）。',limit.toLocaleString(),text.length.toLocaleString()),'warn');return;}
    const from=quote,snippet=!from && mode==='translate' && chat.fit && snippetRequest(text);
    source.value='';
    if(snippet)leaveSnippet();
    setQuote(null);
    if(from?.send)return from.send(text);
    if(from)return from.kind==='refine'?runRefine(from.run,text):runAsk(from.run,text);
    if(snippet)return runSnippet(snippet);
    if(mode==='translate')return runTranslate(text);
    return mode==='chat'?runChat(text):runLearn(text);
}
byId('composer').onsubmit=event=>{event.preventDefault();void submit();};
source.addEventListener('keydown',event=>{
    if(event.key!=='Enter' || event.isComposing || event.keyCode===229 || event.altKey)return;
    if(event.ctrlKey || (prefs.sendKey==='enter' && !event.shiftKey)){
        event.preventDefault();
        void submit();
    }
});
byId('snapshot').onclick=()=>handlers.capture?.();

/* ---- 接続 */
let bridgeState='';
const bridgeNames={preparing:'Copilot を準備中',ready:'Copilot に接続済み',signin_required:'サインインが必要です',unavailable:'Copilot に未接続'};
function applyBridge({state}){
    const changed=state!==bridgeState;
    bridgeState=state;
    byId('bridge').dataset.state=state;
    const name=t(bridgeNames[state]||bridgeNames.unavailable);
    say(byId('bridge'),name,'title');
    say(byId('bridgeLabel'),name);
    const details={
        preparing:'Copilot を準備しています',
        ready:'サインイン済みです。すぐに翻訳できます。',
        signin_required:'サインインが必要です。ボタンからサインインしてください。',
        unavailable:'Copilot を準備できませんでした。送信するともう一度接続します。'
    };
    if(!signing)for(const status of document.querySelectorAll('.sign-status'))notifyAt(status,details[state],state==='signin_required'?'warn':'info');
    // 初回の案内では、つながったあとのサインインのボタンを「接続済み」に替える。
    for(const node of document.querySelectorAll('[data-signed]')){
        const focused=node===document.activeElement;
        node.hidden=(node.dataset.signed==='yes')!==(state==='ready');
        if(node.hidden && focused)byId('obNext').focus();
    }
    if(changed && state==='signin_required' && !busy && !modalOpen() && !byId('status').textContent)showFailure(new Error('signin_required'));
    if(changed && state==='ready' && byId('status').querySelector('button'))report('');
}
async function refreshBridge(){
    try{
        const data=await api('bridge');
        if(!signing && data.state!==bridgeState)applyBridge(data);
    }catch{}
}
async function watchBridge(){
    const until=performance.now()+90000;
    while(!leaving && performance.now()<until){
        await refreshBridge();
        if(bridgeState && bridgeState!=='preparing')return;
        await new Promise(resolve=>setTimeout(resolve,1000));
    }
}
let signing=false;
async function signin(){
    if(busy || signing)return;
    signing=true;
    startWork('サインインを待っています');
    byId('cancel').hidden=true;
    const show=(message,kind)=>{
        for(const status of document.querySelectorAll('.sign-status'))notifyAt(status,message,kind);
        if(!modalOpen())report(message,kind);
    };
    show('開いた画面でサインインしてください。','info');
    try{
        await api('signin',{});
        show('サインインしました。','info');
        signing=false;
        applyBridge({state:'ready'});
    }catch(error){
        show(failureGuide.get(error.message)||'サインインできません。接続を確認して再試行してください。','bad');
    }finally{signing=false;endWork();}
}
byId('signin').onclick=()=>signin();
byId('bridge').onclick=()=>{
    drawer(false);
    if(bridgeState==='signin_required')void signin();
    else openSettings('link');
};

/* ---- 更新 */
const update=byId('update'),apply=byId('apply'),check=byId('check');
const updateMessages=new Map([
    ['update_disabled',failureGuide.get('update_disabled')],
    ['update_network','更新先に接続できません。ネットワーク接続を確認して再試行してください。'],
    ['update_downgrade','配布版が現在の版より古いため更新できません。現在の版をお使いください。'],
    ['update_invalid_manifest','配布情報に誤りがあります。配布元に確認してください。'],
    ['update_url_rejected','更新先のアドレスを確認できません。配布元に連絡してください。'],
    ['update_busy','別の更新処理が進行中です。終了後に再試行してください。'],
    ['UPDATE_BLOCKED_JOB','翻訳中は更新できません。翻訳が終わってから適用してください。'],
    ['update_package_mismatch','配布ファイルが検証に合格しませんでした。配布元に確認してください。'],
    ['update_version_changed','確認後に配布版が変わりました。もう一度更新を確認してください。'],
    ['update_collision','同じ版のフォルダが既にあります。保存先を確認してください。'],
    ['confirmation_required','更新する版が確認されていません。更新を確認してから適用してください。'],
    ['update_failed','更新処理に失敗しました。保存先の権限と空き容量を確認してください。']
]);
function showUpdateFailure(error){
    say(update,t(updateMessages.get(error.message)||updateMessages.get('update_failed')));
}
function setUpdateAvailable(available){
    dropAsk(apply.closest('.set-row'));
    byId('updateBadge').hidden=apply.hidden=!available;
    const name=available?t('設定（更新あり）'):t('設定');
    say(byId('settingsOpen'),name,'aria-label');
    say(byId('settingsOpen'),t('{0} (Ctrl+,)',name),'title');
}
async function checkVersion(){
    if(check.disabled)return;
    check.disabled=true;
    setUpdateAvailable(false);
    say(update,t('確認中'));
    try{
        const data=await api('update/check',{});
        candidate=data.version;
        setUpdateAvailable(data.status==='available');
        say(update,apply.hidden?t('最新の版です。'):t('バージョン {0} を利用できます。',candidate));
    }catch(error){showUpdateFailure(error);}
    finally{check.disabled=false;}
}
check.onclick=checkVersion;
apply.onclick=async()=>{
    if(busy || apply.disabled || apply.hidden)return;
    if(!await askInline(t('バージョン {0} を次回の起動から使いますか？',candidate),'次回起動で更新',{host:apply.closest('.set-row')}) || busy || apply.disabled)return;
    check.disabled=apply.disabled=true;
    try{
        const response=await api('update/apply',{version:candidate,confirm:true});
        if(response.status!=='pending')throw new Error();
        setUpdateAvailable(false);
        say(update,t('準備できました。閉じてもう一度起動してください。'));
    }catch(error){showUpdateFailure(error);}
    finally{check.disabled=apply.disabled=false;}
};

/* ---- キー操作 */
const shortcuts={
    '1':()=>switchTo('translate'),'2':()=>switchTo('chat'),'3':()=>switchTo('learn'),
    '4':()=>byId('snapshot').click(),'b':()=>toggle.click(),'n':newChat,'k':()=>openSearch(),',':()=>openSettings()
};
function switchTo(mode){
    if(view!=='chat')showView('chat');
    setMode(mode);
    source.focus();
}
document.addEventListener('keydown',event=>{
    if(modalOpen() || leaving)return;
    if(document.body.classList.contains('open')){
        if(event.key==='Escape' && !pop){event.preventDefault();drawer(false);}
        if(!event.ctrlKey)return;
    }
    if(event.key==='Escape' && quote && !pop){event.preventDefault();setQuote(null);return;}
    if(!event.ctrlKey || event.altKey || event.shiftKey)return;
    const run=shortcuts[event.key.toLowerCase()];
    if(!run)return;
    event.preventDefault();
    run();
});

/* ---- 起動と終了 */
// 保存していない訳があるときは、画面を閉じる前に確かめる。
const guards=new Set();
window.addEventListener('beforeunload',event=>{
    if([...guards].some(unsaved=>unsaved())){
        event.preventDefault();
        event.returnValue=true;
    }
});
window.addEventListener('pagehide',()=>{
    leaving=true;
    if(dialog.open)byId('askCancel').click();
    inlineAsk?.finish(false,false);
    stopSpeech();
    for(const item of chats)for(const turn of item.turns)turn.release?.();
    chats=[];
    chat.excel=null;
    source.value='';
    stream.replaceChildren();
    byId('history').replaceChildren();
    byId('sessionName').textContent='';
});
async function loadStyles(){
    writingStyles=await api('styles');
    syncLanguages();
}
// カスタムテーマが読めなくても、標準の配色で起動を続ける。
async function loadThemes(){
    try{useThemes((await api('themes')).themes);}
    catch{}
}
async function start(){
    document.body.inert=true;
    chat=createChat('translate');
    showChat(chat);
    try{
        const [info,settings]=await Promise.all([api('ready'),api('settings'),loadStyles(),loadThemes()]);
        byId('version').textContent='v'+info.version;
        hotkeyReady=info.hotkey===true;
        prefs={...prefs,...settings,motion:'off'};
        applyPrefs();
        drawer(false);
        syncModes();
        // 初期配色を描画に反映してから、以後の切り替えに動きを許可する。
        void document.body.offsetWidth;
        prefs.motion=settings.motion;
        applyPrefs();
        drawHeadline();
        check.disabled=apply.disabled=info.updateEnabled!==true;
        if(check.disabled)showUpdateFailure(new Error('update_disabled'));
        else void checkVersion();
        if(info.settingsNotice==='settings_recovery_failed')report('設定を復旧できないため既定値で起動しました。設定ファイルの権限を確認してください。','warn');
        if(info.settingsNotice==='settings_recovered')report('不正な設定を隔離しました。設定画面で内容を確認してください。','warn');
        void watchBridge();
        if(settings.onboarding==='pending')openOnboarding();
    }catch{report('アプリに接続できません。ウィンドウを閉じて再起動してください。','bad');}
    finally{
        booted=true;
        renderHistory();
        document.body.inert=false;
        if(!modalOpen())source.focus();
    }
    void document.fonts.ready.then(syncModes);
}
document.addEventListener('DOMContentLoaded',start);
