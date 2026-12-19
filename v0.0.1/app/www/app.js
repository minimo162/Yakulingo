'use strict';
const byId = id => document.getElementById(id);
const token = document.querySelector('meta[name=session]').content;
document.querySelector('meta[name=session]').remove();
history.replaceState(null, '', '/');
const root = document.documentElement;
const buttons = [...document.querySelectorAll('nav button')];
const sections = [...document.querySelectorAll('section')];
const system = matchMedia('(prefers-color-scheme: dark)');
const mobile = matchMedia('(max-width: 767px)');
let view = 0, busy = false, jobId, candidate;
const source = byId('source'), result = byId('result'), direction = byId('direction');
const theme = byId('theme'), preset = byId('preset'), motion = byId('motion');
function report(message, kind = 'info') {
    const status = byId('status');
    status.dataset.kind = kind;
    status.textContent = message;
}
async function api(path, body, method = body ? 'POST' : 'GET') {
    const response = await fetch('/api/' + path, {
        method, cache: 'no-store',
        headers: {'X-Yaku-Session':token, 'Content-Type':'application/json'},
        body: JSON.stringify(body)
    });
    const data = await response.json();
    if (!response.ok || data.code) throw new Error(data.code);
    return data;
}
function syncTheme() {
    root.dataset.theme = theme.value === 'system' ? (system.matches ? 'dark' : 'light') : theme.value;
    root.dataset.preset = preset.value;
    root.dataset.motion = motion.checked ? 'on' : 'off';
}
let pendingSettings=Promise.resolve();
function saveSettings(changes){
    pendingSettings=pendingSettings.then(()=>api('settings',changes)).catch(()=>{
        report('設定を保存できません。保存先の権限を確認してください。', 'bad');
    });
}
system.addEventListener('change', syncTheme);
for (const input of [theme,preset,motion]) input.onchange = () => {
    syncTheme();
    saveSettings({theme:theme.value,preset:preset.value,motion:root.dataset.motion});
};
const toggle = byId('toggle');
function drawer(open) {
    const wasOpen = document.body.classList.contains('open');
    const shown = mobile.matches && open;
    document.body.classList.toggle('open',shown);
    document.querySelector('main').inert = shown || !byId('pdfDrawer').hidden;
    toggle.setAttribute('aria-expanded', mobile.matches ? shown : !document.body.classList.contains('compact'));
    if(shown) byId('close').focus();
    else if(wasOpen) toggle.focus();
}
toggle.onclick = () => {
    if(!mobile.matches) {
        const compact = document.body.classList.toggle('compact');
        saveSettings({sidebar:compact ? 'compact' : 'wide'});
    }
    drawer(true);
};
byId('close').onclick = byId('shade').onclick = () => drawer(false);
mobile.addEventListener('change',()=>drawer(false));
drawer(false);
function options() {
    byId('style').hidden = (view !== 0 && view !== 2 && view !== 3) || direction.value === 'en_to_ja';
    byId('backLabel').hidden = view !== 0;
    byId('options').hidden = view > 3;
}
direction.onchange = options;
function syncReview(){
    byId('review').hidden=view!==0 || !byId('backText').textContent;
}
function navigate(index) {
    if(busy) return;
    view = index;
    const status = byId('status');
    if(index === 0) source.parentElement.append(status);
    else if(index === 1) sections[1].append(status);
    else if(index === 2) byId('pdfNotice').after(status);
    else if(index === 3) byId('ocrTools').after(status);
    else byId('review').before(status);
    sections.forEach((section,i)=>{section.hidden=i!==index;});
    buttons.forEach((button,i)=>button.setAttribute('aria-current',i===index?'page':'false'));
    document.querySelector('h1').textContent=buttons[index].querySelector('span').textContent;
    syncReview();
    options();
    report('');
    drawer(false);
    if(index===4) loadTerms();
}
buttons.forEach((button,i)=>{button.onclick=()=>navigate(i);});
function clearResult() {
    result.value='';
    byId('copy').disabled=true;
    byId('backText').textContent='';
    syncReview();
    byId('count').textContent=source.value.length+' 文字';
    report('');
}
source.oninput=clearResult;
function clearFile(){
    const link=byId('download');
    if(link.href) URL.revokeObjectURL(link.href);
    link.removeAttribute('href');
    link.hidden=true;
}
byId('file').onchange=()=>{clearFile();report('');};
function resetTranslation() {
    if(busy) return;
    byId('ocrPanel').dispatchEvent(new Event('reset'));
    source.value='';
    clearResult();
    clearFile();
    byId('file').value='';
    navigate(0);
    source.focus();
}
byId('new').onclick=resetTranslation;
window.addEventListener('pagehide',()=>{source.value='';clearResult();clearFile();});
document.addEventListener('keydown',event=>{
    const key=event.key.toLowerCase();
    if(document.body.classList.contains('open')){
        if(key==='escape'){event.preventDefault();drawer(false);}
        return;
    }
    if(!event.ctrlKey || event.altKey || event.shiftKey) return;
    const pages=['1','2','3','4',','];
    if(pages.includes(key)) navigate(pages.indexOf(key));
    else if(key==='b') toggle.click();
    else if(key==='n') resetTranslation();
    else return;
    event.preventDefault();
});
function setBusy(value){
    busy=value;
    for(const input of [...buttons,source,direction,byId('back'),byId('style'),byId('file'),byId('new'),byId('translate'),byId('convert')]) input.disabled=value;
}
function showFailure(error){
    const errors=new Map([
        ['model_limit','モデルの上限に達しました。時間をおいて再試行してください。'],
        ['signin_required','サインインが必要です。設定から業務版 Copilot にサインインしてください。'],
        ['cancelled','翻訳を取り消しました。再開するにはもう一度翻訳してください。'],
        ['pass2_issues','訳文の監査で不一致がありました。原文を確認して再試行してください。']
    ]);
    report(errors.get(error.message) || '翻訳できませんでした。接続と入力内容を確認して再試行してください。',
        ['model_limit','signin_required','cancelled'].includes(error.message) ? 'warn' : 'bad');
}
function translationOptions(){return {direction:direction.value,unitMode:byId('units').value};}
byId('translate').onclick=async()=>{
    if(busy) return;
    if(!source.value.trim()){report('原文が空です。翻訳する文章を入力してください。', 'warn');source.focus();return;}
    clearResult();
    setBusy(true);
    report('翻訳しています…');
    try{
        const data=await api('translate/text',{...translationOptions(),text:source.value,style:byId('style').value,back_check:byId('back').checked});
        result.value=data.displayText;
        byId('copy').disabled=false;
        byId('backText').textContent=data.backCheck.text;
        syncReview();
        report(data.backCheck.issues.length ? '戻し訳に違いがあります。数値や否定条件を原文と照合してください。' : '', data.backCheck.issues.length ? 'warn' : 'info');
    }catch(error){showFailure(error);}finally{setBusy(false);}
};
byId('copy').onclick=async()=>{
    try{await navigator.clipboard.writeText(result.value);report('訳文をコピーしました。');}
    catch{result.select();report('コピーが許可されていません。Ctrl+C でコピーしてください。', 'warn');}
};
byId('cancel').onclick=async()=>{
    if(!jobId) return;
    try{await api('jobs/'+jobId+'/cancel',{});}catch(error){showFailure(error);}
};
byId('convert').onclick=async()=>{
    if(busy) return;
    const file=byId('file').files[0];
    if(!file){report('ファイルが未選択です。Excel または CSV を選んでください。', 'warn');return;}
    if(file.size>47*1024*1024){report('ファイルが大きすぎます。47 MB 以下に分割してください。', 'warn');return;}
    clearFile();
    setBusy(true);
    report('翻訳しています…');
    try{
        const bytes=new Uint8Array(await file.arrayBuffer());
        let binary='';
        for(let i=0;i<bytes.length;i+=32768) binary+=String.fromCharCode(...bytes.subarray(i,i+32768));
        jobId=(await api('jobs/file',{...translationOptions(),name:file.name,data:btoa(binary)})).id;
        byId('cancel').hidden=false;
        for(;;){
            await new Promise(resolve=>setTimeout(resolve,400));
            const state=await api('jobs/'+jobId);
            if(state.status==='running') continue;
            if(state.status!=='succeeded') throw new Error(state.status);
            const link=byId('download');
            link.href=URL.createObjectURL(new Blob([Uint8Array.from(atob(state.data),ch=>ch.charCodeAt(0))]));
            link.download=file.name.replace(/(\.[^.]+)$/,'_翻訳$1');
            link.hidden=false;
            report('翻訳が完了しました。ファイルを保存してください。');
            break;
        }
    }catch(error){showFailure(error);}finally{jobId=null;byId('cancel').hidden=true;setBusy(false);}
};

byId('signin').onclick=async()=>{
    if(busy) return;
    setBusy(true);
    byId('signin').disabled=true;
    report('開いた画面でサインインしてください。');
    try{await api('signin',{});report('サインインしました。');}
    catch{report('サインインできません。接続を確認して再試行してください。', 'bad');}
    finally{setBusy(false);byId('signin').disabled=false;}
};
const term=byId('term'),target=byId('target');
function editTerm(item){
    term.value=item ? item.Source : '';
    target.value=item ? item.Target : '';
    term.readOnly=Boolean(item);
    byId('save').textContent=item?'保存':'追加';
    byId('reset').hidden=!item;
    (item?target:term).focus();
}
byId('reset').onclick=()=>editTerm(null);
async function loadTerms(body,method){
    try{
        const data=await api('glossary',body,method);
        byId('terms').replaceChildren();
        for(const item of data.terms){
            const row=document.createElement('div');
            row.className='term';
            const label=document.createElement('span');
            label.textContent=item.Source+' → '+item.Target;
            row.append(label);
            for(const action of ['編集','削除']){
                const button=document.createElement('button');
                button.textContent=action;
                button.setAttribute('aria-label',item.Source+'を'+action);
                button.onclick=()=>{
                    if(action==='編集') editTerm(item);
                    else if(confirm(item.Source+' を削除しますか？')) loadTerms(item,'DELETE');
                };
                row.append(button);
            }
            byId('terms').append(row);
        }
        if(body) editTerm(null);
        report('');
    }catch{report('用語集を更新できません。重複と入力内容を確認してください。', 'bad');}
}
byId('termForm').onsubmit=event=>{
    event.preventDefault();
    loadTerms({source:term.value,target:target.value},term.readOnly?'PUT':'POST');
};
const pdfUnits=byId('pdfUnits'),ocrUnits=byId('ocrUnits');
const unitSelectors=[byId('units'),pdfUnits,ocrUnits];
for(const select of [pdfUnits,ocrUnits]){
    select.replaceChildren(...Array.from(byId('units').options,item=>item.cloneNode(true)));
}
const ocrConfirm=byId('ocrConfirm');
ocrConfirm.onchange=()=>saveSettings({ocrConfirm:ocrConfirm.checked?'on':'off'});
function setUnitMode(value){
    for(const select of unitSelectors)select.value=value;
}
for(const select of unitSelectors)select.onchange=()=>{
    setUnitMode(select.value);
    saveSettings({unitMode:select.value});
};
const update=byId('update'),apply=byId('apply'),check=byId('check');
const updateMessages=new Map([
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
    update.textContent=updateMessages.get(error.message) || updateMessages.get('update_failed');
}
async function checkVersion(){
    if(check.disabled) return;
    check.disabled=true;
    apply.hidden=true;
    update.textContent='確認中…';
    try{
        const data=await api('update/check',{});
        candidate=data.version;
        apply.hidden=data.status!=='available';
        update.textContent=apply.hidden?'最新の版です。':'バージョン '+candidate+' を利用できます。';
    }catch(error){showUpdateFailure(error);}
    finally{check.disabled=false;}
}
check.onclick=checkVersion;
apply.onclick=async()=>{
    if(busy || !confirm('バージョン '+candidate+' を次回の起動から使いますか？'))return;
    check.disabled=apply.disabled=true;
    try{
        const response=await api('update/apply',{version:candidate,confirm:true});
        if(response.status!=='pending') throw new Error();
        apply.hidden=true;
        update.textContent='準備できました。閉じてもう一度起動してください。';
    }catch(error){showUpdateFailure(error);}
    finally{check.disabled=apply.disabled=false;}
};
async function start(){
    document.body.inert=true;
    navigate(0);
    try{
        const info=await api('ready');
        byId('version').textContent='v'+info.version;
        const settings=await api('settings');
        setUnitMode(settings.unitMode);
        ocrConfirm.checked=settings.ocrConfirm!=='off';
        theme.value=settings.theme;
        preset.value=settings.preset;
        motion.checked=false;
        syncTheme();
        document.body.classList.toggle('compact',settings.sidebar==='compact');
        drawer(false);
        // 初期配色を描画に反映してから、以後の切り替えにアニメーションを許可する。
        void document.body.offsetWidth;
        motion.checked=settings.motion==='on';
        syncTheme();
        checkVersion();
    }catch{report('アプリに接続できません。ウィンドウを閉じて再起動してください。', 'bad');}
    finally{document.body.inert=false;}
}
start();
