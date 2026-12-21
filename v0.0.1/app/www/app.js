'use strict';
const byId = id => document.getElementById(id);
const token = document.querySelector('meta[name=session]').content;
document.querySelector('meta[name=session]').remove();
history.replaceState(null, '', '/');
const root = document.documentElement;
const buttons = [...document.querySelectorAll('nav button')];
const sections = [...document.querySelectorAll('section:not(#onboarding)')];
const system = matchMedia('(prefers-color-scheme: dark)');
const mobile = matchMedia('(max-width: 767px)');
let view = 0, busy = false, candidate;
const source = byId('source'), result = byId('result'), direction = byId('direction');
const theme = byId('theme'), preset = byId('preset'), motion = byId('motion');
const dialog=byId('ask');
function ask(message,ok){
    if(dialog.open)return Promise.resolve(false);
    const previous=document.activeElement;
    byId('askMessage').textContent=message;
    byId('askOK').textContent=ok;
    return new Promise(resolve=>{
        const finish=accepted=>{
            dialog.close();
            dialog.onclick=dialog.oncancel=byId('askOK').onclick=byId('askCancel').onclick=null;
            byId('askMessage').textContent='';
            previous.focus();
            resolve(accepted);
        };
        dialog.oncancel=event=>{event.preventDefault();finish(false);};
        dialog.onclick=event=>{
            if(event.target!==dialog)return;
            const box=dialog.getBoundingClientRect();
            if(event.clientX<box.left || event.clientX>box.right || event.clientY<box.top || event.clientY>box.bottom)finish(false);
        };
        byId('askCancel').onclick=()=>finish(false);
        byId('askOK').onclick=()=>finish(true);
        dialog.showModal();
    });
}
function notifyAt(status,message,kind){
    status.setAttribute('role',kind==='bad'?'alert':'status');
    status.dataset.kind=kind;
    status.textContent=message;
}
function report(message,kind='info'){
    notifyAt(byId('status'),message,kind);
}
const copiedLabels=new Map();
function copyFeedback(button){
    let entry=copiedLabels.get(button);
    if(entry)clearTimeout(entry.timer);
    else{
        entry={nodes:[...button.childNodes]};
        copiedLabels.set(button,entry);
        button.textContent='コピーしました';
    }
    entry.timer=setTimeout(()=>{
        button.replaceChildren(...entry.nodes);
        copiedLabels.delete(button);
    },1600);
}
async function api(path, body, method = body ? 'POST' : 'GET') {
    const response = await fetch('/api/' + path, {
        method, cache: 'no-store',
        headers: {'X-Yaku-Session':token, 'Content-Type':'application/json'},
        body: JSON.stringify(body)
    });
    const data = await response.json();
    if(!response.ok || data.code){
        const error=new Error(data.code);
        if(data.partial)error.partial=data.partial;
        throw error;
    }
    return data;
}
function syncTheme() {
    root.dataset.theme = theme.value === 'system' ? (system.matches ? 'dark' : 'light') : theme.value;
    root.dataset.preset = preset.querySelector(':checked').value;
    root.dataset.motion = motion.checked ? 'on' : 'off';
}
let pendingSettings=Promise.resolve();
function saveSettings(changes){
    const status=byId('unitMode' in changes || 'ocrConfirm' in changes?'translationStatus':'displayStatus');
    pendingSettings=pendingSettings.then(()=>api('settings',changes)).then(()=>{
        notifyAt(status,'','info');
        return true;
    }).catch(()=>{
        const message='設定を保存できません。保存先の権限を確認してください。';
        notifyAt(status,message,'bad');
        if(view!==4)report(message,'bad');
        return false;
    });
    return pendingSettings;
}
system.addEventListener('change', syncTheme);
for (const input of [theme,preset,motion]) input.onchange = () => {
    syncTheme();
    saveSettings({theme:theme.value,preset:root.dataset.preset,motion:root.dataset.motion});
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
    byId('style').hidden = direction.value === 'en_to_ja';
    byId('options').hidden = view > 3;
}
direction.onchange=()=>{options();refreshNotices();};
const intro=byId('onboarding');
let onboardingPending=false;
async function finishOnboarding(){
    if(onboardingPending && await saveSettings({onboarding:'done'})){
        onboardingPending=false;
        intro.hidden=true;
    }
}
byId('dismissIntro').onclick=finishOnboarding;
byId('firstSignin').onclick=()=>{
    if(busy || dialog.open)return;
    if(bridgeState==='signin_required')return byId('signin').click();
    navigate(4);
    byId('signin').focus();
};
function navigate(index) {
    if(busy || dialog.open)return;
    view=index;
    intro.hidden=index!==0 || !onboardingPending;
    byId('new').hidden=index===4;
    byId('textSend').hidden=byId('textNotice').hidden=index!==0;
    const status=byId('status');
    if(index===1)sections[1].append(status);
    else if(index===2)byId('pdfNotice').after(status);
    else if(index===3)byId('ocrTools').after(status);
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
const unitMode=byId('unitMode'),units=byId('units'),styleChoice=byId('style');
const ocrConfirm=byId('ocrConfirm');
const fileInput=byId('file'),download=byId('download'),convert=byId('convert');
const filePrompt=byId('fileName').textContent;
let textRun,fileRun,fileSaved=false,leaving=false;
let glossaryRev=0,backBusy=false,backWait='',backStarted=0;
function reviewCurrent(){
    return Boolean(textRun) && source.value===textRun.text && textRun.glossary===glossaryRev &&
        !conditionNotice(textRun,translationOptions());
}
function reviewState(){
    if(!textRun || (!textRun.reviewId && !textRun.back))return null;
    if(backBusy)return 'checking';
    if(!reviewCurrent())return 'idle';
    if(textRun.back)return textRun.back.issues.length?'diff':'ok';
    return textRun.backFailed?'failed':'idle';
}
const reviewLabels={idle:'戻し訳：未実施',checking:'戻し訳：確認中…',diff:'戻し訳：差異あり',ok:'戻し訳：確認済み',failed:'戻し訳：失敗'};
const issueLabels={numbers:'数値',negation:'否定',condition:'条件',comparison:'比較',exclusion:'除外'};
function syncReview(){
    const state=reviewState(),toggle=byId('backCheck'),badge=byId('backState'),panel=byId('review'),note=byId('backStatus');
    const shown=view===0 && state!==null;
    toggle.hidden=badge.hidden=!shown;
    const done=state==='diff' || state==='ok';
    const open=shown && (state==='checking' || state==='failed' || (done && textRun.open));
    panel.hidden=!open;
    if(!shown){
        byId('backText').textContent='';
        note.replaceChildren();
        toggle.setAttribute('aria-expanded','false');
        return;
    }
    badge.dataset.state=state;
    badge.textContent=reviewLabels[state];
    toggle.textContent=state==='checking'?'確認中…':done?(open?'戻し訳を閉じる':'戻し訳を表示'):state==='failed'?'戻し訳を再試行':'戻し訳で確認';
    toggle.setAttribute('aria-expanded',String(open));
    toggle.setAttribute('aria-disabled',String(state==='checking'));
    toggle.disabled=(busy && !backBusy) || (!done && state!=='checking' && !reviewCurrent());
    toggle.classList.toggle('attention',(state==='idle' || state==='failed') && reviewCurrent() && textRun.logic.length>0);
    byId('backText').textContent=done?textRun.back.text:'';
    if(state==='checking')notifyAt(note,backWait+'（'+Math.floor((performance.now()-backStarted)/1000)+' 秒）','info');
    else if(state==='diff')notifyAt(note,'原文と戻し訳で'+textRun.back.issues.map(code=>issueLabels[code]).join('・')+'が一致しません。原文と照合してください。','warn');
    else if(state==='ok')notifyAt(note,'原文と戻し訳で、数値・否定・条件・比較・除外は一致しました。','info');
    else if(state==='failed')showFailure(textRun.backFailed,note);
    else notifyAt(note,'','info');
}
const modes=[
    {dirty:()=>Boolean(result.value),reset:()=>{source.value='';clearResult();source.focus();}},
    {dirty:()=>Boolean(download.href)&&!fileSaved,reset:()=>{
        clearFile();
        fileInput.value='';
        byId('fileName').textContent=filePrompt;
    }}
];
function translationOptions(){
    return {direction:direction.value,style:styleChoice.value,unitMode:unitMode.value};
}
function conditionNotice(run,current){
    if(!run || (run.direction===current.direction && run.unitMode===current.unitMode &&
        (run.direction!=='ja_to_en' || run.style===current.style)))return '';
    const labels=[run.direction==='ja_to_en'?'日本語 → 英語':'英語 → 日本語'];
    if(run.direction==='ja_to_en')labels.push(run.style==='full'?'全文訳':'簡潔訳');
    labels.push(run.unitMode==='oku'?'億円（oku）':'十億円（bn）');
    return '現在の条件と異なります。翻訳時の条件は '+labels.join('・')+' です。';
}
function refreshNotices(){
    const current=translationOptions();
    const messages=[conditionNotice(textRun,current)];
    if(textRun){
        const state=reviewState();
        if(state==='diff')messages.push('戻し訳に違いがあります。数値や否定条件を原文と照合してください。');
        else if(state && state!=='ok' && reviewCurrent() && textRun.logic.length){
            messages.push('原文の'+textRun.logic.map(code=>issueLabels[code]).join('・')+'にあたる表現が訳文に見当たりません。戻し訳で確認してください。');
        }
        if(source.value!==textRun.text)messages.push('原文が変更されました（未反映）。');
        if(textRun.glossary!==glossaryRev)messages.push('用語集が変更されました（未反映）。');
    }
    byId('textNotice').textContent=messages.filter(Boolean).join('\n');
    byId('fileNotice').textContent=conditionNotice(fileRun,current);
    byId('pdfPanel').dispatchEvent(new Event('conditions'));
    syncReview();
}
function updateSource(){
    byId('count').textContent=source.value.length+' 文字';
    refreshNotices();
}
function clearResult(){
    textRun=null;
    result.value='';
    byId('copy').disabled=true;
    syncReview();
    updateSource();
    report('');
}
source.oninput=updateSource;
function clearFile(){
    if(download.href)URL.revokeObjectURL(download.href);
    download.removeAttribute('href');
    download.hidden=true;
    convert.classList.add('primary');
    fileRun=null;
    fileSaved=false;
    byId('fileNotice').textContent='';
}
download.onclick=()=>{fileSaved=true;};
fileInput.onchange=()=>{
    clearFile();
    byId('fileName').textContent=fileInput.files.length?fileInput.files[0].name:filePrompt;
    report('');
};
function enableDrop(zone,onDrop){
    zone.ondragover=event=>{
        event.preventDefault();
        if(!busy)zone.classList.add('over');
    };
    zone.ondragleave=()=>zone.classList.remove('over');
    zone.ondrop=event=>{
        event.preventDefault();
        zone.classList.remove('over');
        if(!busy && !dialog.open && event.dataTransfer.files.length)onDrop(event.dataTransfer.files);
    };
}
enableDrop(byId('fileDrop'),files=>{
    fileInput.files=files;
    fileInput.dispatchEvent(new Event('change'));
});
async function resetTranslation(){
    if(busy || view===4 || dialog.open)return;
    const mode=modes[view];
    if(mode.dirty() && !await ask(buttons[view].querySelector('span').textContent+'の内容を破棄しますか？','破棄する'))return;
    report('');
    mode.reset();
}
byId('new').onclick=resetTranslation;
window.addEventListener('pagehide',()=>{
    leaving=true;
    if(dialog.open)byId('askCancel').click();
    source.value='';
    clearResult();
    modes[1].reset();
});
document.addEventListener('keydown',event=>{
    if(dialog.open)return;
    const key=event.key.toLowerCase();
    if(document.body.classList.contains('open')){
        if(key==='escape'){event.preventDefault();drawer(false);}
        return;
    }
    if(!event.ctrlKey || event.altKey || event.shiftKey) return;
    const pages=['1','2','3','4',','];
    if(pages.includes(key)) navigate(pages.indexOf(key));
    else if(key==='enter' && document.activeElement===source && !event.isComposing)byId('translate').click();
    else if(key==='b') toggle.click();
    else if(key==='n') resetTranslation();
    else return;
    event.preventDefault();
});
function setBusy(value){
    busy=value;
    for(const input of [...buttons,source,direction,unitMode,byId('style'),byId('file'),byId('new'),byId('translate'),byId('convert'),byId('firstSignin'),byId('dismissIntro')]) input.disabled=value;
    syncReview();
}
const failureGuide=new Map([
    ['review_expired','戻し訳の対象が見つかりません。翻訳し直してから確認してください。'],
    ['security_check','セキュリティ確認が必要です。Copilot の画面で確認を済ませて再試行してください。'],
    ['service_busy','Copilot が混雑しています。少し待ってから再試行してください。'],
    ['limit_reached','Copilot の利用上限に達しました。利用枠が回復してから再試行してください。'],
    ['model_limit','モデルの上限に達しました。時間をおいて再試行してください。'],
    ['timeout','翻訳が時間内に終わりませんでした。入力を小さく分けて再試行してください。'],
    ['stall_timeout','応答の途中で進行が止まりました。接続を確認してから再試行してください。'],
    ['cdp_disconnected','Edge との接続が切れました。アプリを開き直してください。'],
    ['model_unavailable','指定したモデルを利用できません。業務版 Copilot の利用状態を確認してください。'],
    ['upload_failed','添付ファイルを送信できませんでした。サイズを小さくして再試行してください。'],
    ['truncated','応答が途中で途切れました。範囲を小さくして再試行してください。'],
    ['translation_audit','訳文の数値や書式を確認できませんでした。原文を短く分けて再試行してください。'],
    ['invalid_item_ids','原文と訳文の対応が崩れました。対象を分割して再試行してください。'],
    ['pass2_issues','訳文の内容確認で問題が見つかりました。原文を確認して再試行してください。'],
    ['signin_required','サインインが必要です。業務版 M365 Copilot にサインインしてください。'],
    ['cancelled','翻訳をキャンセルしました。再開するにはもう一度翻訳してください。'],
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
    ['shorten_logic','短縮すると意味が変わる可能性があります。全文訳を選んでください。'],
    ['shorten_audit','短縮した訳文の数値や書式が一致しません。全文訳で再試行してください。'],
    ['numeric_mask_leak','数値を保護できず送信を中止しました。原文の数値表記を確認してください。']
]);
function showFailure(error,status=byId('status')){
    const code=error.message;
    const signin=code==='signin_required' || code==='security_check';
    notifyAt(status,failureGuide.get(code) || '翻訳できませんでした。接続と入力内容を確認して再試行してください。',
        signin || ['model_limit','limit_reached','service_busy','cancelled'].includes(code)?'warn':'bad');
    if(signin){
        const action=document.createElement('button');
        action.textContent='サインイン';
        action.onclick=()=>byId('signin').click();
        status.append(action);
    }
}
async function runJob(kind,body,cancel,onTick){
    cancel.hidden=false;
    cancel.disabled=true;
    try{
        const {id}=await api('jobs/'+kind,body);
        const route='jobs/'+id;
        cancel.onclick=async()=>{
            cancel.disabled=true;
            try{await api(route+'/cancel',{});}
            catch(error){
                if(!cancel.hidden){cancel.disabled=false;showFailure(error);}
            }
        };
        cancel.disabled=false;
        for(;;){
            const answer=await api(route);
            if(answer.status==='succeeded')return answer;
            if(answer.status!=='running')throw new Error(answer.status);
            onTick?.(answer);
            await new Promise(resolve=>setTimeout(resolve,300));
        }
    }finally{
        cancel.onclick=null;
        cancel.hidden=true;
    }
}
function processing(button,active){
    button.classList.toggle('processing',active);
    const label=button.querySelector('span');
    label.textContent=active?'翻訳中…':'翻訳する';
    setBusy(active);
}
function waitLabel({step,progress}){
    if(!step)return 'Copilot に接続しています…';
    if(['warming','queued','preparing'].includes(progress?.stage))return '新しいチャットを準備しています…';
    if(step==='shorten')return '訳文を短くしています…';
    if(step==='back_check')return '戻し訳で確認しています…';
    return '翻訳しています…';
}
byId('translate').onclick=async()=>{
    if(busy || dialog.open)return;
    if(!source.value.trim()){report('原文が空です。翻訳する文章を入力してください。','warn');source.focus();return;}
    const body={...translationOptions(),text:source.value,back_check:false,review:true},glossary=glossaryRev;
    processing(byId('translate'),true);
    report('');
    const wait=byId('resultWait'),copy=byId('copy'),previousDisabled=copy.disabled;
    const started=performance.now();
    let label=waitLabel({});
    const render=()=>{
        const seconds=Math.floor((performance.now()-started)/1000);
        wait.textContent=label+'（'+seconds+' 秒）';
    };
    copy.disabled=true;
    result.classList.add('waiting');
    wait.hidden=false;
    render();
    const timer=setInterval(render,1000);
    try{
        const data=await runJob('text',body,byId('textCancel'),answer=>{
            label=waitLabel(answer);
            render();
        });
        if(leaving)return;
        textRun={text:body.text,direction:body.direction,style:body.style,unitMode:body.unitMode,glossary,
            reviewId:data.reviewId||null,logic:data.logicCheck.issues,back:null,backFailed:null,open:false};
        result.value=data.displayText;
        copy.disabled=false;
        updateSource();
    }catch(error){
        copy.disabled=previousDisabled;
        showFailure(error);
    }finally{
        clearInterval(timer);
        wait.hidden=true;
        result.classList.remove('waiting');
        processing(byId('translate'),false);
        void refreshBridge();
    }
};
byId('backCheck').onclick=async()=>{
    if(dialog.open || !textRun)return;
    const state=reviewState();
    if(state==='diff' || state==='ok'){textRun.open=!textRun.open;syncReview();return;}
    if(busy || state==='checking' || !reviewCurrent())return;
    const run=textRun;
    run.backFailed=null;
    backBusy=true;backWait=waitLabel({});backStarted=performance.now();
    setBusy(true);
    report('');
    syncReview();
    const timer=setInterval(syncReview,1000);
    try{
        const data=await runJob('backcheck',{id:run.reviewId},byId('backCancel'),answer=>{backWait=waitLabel(answer);syncReview();});
        if(leaving)return;
        run.back=data.backCheck;
        run.open=true;
    }catch(error){
        if(error.message==='cancelled')report('戻し訳の確認をキャンセルしました。','warn');
        else run.backFailed=error;
    }finally{
        clearInterval(timer);
        backBusy=false;
        setBusy(false);
        refreshNotices();
        void refreshBridge();
    }
};
byId('copy').onclick=async()=>{
    try{await navigator.clipboard.writeText(result.value);copyFeedback(byId('copy'));}
    catch{result.select();report('コピーが許可されていません。Ctrl+C でコピーしてください。','warn');}
};
convert.onclick=async()=>{
    if(busy || dialog.open)return;
    const file=fileInput.files[0];
    if(!file){report('ファイルが未選択です。Excel または CSV を選んでください。','warn');return;}
    if(file.size>47*1024*1024){report('ファイルが大きすぎます。47 MB 以下に分割してください。','warn');return;}
    const options=translationOptions();
    processing(convert,true);
    const start=performance.now();
    const progress=()=>report('翻訳中…　'+Math.floor((performance.now()-start)/1000)+' 秒経過');
    progress();
    const timer=setInterval(progress,1000);
    try{
        const bytes=new Uint8Array(await file.arrayBuffer());
        let binary='';
        for(let i=0;i<bytes.length;i+=32768)binary+=String.fromCharCode(...bytes.subarray(i,i+32768));
        const state=await runJob('file',{...options,name:file.name,data:btoa(binary)},byId('cancel'));
        if(leaving)return;
        const output=new Blob([Uint8Array.from(atob(state.data),ch=>ch.charCodeAt(0))]);
        clearFile();
        fileRun=options;
        download.href=URL.createObjectURL(output);
        download.download=file.name.replace(/(\.[^.]+)$/,'_翻訳$1');
        download.hidden=false;
        convert.classList.remove('primary');
        refreshNotices();
        report('翻訳が完了しました。ファイルを保存してください。');
    }catch(error){showFailure(error);}
    finally{clearInterval(timer);processing(convert,false);}
};
let bridgeState;
function applyBridge({state}){
    const changed=state!==bridgeState;
    bridgeState=state;
    const required=state==='signin_required';
    const labels={
        preparing:'Copilot を準備しています…',
        ready:'サインイン済みです。すぐに翻訳できます。',
        signin_required:'サインインが必要です。下のボタンからサインインしてください。',
        unavailable:'Copilot を準備できませんでした。翻訳するともう一度接続します。'
    };
    if(!byId('signin').disabled)notifyAt(byId('signStatus'),labels[state],required?'warn':'info');
    byId('firstSignin').textContent=required?'サインインする':'サインインを確認';
    if(changed && required && !busy && !dialog.open && view===0 && intro.hidden && !byId('status').textContent){
        showFailure(new Error('signin_required'));
    }
}
async function refreshBridge(){
    try{
        const data=await api('bridge');
        if(!byId('signin').disabled && data.state!==bridgeState)applyBridge(data);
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
byId('signin').onclick=async()=>{
    if(busy) return;
    setBusy(true);
    byId('signin').disabled=true;
    const show=(message,kind)=>{
        notifyAt(byId('signStatus'),message,kind);
        if(view!==4)report(message,kind);
    };
    show('開いた画面でサインインしてください。','info');
    try{
        await api('signin',{});
        show('サインインしました。','info');
        await finishOnboarding();
        byId('signin').disabled=false;
        applyBridge({state:'ready'});
    }catch(error){
        if(failureGuide.has(error.message))showFailure(error,byId(view===4?'signStatus':'status'));
        else show('サインインできません。接続を確認して再試行してください。','bad');
    }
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
        if(!data.terms.length)byId('terms').textContent='まだ登録されていません。よく使う用語と訳語を追加できます。';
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
                button.onclick=async()=>{
                    if(action==='編集') editTerm(item);
                    else if(await ask(item.Source+' を削除しますか？','削除する')) loadTerms(item,'DELETE');
                };
                row.append(button);
            }
            byId('terms').append(row);
        }
        if(body){editTerm(null);glossaryRev++;refreshNotices();}
        notifyAt(byId('termStatus'),'','info');
    }catch(error){
        let message='用語集を更新できません。保存先の権限を確認してください。';
        if(!body || error.message==='invalid_glossary'){
            byId('terms').replaceChildren();
            message='用語集を読み込めません。ファイルの形式と権限を確認してください。';
        }else if(error.message==='invalid_term')message='入力に誤りがあります。空白や改行を除いて用語と訳語を入力してください。';
        else if(error.message==='term_conflict')message=method==='POST'?'すでに登録されています。一覧から編集してください。':'用語が見つかりません。設定を開き直してください。';
        notifyAt(byId('termStatus'),message,'bad');
    }
}
byId('termForm').onsubmit=event=>{
    event.preventDefault();
    loadTerms({source:term.value,target:target.value},term.readOnly?'PUT':'POST');
};
unitMode.replaceChildren(...Array.from(units.options,item=>item.cloneNode(true)));
function syncCaptureLabel(){
    byId('ocrSelect').querySelector('span').textContent=ocrConfirm.checked?'画面範囲を選択':'範囲を選択して送信';
    byId('ocrHint').hidden=ocrConfirm.checked && !byId('ocrWorkspace').hidden;
    byId('ocrHint').textContent=ocrConfirm.checked?
        '翻訳したい部分をドラッグします。Esc キーまたは右クリックでキャンセルできます。':
        '選択すると、画像内の数値も含めてすぐに業務版 M365 Copilot に送信します。';
    byId('ocrReselect').textContent=ocrConfirm.checked?'範囲を選び直す':'範囲を選択して送信';
}
ocrConfirm.onchange=()=>{
    syncCaptureLabel();
    saveSettings({ocrConfirm:ocrConfirm.checked?'on':'off'});
};
function setUnitMode(value){
    unitMode.value=units.value=value;
    refreshNotices();
}
for(const select of [unitMode,units])select.onchange=()=>{
    setUnitMode(select.value);
    saveSettings({unitMode:select.value});
};
styleChoice.onchange=refreshNotices;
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
    update.textContent=updateMessages.get(error.message) || updateMessages.get('update_failed');
}
function setUpdateAvailable(available){
    byId('updateBadge').hidden=apply.hidden=!available;
    const name=available?'設定と更新（更新あり）':'設定と更新';
    buttons[4].setAttribute('aria-label',name);
    buttons[4].title=name+' (Ctrl+,)';
}
async function checkVersion(){
    if(check.disabled) return;
    check.disabled=true;
    setUpdateAvailable(false);
    update.textContent='確認中…';
    try{
        const data=await api('update/check',{});
        candidate=data.version;
        setUpdateAvailable(data.status==='available');
        update.textContent=apply.hidden?'最新の版です。':'バージョン '+candidate+' を利用できます。';
    }catch(error){showUpdateFailure(error);}
    finally{check.disabled=false;}
}
check.onclick=checkVersion;
apply.onclick=async()=>{
    if(busy || apply.disabled || apply.hidden || !await ask('バージョン '+candidate+' を次回の起動から使いますか？','適用する'))return;
    check.disabled=apply.disabled=true;
    try{
        const response=await api('update/apply',{version:candidate,confirm:true});
        if(response.status!=='pending') throw new Error();
        setUpdateAvailable(false);
        update.textContent='準備できました。閉じてもう一度起動してください。';
    }catch(error){showUpdateFailure(error);}
    finally{check.disabled=apply.disabled=false;}
};
async function start(){
    document.body.inert=true;
    navigate(0);
    try{
        const [info,settings]=await Promise.all([api('ready'),api('settings')]);
        byId('version').textContent='v'+info.version;
        setUnitMode(settings.unitMode);
        ocrConfirm.checked=settings.ocrConfirm!=='off';
        theme.value=settings.theme;
        syncCaptureLabel();
        preset.querySelector('[value="'+settings.preset+'"]').checked=true;
        motion.checked=false;
        syncTheme();
        document.body.classList.toggle('compact',settings.sidebar==='compact');
        drawer(false);
        // 初期配色を描画に反映してから、以後の切り替えにアニメーションを許可する。
        void document.body.offsetWidth;
        motion.checked=settings.motion==='on';
        syncTheme();
        check.disabled=apply.disabled=info.updateEnabled!==true;
        if(check.disabled)showUpdateFailure(new Error('update_disabled'));
        else void checkVersion();
        onboardingPending=settings.onboarding==='pending';
        intro.hidden=!onboardingPending;
        if(info.settingsNotice==='settings_recovery_failed')report('設定を復旧できないため既定値で起動しました。設定ファイルの権限を確認してください。','warn');
        if(info.settingsNotice==='settings_recovered')report('不正な設定を隔離しました。設定画面で内容を確認してください。','warn');
        void watchBridge();
    }catch{report('アプリに接続できません。ウィンドウを閉じて再起動してください。', 'bad');}
    finally{document.body.inert=false;if(view===0)source.focus();}
}
start();
