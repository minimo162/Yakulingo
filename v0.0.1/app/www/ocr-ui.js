const select=byId('ocrSelect'),hint=byId('ocrHint');
const workspace=byId('ocrWorkspace'),image=byId('ocrImage'),consent=byId('ocrConsent');
const send=byId('ocrSend'),reselect=byId('ocrReselect'),cancel=byId('ocrCancel');
const output=byId('ocrResult'),text=byId('ocrText'),warning=byId('ocrWarning');
const original=byId('ocrSource'),translated=byId('ocrTranslation'),copy=byId('ocrCopy');
let current=null;

function release(){
    current=null;
    if(image.hasAttribute('src')){
        URL.revokeObjectURL(image.src);
        image.removeAttribute('src');
    }
    workspace.hidden=output.hidden=consent.hidden=true;
    text.textContent=warning.textContent='';
    select.hidden=hint.hidden=false;
}
modes[3]={dirty:()=>Boolean(current),reset:()=>{release();select.focus();}};
window.addEventListener('pagehide',release);

function showOcrFailure(error){
    const messages=new Map([
        ['selection_too_small','選択範囲が小さすぎます。縦横とも8ピクセル以上の範囲を選んでください。'],
        ['cancelled','処理をキャンセルしました。再開するには範囲を選んでください。'],
        ['capture_failed','画面を取得できませんでした。対象の画面を表示して範囲を選び直してください。'],
        ['capture_timeout','範囲選択の時間が切れました。もう一度範囲を選んでください。'],
        ['truncated','応答が途中で途切れました。範囲を小さくして再試行してください。'],
        ['invalid_ocr_output','原文と訳文を読み分けられませんでした。文字がはっきり見える範囲を選び直してください。'],
        ['timeout','翻訳が時間内に終わりませんでした。時間をおいて再試行してください。']
    ]);
    const code=error.message==='stall_timeout'?'timeout':error.message;
    if(!messages.has(code)){showFailure(error);return;}
    report(messages.get(code),['selection_too_small','cancelled'].includes(code)?'warn':'bad');
}

function displayTranslation(showSource){
    original.setAttribute('aria-pressed',String(showSource));
    translated.setAttribute('aria-pressed',String(!showSource));
    text.textContent=showSource?current.answer.source:current.answer.translation;
    text.scrollTop=0;
}
original.onclick=()=>displayTranslation(true);
translated.onclick=()=>displayTranslation(false);
copy.onclick=async()=>{
    const item=current;
    try{
        await navigator.clipboard.writeText(item.answer.translation);
        if(current===item && view===3)copyFeedback(copy);
    }catch{
        if(current!==item || view!==3)return;
        displayTranslation(false);
        const range=document.createRange();
        range.selectNodeContents(text);
        const selection=window.getSelection();
        selection.removeAllRanges();
        selection.addRange(range);
        report('コピーが許可されていません。Ctrl+C でコピーしてください。','warn');
    }
};

function lock(value){
    setBusy(value);
    select.disabled=reselect.disabled=send.disabled=value;
}

async function translate(){
    if(busy || !current || !current.image || view!==3)return;
    const item=current;
    lock(true);
    report('画像の文字を読み取って翻訳しています…');
    consent.hidden=send.hidden=reselect.hidden=true;
    cancel.hidden=false;
    cancel.disabled=true;
    try{
        const options=translationOptions();
        const request=api('jobs/ocr',{...options,image:item.image});
        item.image=null;
        item.id=(await request).id;
        cancel.disabled=false;
        cancel.focus();
        while(current===item){
            const answer=await api('jobs/'+item.id);
            if(current!==item)return;
            if(answer.status==='running'){
                await new Promise(resolve=>setTimeout(resolve,300));
                continue;
            }
            if(answer.status!=='succeeded')throw new Error(answer.status);
            item.answer=answer;
            output.hidden=reselect.hidden=false;
            cancel.hidden=true;
            warning.hidden=!answer.warnings.length;
            if(!warning.hidden){
                const labels=[];
                if(answer.warnings.includes('numbers'))labels.push('数値');
                if(answer.warnings.some(code=>code!=='numbers'))labels.push('否定・条件');
                warning.textContent=labels.join('と')+'を原文と照合してください。';
            }
            displayTranslation(false);
            translated.focus();
            report('');
            return;
        }
    }catch(error){
        if(current===item){
            release();
            showOcrFailure(error);
        }
    }finally{
        lock(false);
        if(!current && view===3)select.focus();
    }
}

async function capture(){
    if(busy || view!==3)return;
    lock(true);
    cancel.disabled=true;
    report('画面上で範囲を選択してください。');
    try{
        const data=await api('ocr/capture',{});
        if(leaving)return;
        const bytes=Uint8Array.from(atob(data.image),ch=>ch.charCodeAt(0));
        const url=URL.createObjectURL(new Blob([bytes],{type:'image/png'}));
        release();
        current={image:data.image};
        image.src=url;
        workspace.hidden=false;
        select.hidden=true;
        hint.hidden=ocrConfirm.checked;
        send.hidden=consent.hidden=!ocrConfirm.checked;
        cancel.hidden=reselect.hidden=false;
        report('');
    }catch(error){
        showOcrFailure(error);
        return;
    }finally{
        lock(false);
        cancel.disabled=false;
        if(!current && !leaving)select.focus();
    }
    if(ocrConfirm.checked)send.focus();
    else await translate();
}
select.onclick=reselect.onclick=capture;
send.onclick=translate;
cancel.onclick=async()=>{
    if(!current)return;
    if(!busy){
        release();
        report('');
        select.focus();
        return;
    }
    const item=current;
    if(!item.id || cancel.disabled)return;
    cancel.disabled=true;
    report('翻訳をキャンセルしています…');
    try{await api('jobs/'+item.id+'/cancel',{});}
    catch(error){
        if(current===item && !item.answer){
            cancel.disabled=false;
            showOcrFailure(error);
        }
    }
};
