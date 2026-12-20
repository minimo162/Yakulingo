import {openDocument,extractPage,renderPage,imageData,exportText} from './pdf-document.js';

const picker=byId('pdfFile'), drop=byId('pdfDrop'), thumbs=byId('pdfThumbs');
const canvas=byId('pdfCanvas'), preview=byId('pdfPreview'), printView=byId('pdfPrintView');
const translate=byId('pdfTranslate'), cancel=byId('pdfCancel'), pageInput=byId('pdfPage');
const editor=byId('pdfDrawer'), edit=byId('pdfEdit'), shade=byId('pdfShade');
let task, pages=[], current=0, compare=true, zoom=0, rendering, activeJob, editing, docOptions, preparation;
const warning=byId('pdfWarning');
modes[2]={dirty:()=>Boolean(docOptions),reset:resetDocument};
window.addEventListener('beforeunload',event=>{
    if(docOptions){
        event.preventDefault();
        event.returnValue=true;
    }
});
byId('pdfPanel').addEventListener('conditions',reportAudit);
const limit=64*1024*1024;

function node(tag,text){
    const element=document.createElement(tag);
    element.textContent=text;
    return element;
}
function pdfBusy(value){
    setBusy(value);
    picker.disabled=value;
    cancel.hidden=!value;
    cancel.disabled=false;
    translate.classList.toggle('processing',value);
    translate.disabled=value||!pages.some(p=>p.mode!=='blank');
    for(const control of document.querySelectorAll('#pdfExports button,#pdfModes button,.pdf-part button'))control.disabled=value;
}
function resetDocument(){
    if(preparation)preparation.abort();
    docOptions=null;
    warning.textContent='';
    translate.disabled=true;
    if(rendering)rendering.cancel();
    rendering=null;
    const previous=task;
    if(editing){
        editing=null;
        editor.hidden=shade.hidden=true;
        edit.value=byId('pdfSource').textContent='';
        document.querySelector('main').inert=byId('side').inert=false;
    }
    task=null;
    pages=[];
    current=0;
    compare=true;
    zoom=0;
    thumbs.replaceChildren();
    preview.replaceChildren();
    printView.replaceChildren();
    canvas.width=canvas.height=0;
    byId('pdfName').textContent='PDF をドロップ、または選択';
    byId('pdfNotice').textContent='';
    byId('pdfWorkspace').hidden=true;
    if(previous)previous.destroy().catch(()=>report('旧文書を解放できません。アプリを再起動してください。','bad'));
}
window.addEventListener('pagehide',resetDocument);

function stateLabel(p){
    if(p.mode==='blank')return '空白';
    if(!p.result && docOptions)return '未翻訳';
    if(!p.result)return p.mode==='image'?'画像':'テキスト';
    if(!p.result.length||p.result.some(part=>part.issues.length))return '要確認';
    if(p.result.some(part=>!part.translation.trim()))return '訳文なし';
    return p.mode==='image'?'翻訳済・画像':'翻訳済';
}
function updateThumb(p){
    const button=thumbs.children[p.page-1];
    button.lastElementChild.textContent=stateLabel(p);
    button.setAttribute('aria-current',p.page===current?'page':'false');
}
async function addPage(doc,n,staged){
    const page=await doc.getPage(n);
    const data=await extractPage(page);
    const thumb=node('button','');
    const miniature=document.createElement('canvas');
    await renderPage(page,miniature,108).promise;
    thumb.append(miniature,node('span',n),node('small',stateLabel(data)));
    thumb.onclick=()=>go(n);
    staged.pages.push({...data,original:page});
    staged.thumbs.append(thumb);
}
async function load(file){
    if(busy||editing||dialog.open||!file)return;
    if(file.size>45*1024*1024){report('ファイルサイズが上限を超えています。45 MB 以下に分割してください。','bad');return}
    if(docOptions && !await ask('現在の訳文と編集内容を破棄して別の PDF に差し替えますか？','差し替える'))return;
    pdfBusy(true);
    const staged={pages:[],thumbs:document.createDocumentFragment()};
    preparation=new AbortController();
    const signal=preparation.signal;
    report('PDF を読み込んでいます…');
    try{
        const bytes=await file.arrayBuffer();
        signal.throwIfAborted();
        staged.task=openDocument(new Uint8Array(bytes));
        const doc=await staged.task.promise;
        signal.throwIfAborted();
        if(!doc.numPages)throw Error('zero');
        for(let n=1;n<=doc.numPages;n++){
            report('読み込み中　'+n+' / '+doc.numPages);
            await addPage(doc,n,staged);
            signal.throwIfAborted();
        }
        preparation=null;
        resetDocument();
        task=staged.task;
        pages=staged.pages;
        thumbs.append(staged.thumbs);
        byId('pdfName').textContent=file.name;
        pageInput.max=doc.numPages;
        byId('pdfCount').textContent='/ '+doc.numPages;
        byId('pdfWorkspace').hidden=false;
        const images=pages.filter(p=>p.mode==='image').map(p=>p.page);
        if(images.length)byId('pdfNotice').textContent='翻訳時に '+images.join('、')+' ページを数値を含む画像として業務版 Copilot に送信します。';
        const empty=pages.every(p=>p.mode==='blank');
        report(empty?'翻訳できる内容がありません。文字や画像のある PDF を選んでください。':'',empty?'warn':'info');
        go(1);
    }catch(error){
        if(staged.task && staged.task!==task)await staged.task.destroy();
        if(signal.aborted)showFailure(Error('cancelled'));
        else if(error.name==='PasswordException')report('暗号化された PDF です。パスワード保護を解除してから選び直してください。','bad');
        else if(error.message==='zero')report('ページがありません。1 ページ以上の PDF を選んでください。','bad');
        else report('PDF を読み込めません。破損していない PDF を選び直してください。','bad');
    }finally{preparation=null;pdfBusy(false)}
}
picker.onchange=()=>{const file=picker.files[0];picker.value='';load(file)};
enableDrop(drop,files=>load(files[0]));

function resizePaper(){
    const size=pages[current-1].original.getViewport({scale:1});
    canvas.classList.toggle('fit',!zoom);
    canvas.style.width=zoom?Math.round(size.width*zoom)+'px':'';
}
function changeZoom(factor){
    const width=pages[current-1].original.getViewport({scale:1}).width;
    const displayed=canvas.getBoundingClientRect();
    zoom=Math.min(4,Math.max(.1,Math.min(displayed.width,displayed.height*canvas.width/canvas.height)/width*factor));
    resizePaper();
}
function go(n){
    if(!Number.isInteger(n)||n<1||n>pages.length){pageInput.value=current;return}
    current=n;
    pageInput.value=n;
    byId('pdfPrev').disabled=n===1;
    byId('pdfNext').disabled=n===pages.length;
    pages.forEach(updateThumb);
    const p=pages[n-1];
    if(rendering)rendering.cancel();
    rendering=renderPage(p.original,canvas,1800);
    rendering.promise.catch(error=>{
        if(error.name!=='RenderingCancelledException')report('ページを描画できません。PDF を選び直してください。','bad');
    });
    resizePaper();
    showPage();
}
byId('pdfNext').onclick=()=>go(current+1);
byId('pdfPrev').onclick=()=>go(current-1);
pageInput.onchange=()=>go(pageInput.valueAsNumber);
byId('pdfZoomIn').onclick=()=>changeZoom(1.25);
byId('pdfZoomOut').onclick=()=>changeZoom(.8);
byId('pdfFit').onclick=()=>{zoom=0;resizePaper()};
byId('pdfActual').onclick=()=>{zoom=1;resizePaper()};

function fillParagraph(block,part,image){
    block.replaceChildren();
    if(compare){
        const original=node('span',part.source);
        original.className='pdf-source';
        block.append(original);
    }
    block.append(node('span',part.translation));
    if(image)block.append(node('small','画像から抽出'));
    if(part.issues.length)block.append(node('small',part.issues.includes('order')?'要確認・読み順':'要確認・数値または訳抜け'));
    if(!part.translation.trim())block.append(node('small','訳文なし'));
    if(part.edited){
        const badge=node('small','編集済');
        badge.className='edited';
        block.append(badge);
    }
    const button=node('button','編集');
    button.setAttribute('aria-label','段落 '+part.id.split('-')[1]+' を編集');
    button.disabled=busy;
    button.onclick=()=>openEditor(button,part);
    block.append(button);
    return button;
}
function showPage(){
    const page=pages[current-1];
    const ready=pages.some(p=>p.result);
    byId('pdfModes').hidden=byId('pdfExports').hidden=!ready;
    byId('pdfPaper').hidden=byId('pdfZoom').hidden=!compare;
    byId('pdfCompare').setAttribute('aria-pressed',String(compare));
    byId('pdfResult').setAttribute('aria-pressed',String(!compare));
    preview.replaceChildren();
    if(page.mode==='blank'){preview.append(node('p','空白ページ'));return}
    if(!page.result){
        if(page.mode==='image')preview.append(node('p','画像から文字を読み取って翻訳します。'));
        else for(const part of page.paragraphs)preview.append(node('p',part.text));
        return;
    }
    if(!page.result.length)preview.append(node('p','文字を読み取れませんでした。元のページを確認してください。'));
    for(const part of page.result){
        const block=node('div','');
        block.dataset.id=part.id;
        block.className='pdf-part';
        fillParagraph(block,part,page.mode==='image');
        preview.append(block);
    }
}
function outputPages(){
    return pages.map(p=>({page:p.page,paragraphs:p.result || []}));
}
function preparePrint(){
    printView.replaceChildren();
    for(const p of outputPages()){
        const article=document.createElement('article');
        article.append(node('h2','ページ '+p.page));
        for(const part of p.paragraphs){
            const block=document.createElement('div');
            if(compare)block.append(node('p',part.source));
            block.append(node('p',part.translation));
            article.append(block);
        }
        printView.append(article);
    }
}
function switchMode(value){
    compare=value;
    showPage();
    preparePrint();
}
byId('pdfCompare').onclick=()=>switchMode(true);
byId('pdfResult').onclick=()=>switchMode(false);
function unresolvedPages(){
    return pages.filter(p=>['未翻訳','要確認','訳文なし'].includes(stateLabel(p))).map(p=>p.page);
}
async function output(action){
    if(busy || editing || !docOptions)return;
    const unresolved=unresolvedPages();
    if(unresolved.length && !await ask('要確認または未翻訳のページが '+unresolved.length+' 件あります（'+unresolved.join('、')+' ページ）。このまま続けますか？','続ける'))return;
    if(action==='print'){preparePrint();window.print();}
    else download(action);
}
byId('pdfPrint').onclick=()=>output('print');
function download(ext){
    const link=document.createElement('a');
    const text=exportText(outputPages(),compare,ext==='md');
    link.href=URL.createObjectURL(new Blob(['\uFEFF',text],{type:'text/plain;charset=utf-8'}));
    link.download=byId('pdfName').textContent.replace(/\.pdf$/i,'')+'_翻訳.'+ext;
    link.click();
    setTimeout(()=>URL.revokeObjectURL(link.href),0);
}
byId('pdfMarkdown').onclick=()=>output('md');
byId('pdfText').onclick=()=>output('txt');

function openEditor(button,part){
    if(busy||editing)return;
    editing={button,part};
    byId('pdfReviewed').hidden=!part.issues.length;
    byId('pdfSource').textContent=part.source;
    byId('pdfEditStatus').textContent='';
    edit.value=part.translation;
    document.querySelector('main').inert=byId('side').inert=true;
    editor.hidden=shade.hidden=false;
    edit.focus();
}
function closeEditor(){
    if(!editing||busy)return;
    const {button}=editing;
    editing=null;
    editor.hidden=shade.hidden=true;
    document.querySelector('main').inert=byId('side').inert=false;
    edit.value=byId('pdfSource').textContent='';
    button.focus();
}
shade.onclick=byId('pdfClose').onclick=byId('pdfDiscard').onclick=async()=>{
    if(!editing || busy)return;
    if(edit.value!==editing.part.translation && !await ask('段落の未確定の変更を破棄しますか？','破棄する'))return;
    closeEditor();
};
document.addEventListener('keydown',event=>{
    if(dialog.open)return;
    if(view===2 && event.ctrlKey && event.key.toLowerCase()==='p'){
        event.preventDefault();
        if(!editing && docOptions)output('print');
        return;
    }
    if(!editing)return;
    event.stopImmediatePropagation();
    if(event.ctrlKey && event.key==='Enter' && event.target===edit && !event.isComposing){
        event.preventDefault();
        byId('pdfConfirm').click();
    }
    if(event.key==='Escape'){event.preventDefault();byId('pdfDiscard').click()}
    if(event.key==='Tab'){
        const list=editor.querySelectorAll('button:enabled:not([hidden]),textarea:enabled');
        if(list.length===1){event.preventDefault();list[0].focus();return}
        const first=list[0],last=list[list.length-1];
        if(event.shiftKey&&document.activeElement===first){event.preventDefault();last.focus()}
        else if(!event.shiftKey&&document.activeElement===last){event.preventDefault();first.focus()}
    }
},true);
byId('pdfConfirm').onclick=()=>commitEdit(false);
byId('pdfReviewed').onclick=()=>commitEdit(true);
function commitEdit(reviewed){
    if(busy||!editing)return;
    if(!edit.value.trim() && (!reviewed || edit.value!==editing.part.translation)){byId('pdfEditStatus').textContent='訳文が空です。入力してから確定してください。';return}
    const {part,button}=editing;
    if(edit.value!==part.translation){
        part.translation=edit.value;
        part.edited=true;
    }else if(reviewed)part.reviewed=true;
    if(part.edited || part.reviewed)part.issues=[];
    const p=pages[current-1];
    editing.button=fillParagraph(button.parentElement,part,p.mode==='image');
    updateThumb(p);
    preparePrint();
    reportAudit();
    closeEditor();
}
byId('pdfRetranslate').onclick=async()=>{
    if(busy||!editing)return;
    if(edit.value!==editing.part.translation && !await ask('入力中の訳文を再翻訳で上書きしますか？','再翻訳する'))return;
    const message=byId('pdfEditStatus');
    setBusy(true);
    byId('pdfDiscard').hidden=true;
    editor.querySelectorAll('button').forEach(button=>button.disabled=true);
    edit.readOnly=true;
    message.textContent='再翻訳しています…';
    try{
        const answer=await runJob('text',{...docOptions,text:editing.part.source,back_check:false},byId('retryCancel'));
        if(!editing)return;
        edit.value=answer.displayText;
        message.textContent='';
    }catch(error){
        if(error.message==='cancelled')message.textContent='再翻訳をキャンセルしました。入力内容は残っています。';
        else showFailure(error,message);
    }finally{
        setBusy(false);
        byId('pdfDiscard').hidden=false;
        editor.querySelectorAll('button').forEach(button=>button.disabled=false);
        edit.readOnly=false;
        edit.focus();
    }
};

async function buildRequest(options,signal){
    const body={...options,name:byId('pdfName').textContent,pages:[]};
    let size=0;
    for(const p of pages){
        if(p.mode==='blank')continue;
        const item={page:p.page,mode:p.mode};
        if(p.mode==='image'){
            report('画像を準備中　'+p.page+' / '+pages.length);
            item.image=await imageData(p.original);
            signal.throwIfAborted();
            size+=item.image.length;
            if(size>limit)throw Error('large');
        }else item.paragraphs=p.paragraphs;
        body.pages.push(item);
    }
    if(new TextEncoder().encode(JSON.stringify(body)).length>limit)throw Error('large');
    return body;
}
function applyResult(results,options,partial){
    const sent=pages.filter(p=>p.mode!=='blank');
    if(!Array.isArray(results) || !results.length || results.length>sent.length ||
        (!partial && results.length!==sent.length))throw Error('missing');
    for(const [i,r] of results.entries()){
        const p=sent[i];
        if(r.page!==p.page||r.mode!==p.mode||!Array.isArray(r.paragraphs))throw Error('missing');
        if(p.mode==='text'&&(p.paragraphs.length!==r.paragraphs.length||p.paragraphs.some((part,j)=>part.id!==r.paragraphs[j].id)))throw Error('missing');
    }
    docOptions=options;
    results.forEach((r,i)=>sent[i].result=r.paragraphs);
    pages.forEach(updateThumb);
    showPage();
    preparePrint();
    reportAudit();
}
function reportAudit(){
    if(!docOptions)return;
    const unresolved=unresolvedPages();
    const notice=unresolved.length?unresolved.join('、')+' ページに未翻訳・未読の文字または不一致があります。原文と訳文を確認してください。':'';
    warning.textContent=[notice,conditionNotice(docOptions,translationOptions())].filter(Boolean).join('\n');
}
cancel.onclick=async()=>{
    if(cancel.disabled)return;
    cancel.disabled=true;
    if(preparation){preparation.abort();return;}
    try{await api('jobs/'+activeJob+'/cancel',{})}
    catch(error){cancel.disabled=false;showFailure(error)}
};
translate.onclick=async()=>{
    if(busy||editing||translate.disabled||dialog.open)return;
    if(docOptions && !await ask('もう一度翻訳すると、今の訳文と編集内容を上書きします。続けますか？','翻訳する'))return;
    const options=translationOptions();
    preparation=new AbortController();
    pdfBusy(true);
    report('翻訳を準備しています…');
    try{
        const body=await buildRequest(options,preparation.signal);
        preparation.signal.throwIfAborted();
        preparation=null;
        cancel.disabled=true;
        activeJob=(await api('jobs/pdf',body)).id;
        cancel.disabled=false;
        report('翻訳中…');
        for(;;){
            await new Promise(resolve=>setTimeout(resolve,250));
            const answer=await api('jobs/'+activeJob);
            if(leaving)return;
            if(answer.status==='succeeded'){
                if(answer.audit.inputParagraphs!==answer.audit.outputParagraphs)throw Error('missing');
                applyResult(answer.pages,options,false);
                report('翻訳が完了しました。');
                break;
            }
            if(answer.status!=='running')throw Error(answer.status);
            if(answer.pdf){
                const {page,done,total}=answer.pdf;
                report('翻訳中…　ページ '+page+' / '+pages.length+' ・ 段落 '+done+' / '+total);
            }
        }
    }catch(error){
        if(leaving)return;
        // A failed retry must never replace an edited document with a partial result.
        if(error.partial && !docOptions){
            try{applyResult(error.partial,options,true);}
            catch{report('途中結果を照合できません。もう一度翻訳してください。','bad');return;}
        }
        if(error.name==='AbortError'){showFailure(Error('cancelled'));return;}
        if(error.message==='large')report('送信サイズが 64 MB を超えています。PDF を分割してください。','warn');
        else if(error.message==='missing')report('翻訳結果に不足があります。もう一度翻訳してください。','warn');
        else showFailure(error);
    }finally{activeJob=null;preparation=null;pdfBusy(false)}
};
