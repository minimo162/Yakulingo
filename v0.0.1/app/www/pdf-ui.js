import {openDocument,extractPage,renderPage,imageData,exportText} from './pdf-document.js';

const picker=byId('pdfFile'), drop=byId('pdfDrop'), thumbs=byId('pdfThumbs');
const canvas=byId('pdfCanvas'), preview=byId('pdfPreview'), printView=byId('pdfPrintView');
const translate=byId('pdfTranslate'), cancel=byId('pdfCancel'), pageInput=byId('pdfPage');
const editor=byId('pdfDrawer'), edit=byId('pdfEdit'), shade=byId('pdfShade');
let task, pages=[], current=0, compare=true, zoom=0, rendering, activeJob, editing;
const limit=64*1024*1024;

function node(tag,text){
    const element=document.createElement(tag);
    element.textContent=text;
    return element;
}
function pdfBusy(value){
    setBusy(value);
    picker.disabled=pdfUnits.disabled=value;
    translate.disabled=value||!pages.some(p=>p.mode!=='blank');
    byId('pdfWorkspace').inert=value;
}
async function resetDocument(){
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
    if(previous)await previous.destroy();
}
window.addEventListener('pagehide',resetDocument);

function stateLabel(p){
    if(p.mode==='blank')return '空白';
    if(!p.result)return p.mode==='image'?'画像':'テキスト';
    if(!p.result.length||p.result.some(part=>part.issues.length))return '要確認';
    return p.mode==='image'?'翻訳済・画像':'翻訳済';
}
function updateThumb(p){
    const button=thumbs.children[p.page-1];
    button.lastElementChild.textContent=stateLabel(p);
    button.setAttribute('aria-current',p.page===current?'page':'false');
}
async function addPage(doc,n){
    const page=await doc.getPage(n);
    const data=await extractPage(page);
    const thumb=node('button','');
    const miniature=document.createElement('canvas');
    await renderPage(page,miniature,108).promise;
    thumb.append(miniature,node('span',n),node('small',stateLabel(data)));
    thumb.onclick=()=>go(n);
    pages.push({...data,original:page});
    thumbs.append(thumb);
}
async function load(file){
    if(busy||editing||!file)return;
    pdfBusy(true);
    report('PDF を読み込んでいます…');
    try{
        await resetDocument();
        if(file.size>45*1024*1024){report('ファイルサイズが上限を超えています。45 MB 以下に分割してください。','bad');return}
        task=openDocument(new Uint8Array(await file.arrayBuffer()));
        const doc=await task.promise;
        if(!doc.numPages)throw Error('zero');
        for(let n=1;n<=doc.numPages;n++){
            report('読み込み中　'+n+' / '+doc.numPages);
            await addPage(doc,n);
        }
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
        await resetDocument();
        if(error.name==='PasswordException')report('暗号化された PDF です。パスワード保護を解除してから選び直してください。','bad');
        else if(error.message==='zero')report('ページがありません。1 ページ以上の PDF を選んでください。','bad');
        else report('PDF を読み込めません。破損していない PDF を選び直してください。','bad');
    }finally{pdfBusy(false)}
}
picker.onchange=()=>{const file=picker.files[0];picker.value='';load(file)};
drop.ondragover=event=>{event.preventDefault();drop.classList.add('over')};
drop.ondragleave=()=>drop.classList.remove('over');
drop.ondrop=event=>{event.preventDefault();drop.classList.remove('over');load(event.dataTransfer.files[0])};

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

function fillParagraph(button,part,image){
    button.replaceChildren();
    if(compare){
        const original=node('span',part.source);
        original.className='pdf-source';
        button.append(original);
    }
    button.append(node('span',part.translation));
    if(image)button.append(node('small','画像から抽出'));
    if(part.issues.length)button.append(node('small',part.issues.includes('order')?'要確認・読み順':'要確認・数値または訳抜け'));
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
        const button=document.createElement('button');
        button.dataset.id=part.id;
        fillParagraph(button,part,page.mode==='image');
        button.onclick=()=>openEditor(button,part);
        preview.append(button);
    }
}
function outputPages(){
    return pages.map(p=>({page:p.page,paragraphs:p.mode==='blank'?[]:p.result}));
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
byId('pdfPrint').onclick=()=>{preparePrint();window.print()};
function download(ext){
    const link=document.createElement('a');
    const text=exportText(outputPages(),compare,ext==='md');
    link.href=URL.createObjectURL(new Blob(['\uFEFF',text],{type:'text/plain;charset=utf-8'}));
    link.download=byId('pdfName').textContent.replace(/\.pdf$/i,'')+'_翻訳.'+ext;
    link.click();
    setTimeout(()=>URL.revokeObjectURL(link.href),0);
}
byId('pdfMarkdown').onclick=()=>download('md');
byId('pdfText').onclick=()=>download('txt');

function openEditor(button,part){
    if(busy||editing)return;
    editing={button,part};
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
shade.onclick=byId('pdfClose').onclick=byId('pdfDiscard').onclick=closeEditor;
document.addEventListener('keydown',event=>{
    if(!editing)return;
    event.stopImmediatePropagation();
    if(event.key==='Escape'){event.preventDefault();closeEditor()}
    if(event.key==='Tab'){
        const list=editor.querySelectorAll('button:enabled,textarea:enabled');
        const first=list[0],last=list[list.length-1];
        if(event.shiftKey&&document.activeElement===first){event.preventDefault();last.focus()}
        else if(!event.shiftKey&&document.activeElement===last){event.preventDefault();first.focus()}
    }
},true);
byId('pdfConfirm').onclick=()=>{
    if(busy||!editing)return;
    if(!edit.value.trim()){byId('pdfEditStatus').textContent='訳文が空です。入力してから確定してください。';return}
    const {part,button}=editing;
    part.translation=edit.value;
    part.issues=[];
    const p=pages[current-1];
    fillParagraph(button,part,p.mode==='image');
    updateThumb(p);
    preparePrint();
    reportAudit();
    closeEditor();
};
function settingsForPdf(){
    return {...translationOptions(),style:byId('style').value};
}
byId('pdfRetranslate').onclick=async()=>{
    if(busy||!editing)return;
    const message=byId('pdfEditStatus');
    setBusy(true);
    editor.querySelectorAll('button').forEach(button=>button.disabled=true);
    edit.readOnly=true;
    message.textContent='再翻訳しています…';
    try{
        const answer=await api('translate/text',{...settingsForPdf(),text:editing.part.source,back_check:false});
        edit.value=answer.displayText;
        message.textContent='';
    }catch{
        message.textContent='再翻訳できませんでした。接続を確認してやり直してください。';
    }finally{
        setBusy(false);
        editor.querySelectorAll('button').forEach(button=>button.disabled=false);
        edit.readOnly=false;
        edit.focus();
    }
};

async function buildRequest(){
    const body={...settingsForPdf(),name:byId('pdfName').textContent,pages:[]};
    let size=0;
    for(const p of pages){
        if(p.mode==='blank')continue;
        const item={page:p.page,mode:p.mode};
        if(p.mode==='image'){
            report('画像を準備中　'+p.page+' / '+pages.length);
            item.image=await imageData(p.original);
            size+=item.image.length;
            if(size>limit)throw Error('large');
        }else item.paragraphs=p.paragraphs;
        body.pages.push(item);
    }
    if(new TextEncoder().encode(JSON.stringify(body)).length>limit)throw Error('large');
    return body;
}
function applyResult(answer){
    const sent=pages.filter(p=>p.mode!=='blank');
    if(answer.pages.length!==sent.length||answer.audit.inputParagraphs!==answer.audit.outputParagraphs)throw Error('missing');
    for(const [i,p] of sent.entries()){
        const r=answer.pages[i];
        if(r.page!==p.page||r.mode!==p.mode||!Array.isArray(r.paragraphs))throw Error('missing');
        if(p.mode==='text'&&(p.paragraphs.length!==r.paragraphs.length||p.paragraphs.some((part,j)=>part.id!==r.paragraphs[j].id)))throw Error('missing');
    }
    sent.forEach((page,i)=>page.result=answer.pages[i].paragraphs);
    pages.forEach(updateThumb);
    showPage();
    preparePrint();
    reportAudit();
}
function reportAudit(){
    const warnings=pages.filter(p=>stateLabel(p)==='要確認');
    if(warnings.length)report(warnings.map(p=>p.page).join('、')+' ページに未読の文字または不一致があります。原文と訳文を確認してください。','warn');
    else report('翻訳が完了しました。段落を選んで訳文を編集できます。');
}
cancel.onclick=async()=>{
    if(!activeJob||cancel.disabled)return;
    cancel.disabled=true;
    try{await api('jobs/'+activeJob+'/cancel',{})}
    catch(error){cancel.disabled=false;showFailure(error)}
};
translate.onclick=async()=>{
    if(busy||editing||translate.disabled)return;
    pdfBusy(true);
    report('翻訳を準備しています…');
    try{
        activeJob=(await api('jobs/pdf',await buildRequest())).id;
        cancel.hidden=cancel.disabled=false;
        report('翻訳しています…');
        for(;;){
            await new Promise(resolve=>setTimeout(resolve,250));
            const answer=await api('jobs/'+activeJob);
            if(answer.status==='succeeded'){applyResult(answer);break}
            if(answer.status!=='running')throw Error(answer.status);
            if(answer.pdf){
                const {page,done,total}=answer.pdf;
                report('ページ '+page+' / '+pages.length+' ・ 段落 '+done+' / '+total);
            }
        }
    }catch(error){
        if(error.message==='large')report('送信サイズが 64 MB を超えています。PDF を分割してください。','warn');
        else if(error.message==='missing')report('翻訳結果に不足があります。もう一度翻訳してください。','warn');
        else showFailure(error);
    }finally{activeJob=null;cancel.hidden=true;pdfBusy(false)}
};
