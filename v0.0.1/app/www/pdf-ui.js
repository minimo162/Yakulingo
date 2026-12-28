import {openDocument,extractPage,renderPage,imageData,exportText} from './pdf-document.js';
import {reconstructTextContentDetailed} from './pdf-text-reconstruct.mjs';

const thumbs=byId('pdfThumbs'),canvas=byId('pdfCanvas'),typed=byId('pdfTyped'),hits=byId('pdfHits');
const preview=byId('pdfPreview'),printView=byId('pdfPrintView'),warning=byId('pdfWarning');
const pageInput=byId('pdfPage'),editor=byId('pdfDrawer'),edit=byId('pdfEdit'),shade=byId('pdfShade');
const paper=byId('pdfPaper'),targetPaper=byId('pdfTarget');
const limit=62*1024*1024;
const documents=new Set();
let doc,editing,rendering,drawing=0,exporting=false;
guards.add(()=>[...documents].some(item=>item.options && !item.saved));

/* ---- 読み込み。添付した時点で裏で読み、送信するまで外へは出さない */
handlers.pdf={attach,send};
async function attach(item){
    const control=new AbortController(),{signal}=control;
    const loaded={name:item.name,task:null,pages:[],thumbs:[],current:1,mode:'compare',zoom:0,options:null,saved:true,turn:null};
    item.pending=true;
    item.note=t('読み込んでいます');
    item.drop=()=>{control.abort();destroy(loaded);};
    syncComposer();
    try{
        const bytes=await item.file.arrayBuffer();
        signal.throwIfAborted();
        loaded.task=openDocument(new Uint8Array(bytes));
        const source=await loaded.task.promise;
        signal.throwIfAborted();
        if(!source.numPages)throw Error('zero');
        for(let n=1;n<=source.numPages;n++){
            item.note=t('{0} / {1} ページを読み込み中',n,source.numPages);
            syncComposer();
            const page=await source.getPage(n);
            const data=await readPage(page);
            const miniature=document.createElement('canvas');
            await renderPage(page,miniature,108).promise;
            signal.throwIfAborted();
            loaded.pages.push({...data,original:page});
            loaded.thumbs.push(makeThumb(n,miniature));
        }
        item.doc=loaded;
        item.pending=false;
        item.note=t('{0} ページ',source.numPages);
        item.open=()=>openViewer(loaded);
        const images=loaded.pages.filter(page=>page.mode==='image').map(page=>page.page);
        if(loaded.pages.every(page=>page.mode==='blank')){
            item.pending=true;
            report('翻訳できる内容がありません。文字や画像のある PDF を選んでください。','warn');
        }else if(images.length)report(t('{0} ページは、数値を含む画像のまま業務版 M365 Copilot に送信します。',new Listed('、',images)));
        syncComposer();
        byId('send').focus();
    }catch(error){
        if(signal.aborted)return;
        setAttachment(null);
        if(error.name==='PasswordException')reportFile('暗号化された PDF です。パスワード保護を解除してから選び直してください。');
        else if(error.message==='zero')reportFile('ページがありません。1 ページ以上の PDF を選んでください。');
        else reportFile('PDF を読み込めません。破損していない PDF を選び直してください。');
    }
}
// 段落の中の一行ずつの位置も覚えておく。表の行は、訳したあとで枠ごとに戻せるよう縦棒で区切って送る。
const linesPerPart=60;
async function readPage(page){
    const data=await extractPage(page);
    if(data.mode!=='text')return data;
    data.content=await page.getTextContent();
    const size=page.getViewport({scale:1});
    const blocks=reconstructTextContentDetailed(data.content,{pageWidth:size.width,pageHeight:size.height}).blocks.filter(block=>block.text.trim());
    const list=[];
    data.paragraphs.forEach((part,i)=>{
        const lines=blocks[i]?.lines;
        if(part.uncertain || !lines?.length || blocks[i].text!==part.text){list.push(part);return;}
        for(let at=0;at<lines.length;at+=linesPerPart){
            const some=lines.slice(at,at+linesPerPart);
            list.push({...part,lines:some,bbox:around(some.map(line=>line.bbox)),itemCount:some.reduce((sum,line)=>sum+line.sourceItemIds.length,0),
                text:some.map(line=>line.cells?.length>1?line.cells.map(cell=>cell.text).join(' | '):line.text).join('\n')});
        }
    });
    data.paragraphs=list.map((part,i)=>({...part,id:'p'+data.page+'-'+(i+1)}));
    return data;
}
function around(boxes){
    const minX=Math.min(...boxes.map(box=>box.x)),minY=Math.min(...boxes.map(box=>box.y));
    const maxX=Math.max(...boxes.map(box=>box.x+box.width)),maxY=Math.max(...boxes.map(box=>box.y+box.height));
    return {x:minX,y:minY,width:maxX-minX,height:maxY-minY,minX,minY,maxX,maxY};
}
function destroy(item){
    if(doc===item)closeViewer();
    documents.delete(item);
    item.pages=[];
    item.thumbs=[];
    item.options=null;
    const task=item.task;
    item.task=null;
    task?.destroy().catch(()=>{});
}
function closeViewer(){
    if(editing)finishEdit();
    rendering?.cancel();
    drawing++;
    doc=null;
    thumbs.replaceChildren();
    preview.replaceChildren();
    printView.replaceChildren();
    hits.replaceChildren();
    canvas.width=canvas.height=typed.width=typed.height=0;
    byId('pdfName').textContent=warning.textContent='';
    if(view==='pdf')showView('chat');
}
function makeThumb(n,miniature){
    const node=h('button',{type:'button',onclick:()=>go(n)},miniature,h('span',{textContent:n}),h('small'));
    return node;
}

/* ---- 翻訳 */
function chosenOptions(pages){
    let direction=requestedDirection();
    if(direction==='auto')direction=guessDirection(pages.flatMap(page=>page.paragraphs.map(part=>part.text)).join('\n'));
    return {direction,style:locals.plainStyle,unitMode:prefs.unitMode};
}
function send(item){
    const next=item.doc;
    item.drop=null;
    setAttachment(null);
    documents.add(next);
    next.turn=addTurn(next.name,fileBubble(next.name,'pdf'));
    next.turn.release=()=>destroy(next);
    openViewer(next);
    return translateDocument(next);
}
function translateDocument(item){
    const options=chosenOptions(item.pages),before=item.options;
    item.translating=true;
    return perform(item.turn,'翻訳を準備しています',async tick=>{
        const control=new AbortController(),cancel=byId('cancel');
        const show=label=>{
            tick({label:t(label)});
            if(doc===item)notifyAt(warning,label,'info');
        };
        cancel.onclick=()=>{cancel.disabled=true;control.abort();};
        cancel.disabled=false;
        let failure;
        try{
            const body=await buildRequest(item,options,control.signal,show);
            show('翻訳しています');
            const answer=await runJob('pdf',body,state=>{
                if(!state.pdf)return;
                const {page,done,total}=state.pdf;
                show(t('翻訳しています（ページ {0} / {1}、段落 {2} / {3}）',page,item.pages.length,done,total));
            });
            if(leaving)return;
            if(answer.audit.inputParagraphs!==answer.audit.outputParagraphs)throw Error('missing');
            applyResult(item,answer.pages,options,false);
        }catch(error){
            failure=error.name==='AbortError'?Error('cancelled'):error;
            // 手直しした訳を、やり直しの途中結果で上書きしない。
            if(error.partial && !before){
                try{applyResult(item,error.partial,options,true);}catch{failure=Error('missing');}
            }
            if(!item.options)throw failure;
        }finally{
            if(doc===item){
                reportAudit();
                // 会話のカードへ戻らなくても、止まった理由とやり直し方が分かるようにする。
                if(failure){
                    showFailure(failure,warning);
                    warning.append(button('もう一度','arrows-clockwise','outline sm',()=>retranslate(item)));
                }
            }
        }
        return documentCard(item,failure);
    }).finally(()=>{item.translating=false;syncViewer();});
}
async function buildRequest(item,options,signal,show){
    const body={...options,name:/\.pdf$/i.test(item.name)?item.name:item.name+'.pdf',pages:[]};
    let size=0;
    for(const p of item.pages){
        if(p.mode==='blank')continue;
        const part={page:p.page,mode:p.mode};
        if(p.mode==='image'){
            show(t('画像を準備しています {0} / {1}',p.page,item.pages.length));
            part.image=await imageData(p.original);
            signal.throwIfAborted();
            size+=part.image.length;
            if(size>limit)throw Error('large');
        }else part.paragraphs=p.paragraphs.map(({lines,...sent})=>sent);
        body.pages.push(part);
    }
    signal.throwIfAborted();
    if(new TextEncoder().encode(JSON.stringify(body)).length>limit)throw Error('large');
    return body;
}
function applyResult(item,results,options,partial){
    const sent=item.pages.filter(p=>p.mode!=='blank');
    if(!Array.isArray(results) || !results.length || results.length>sent.length || (!partial && results.length!==sent.length))throw Error('missing');
    for(const [i,r] of results.entries()){
        const p=sent[i];
        if(r.page!==p.page || r.mode!==p.mode || !Array.isArray(r.paragraphs))throw Error('missing');
        if(p.mode==='text' && (p.paragraphs.length!==r.paragraphs.length || p.paragraphs.some((part,j)=>part.id!==r.paragraphs[j].id)))throw Error('missing');
    }
    item.options=options;
    item.saved=false;
    for(const p of sent)p.result=null;
    results.forEach((r,i)=>{sent[i].result=r.paragraphs;});
    if(doc===item)drawViewer();
}
function documentCard(item,failure){
    const open=unresolvedPages(item);
    const card=h('div',{className:'card'},directionTab(item.options.direction,item.options.style==='brief'?t('簡潔'):t('標準')));
    if(failure)card.append(h('p',{className:'spacer'}),alertBox(failureKind(failure.message)==='warn'?'':'bad','warning',h('p',{textContent:failureText(failure)}),
        h('div',{className:'row'},needsSignin(failure.message) && signinButton(),button('もう一度','arrows-clockwise','outline sm',()=>retranslate(item)))));
    card.append(h('div',{className:'bench-card'},h('div',{},h('p',{className:'lead',textContent:failure?t('途中までの訳を残しています'):t('PDFを翻訳しました')}),
        h('div',{className:'badges'},h('span',{className:'badge',textContent:t('{0} ページ',item.pages.length)}),
            open.length>0 && h('span',{className:'badge warn'},icon('warning',true),t('要確認 {0} ページ',open.length)))),
        h('div',{className:'row'},button('原文と並べて見る','columns','strong sm',()=>openViewer(item)),button('PDFを書き出し','download-simple','outline sm',()=>{openViewer(item);void output('pdf');}))));
    return card;
}
async function retranslate(item){
    if(busy || !item.turn)return;
    if(item.pages.some(p=>p.result?.some(part=>part.edited)) && !await ask('もう一度翻訳すると、今の訳文と手直しを上書きします。','翻訳し直す','翻訳し直しますか？'))return;
    return translateDocument(item);
}

/* ---- 表示 */
function openViewer(item){
    if(modalOpen())return;
    drawer(false);
    doc=item;
    byId('pdfName').textContent=item.name;
    pageInput.max=item.pages.length;
    byId('pdfCount').textContent='/ '+item.pages.length;
    showView('pdf');
    thumbs.replaceChildren(...item.thumbs);
    drawViewer();
    byId('pdfBack').focus({preventScroll:true});
}
byId('pdfBack').onclick=()=>{showView('chat');byId('source').focus();};
function drawViewer(){
    go(doc.current);
    preparePrint();
    reportAudit();
    syncViewer();
}
function syncViewer(){
    if(!doc)return;
    byId('pdfModes').hidden=byId('pdfExports').hidden=!doc.options;
    byId('pdfCancel').hidden=!busy || !doc.translating;
    byId('pdfHint').hidden=!doc.options || !doc.pages[doc.current-1].result?.length;
    byId('pdfExport').disabled=busy || exporting;
    for(const control of preview.querySelectorAll('.pdf-part button'))control.disabled=busy;
}
window.addEventListener('busychange',syncViewer);
byId('pdfCancel').onclick=()=>byId('cancel').click();
function stateLabel(p,item=doc){
    if(p.mode==='blank')return '空白';
    if(!p.result)return item.options?'未翻訳':p.mode==='image'?'画像':'テキスト';
    if(!p.result.length || p.result.some(part=>part.issues.length))return '要確認';
    if(p.result.some(part=>!part.translation.trim()))return '訳文なし';
    return p.mode==='image'?'翻訳済・画像':'翻訳済';
}
function updateThumb(p){
    const node=doc.thumbs[p.page-1];
    const state=stateLabel(p),note=node.lastElementChild;
    // 札は確かめてほしいページだけに出す。ほかの状態はページの説明に残す。
    const care=unresolved.includes(state);
    say(note,care?t(state):'');
    say(node,t(state),'title');
    note.className=care?'care':'';
    node.setAttribute('aria-current',p.page===doc.current?'page':'false');
}
const unresolved=['未翻訳','要確認','訳文なし'];
function unresolvedPages(item=doc){
    return item.pages.filter(p=>unresolved.includes(stateLabel(p,item))).map(p=>p.page);
}
function reportAudit(){
    if(!doc)return;
    const pages=doc.options?unresolvedPages():[];
    notifyAt(warning,pages.length?t('{0} ページに未翻訳・未読の文字または不一致があります。原文と訳文を確認してください。',new Listed('、',pages)):'','warn');
}
function go(n){
    if(!doc)return;
    if(!Number.isInteger(n) || n<1 || n>doc.pages.length){pageInput.value=doc.current;return;}
    doc.current=n;
    pageInput.value=n;
    byId('pdfPrev').disabled=n===1;
    byId('pdfNext').disabled=n===doc.pages.length;
    doc.pages.forEach(updateThumb);
    doc.thumbs[n-1].scrollIntoView({block:'nearest'});
    const p=doc.pages[n-1];
    rendering?.cancel();
    rendering=renderPage(p.original,canvas,1800);
    rendering.promise.catch(error=>{
        if(error.name!=='RenderingCancelledException')notifyAt(warning,'ページを描画できません。PDF を選び直してください。','bad');
    });
    showPage();
}
function showPage(){
    const p=doc.pages[doc.current-1],text=doc.options && doc.mode==='text';
    const compare=!doc.options || doc.mode==='compare';
    for(const [id,mode] of [['pdfCompare','compare'],['pdfResult','result'],['pdfTextMode','text']])byId(id).setAttribute('aria-pressed',String(doc.mode===mode));
    paper.hidden=!compare;
    targetPaper.hidden=text || !doc.options;
    preview.hidden=!text;
    byId('pdfZoom').hidden=text;
    preview.replaceChildren();
    if(text)drawParagraphs(p);
    if(!targetPaper.hidden)void drawTarget(p);
    sizeSheets();
    syncViewer();
}
function drawParagraphs(p){
    if(p.mode==='blank'){preview.append(h('p',{textContent:t('空白ページです')}));return;}
    if(!p.result){preview.append(h('p',{textContent:t('このページはまだ翻訳していません')}));return;}
    if(!p.result.length)preview.append(h('p',{textContent:t('文字を読み取れませんでした。元のページを確認してください。')}));
    for(const part of p.result){
        const block=h('div',{className:'pdf-part','data-id':part.id});
        fillParagraph(block,part,p.mode==='image');
        preview.append(block);
    }
}
function issueText(part){
    if(part.issues.length)return part.issues.includes('order')?'要確認・読み順':'要確認・数値または訳抜け';
    return part.translation.trim()?'':'訳文なし';
}
function fillParagraph(block,part,image){
    const change=button('編集','pencil-simple','ghost sm');
    // ボタンも段落の面も、同じ 1 か所で受ける。文字を選んでいる間は開かない。
    block.onclick=event=>{if(!selecting(block,event))openEditor(part,change);};
    say(change,t('段落 {0} を編集',part.id.split('-')[1]),'aria-label');
    change.disabled=busy;
    block.replaceChildren(h('span',{className:'pdf-source',textContent:part.source}),h('span',{textContent:part.translation}));
    if(image)block.append(h('small',{textContent:t('画像から抽出')}));
    if(issueText(part))block.append(h('small',{className:'care',textContent:t(issueText(part))}));
    if(part.edited)block.append(h('small',{className:'edited',textContent:t('編集済')}));
    block.append(change);
    return change;
}
function switchMode(mode){
    doc.mode=mode;
    showPage();
    preparePrint();
}
byId('pdfCompare').onclick=()=>switchMode('compare');
byId('pdfResult').onclick=()=>switchMode('result');
byId('pdfTextMode').onclick=()=>switchMode('text');
byId('pdfNext').onclick=()=>go(doc.current+1);
byId('pdfPrev').onclick=()=>go(doc.current-1);
pageInput.onchange=()=>go(pageInput.valueAsNumber);
let shownScale=1;
function sizeSheets(){
    if(!doc || view!=='pdf')return;
    const size=doc.pages[doc.current-1].original.getViewport({scale:4/3});
    const room=(paper.hidden?targetPaper:paper).querySelector('.sheet-scroll');
    if(!room.clientWidth)return;
    const wide=(room.clientWidth-4)/size.width;
    shownScale=doc.zoom==='page'?Math.min(wide,(room.clientHeight-4)/size.height):doc.zoom||Math.min(1.5,wide);
    const width=Math.max(20,Math.round(size.width*shownScale))+'px';
    place(canvas,{width});
    place(typed,{width});
    sizeSpots(shownScale*4/3);
    byId('pdfActual').textContent=Math.round(shownScale*100)+'%';
}
const zoomSteps=[.25,.33,.5,.67,.8,1,1.25,1.5,2,3,4];
byId('pdfZoomIn').onclick=()=>{doc.zoom=nearest(zoomSteps,shownScale,1);sizeSheets();};
byId('pdfZoomOut').onclick=()=>{doc.zoom=nearest(zoomSteps,shownScale,-1);sizeSheets();};
byId('pdfFit').onclick=()=>{doc.zoom='page';sizeSheets();};
byId('pdfActual').onclick=()=>{doc.zoom=1;sizeSheets();};
new ResizeObserver(sizeSheets).observe(byId('pdfSpread'));
const scrolls=[paper,targetPaper].map(node=>node.querySelector('.sheet-scroll'));
for(const [a,b] of [scrolls,[...scrolls].reverse()])a.onscroll=()=>{
    if(Math.abs(b.scrollTop-a.scrollTop)>1)b.scrollTop=a.scrollTop;
    if(Math.abs(b.scrollLeft-a.scrollLeft)>1)b.scrollLeft=a.scrollLeft;
};

/* ---- 訳文の組み直し。元の文字を背景色で消し、同じ場所に訳文を収める */
const far=(data,at,color)=>Math.abs(data[at]-color[0])+Math.abs(data[at+1]-color[1])+Math.abs(data[at+2]-color[2]);
export function backdrop(image,box){
    // 枠のすぐ外側をひと回り見て、いちばん多い色を背景とみなす。
    const {data,width,height}=image,tally=new Map();
    const look=(x,y)=>{
        x=Math.round(Math.max(0,Math.min(width-1,x)));
        y=Math.round(Math.max(0,Math.min(height-1,y)));
        const at=(y*width+x)*4,key=(data[at]>>3)<<10|(data[at+1]>>3)<<5|data[at+2]>>3;
        const entry=tally.get(key)||{count:0,color:[data[at],data[at+1],data[at+2]]};
        entry.count++;
        tally.set(key,entry);
    };
    const across=Math.max(2,box.w/40),down=Math.max(2,box.h/12);
    for(let x=box.x;x<=box.x+box.w;x+=across){look(x,box.y-1);look(x,box.y+box.h+1);}
    for(let y=box.y;y<=box.y+box.h;y+=down){look(box.x-2,y);look(box.x+box.w+2,y);}
    return [...tally.values()].sort((a,b)=>b.count-a.count)[0].color;
}
export function inkColor(image,box,back){
    const {data,width,height}=image;
    let best=0,color=[20,20,20];
    const step=Math.max(1,Math.floor(Math.sqrt(box.w*box.h/9000)));
    for(let y=Math.max(0,Math.floor(box.y));y<Math.min(height,box.y+box.h);y+=step){
        for(let x=Math.max(0,Math.floor(box.x));x<Math.min(width,box.x+box.w);x+=step){
            const at=(y*width+x)*4,distance=far(data,at,back);
            if(distance>best){best=distance;color=[data[at],data[at+1],data[at+2]];}
        }
    }
    return best>90?color:back[0]+back[1]+back[2]>380?[20,20,20]:[255,255,255];
}
export function clearRun(image,back,from,to,fixedFrom,fixedTo,vertical){
    // from から to へ、背景色だけが続く長さを測る。罫線や隣の文字に当たったら止める。
    const {data,width,height}=image,step=to>from?2:-2,gap=Math.max(1,(fixedTo-fixedFrom)/24);
    let last=from;
    for(let at=from;step>0?at<to:at>to;at+=step){
        for(let other=fixedFrom;other<=fixedTo;other+=gap){
            const x=Math.round(vertical?other:at),y=Math.round(vertical?at:other);
            if(x<0 || y<0 || x>=width || y>=height || far(data,(y*width+x)*4,back)>60)return last;
        }
        last=at;
    }
    return last;
}
export const rgb=color=>'rgb('+color.join(',')+')';
export function fitText(text,size,smallest,family,width,height,leading){
    let lines,now=size;
    for(;;){
        lines=wrapText(text,width,now,family);
        if(lines.length*now*leading<=height || now<=smallest)return {lines,size:now};
        now=Math.max(smallest,now*.96);
    }
}
// 訳文を、元の行や枠と同じ場所に置く単位へ分ける。折り返しで続く行は一つにまとめる。
function piecesOf(part,source,japanese){
    const whole=[{box:source.bbox,text:part.translation,from:0,to:part.translation.length}];
    const {lines}=source,rows=part.translation.split('\n');
    if(!lines || lines.length!==rows.length)return whole;
    const right=Math.max(...lines.map(line=>line.bbox.x+line.bbox.width)),pieces=[];
    let at=0,last;
    lines.forEach((line,i)=>{
        const text=rows[i].trim(),from=at,to=at+rows[i].length,box=line.bbox;
        at=to+1;
        const cells=line.cells?.length>1?text.split(/\s*[|｜]\s*/):null;
        if(cells && cells.length===line.cells.length){
            cells.forEach((cell,n)=>pieces.push({box:line.cells[n].bbox,text:cell,source:line.cells[n].text,from,to}));
            last=null;
            return;
        }
        const before=last?.line,size=box.height;
        const step=before?before.y-box.y:0;
        const follows=before && step>size*.8 && step<size*2.3 && Math.abs(before.height-size)<size*.12 && Math.abs(before.x-box.x)<size*1.6 &&
            before.x+before.width>right-size*(/[a-z]$/i.test(last.source)?7:2) && !/^\s*[・•▪■※○◯◆◇\-*①-⑳]|^\s*[(（]?\d+[.)）]/.test(line.text);
        if(follows){
            last.box=around([last.box,box]);
            last.text+=(japanese?'':' ')+text;
            last.source+='\n'+line.text;
            last.to=to;
            last.line=box;
        }else pieces.push(last={box,text,source:line.text,from,to,line:box});
    });
    return pieces;
}
const unmatched=(part,source)=>Boolean(source?.lines) && source.lines.length!==part.translation.split('\n').length;
const amount=/^[\s\d.,%()+\-−△▲$¥€]*\d[\s\d.,%()]*(?:(?:k|m|oku|bn|yen|units|億円|百万円|千円|万円|円|億|台|%)[\s)]*)*$/i;
async function typeset(p,item,surface,longEdge){
    const areas=new Map(),{original}=p;
    await renderPage(original,surface,longEdge).promise;
    if(!p.result?.length)return areas;
    const flat=original.getViewport({scale:1}),scale=longEdge/Math.max(flat.width,flat.height);
    const viewport=original.getViewport({scale}),context=surface.getContext('2d');
    const japanese=item.options.direction==='en_to_ja',leading=japanese?1.45:1.25;
    const place=(x1,y1,x2,y2)=>{
        const [a,b,c,d]=viewport.convertToViewportRectangle([x1,y1,x2,y2]);
        return {x:Math.min(a,c),y:Math.min(b,d),w:Math.abs(c-a),h:Math.abs(d-b)};
    };
    const families={plain:japanese?'"Yu Gothic UI","Meiryo UI",sans-serif':'"Segoe UI","Yu Gothic UI",sans-serif',serif:japanese?'"Yu Mincho","MS Mincho",serif':'"Times New Roman","Yu Mincho",serif'};
    context.textBaseline='alphabetic';
    if(p.mode==='image'){
        // 画像のページは文字の位置が分からないので、白い紙に訳文を順に組む。
        context.fillStyle='white';
        context.fillRect(0,0,surface.width,surface.height);
        const margin=surface.width*.09,style={family:families.plain};
        const text=p.result.map(part=>part.translation).join('\n');
        const {size}=fitText(text,11*scale,5*scale,style,surface.width-margin*2,surface.height-margin*2-p.result.length*6*scale,leading);
        let y=margin;
        for(const part of p.result){
            const lines=wrapText(part.translation,surface.width-margin*2,size,style),tall=lines.length*size*leading;
            context.fillStyle='black';
            context.font=size+'px '+style.family;
            lines.forEach((line,i)=>context.fillText(line,margin,y+size*leading*i+size));
            areas.set(part.id,[{x:margin/scale,y:y/scale,w:(surface.width-margin*2)/scale,h:tall/scale,from:0,to:0}]);
            y+=tall+6*scale;
        }
        return areas;
    }
    const {content}=p,image=context.getImageData(0,0,surface.width,surface.height);
    const glyphs=content.items.filter(entry=>entry.str?.trim()).map(entry=>{
        const [a,b,,,x,y]=entry.transform,high=Math.hypot(a,b)||entry.height;
        return {box:place(x,y-high*.24,x+entry.width,y+high*.88),size:high*scale,font:entry.fontName};
    });
    const left=Math.min(...p.paragraphs.map(part=>place(part.bbox.minX,0,part.bbox.maxX,0).x));
    const plans=[];
    p.result.forEach((part,i)=>{
        const list=[];
        areas.set(part.id,list);
        for(const piece of piecesOf(part,p.paragraphs[i],japanese)){
            const {x,y,width,height}=piece.box,box=place(x,y,x+width,y+height),area={...box,from:piece.from,to:piece.to};
            list.push(area);
            if(!piece.text.trim() || piece.text===piece.source || part.translation===part.source)continue;
            const own=glyphs.filter(({box:g})=>g.x+g.w/2>=box.x-1 && g.x+g.w/2<=box.x+box.w+1 && g.y+g.h/2>=box.y-1 && g.y+g.h/2<=box.y+box.h+1);
            plans.push({text:piece.text,box,own,area});
        }
    });
    // 先にすべての元の文字を消してから書く。後の段落の消去で、書いた訳文が欠けないようにする。
    for(const plan of plans){
        for(const {box:g} of plan.own){
            context.fillStyle=rgb(backdrop(image,g));
            context.fillRect(Math.floor(g.x-1),Math.floor(g.y),Math.ceil(g.w+2),Math.ceil(g.h));
        }
    }
    for(const {text,box,own,area:mark} of plans){
        const back=backdrop(image,box),sizes=own.map(g=>g.size).sort((a,b)=>a-b),size=sizes[sizes.length>>1]||box.h*.8;
        const fontName=own[0]?.font,font=fontName && original.commonObjs.has(fontName)?original.commonObjs.get(fontName):null;
        const style={family:content.styles[fontName]?.fontFamily==='serif'?families.serif:families.plain,bold:Boolean(font?.bold || /bold|black|heavy/i.test(font?.name||''))};
        const single=box.h<size*1.9;
        const right=clearRun(image,back,box.x+box.w+3,surface.width-Math.min(left,surface.width*.08),box.y+box.h*.15,box.y+box.h*.85,false);
        const start=clearRun(image,back,box.x-3,Math.min(left,surface.width*.08),box.y+box.h*.15,box.y+box.h*.85,false);
        // 左右の空きから、枠や紙面の中央ぞろえ・右ぞろえを見分ける。
        const before=box.x-start,after=right-box.x-box.w,middle=box.x+box.w/2;
        const centered=single && before>size*.7 && Math.abs(before-after)<Math.max(size*.8,(before+after)*.06);
        const ending=single && !centered && (amount.test(text)?before>size && before>after:after<size*1.2 && before>size*4);
        let area={x:box.x,w:Math.max(box.w,right-box.x-size*.3)};
        if(centered){
            const half=Math.min(before,after)+box.w/2-size*.3;
            area={x:middle-Math.max(half,box.w/2),w:Math.max(half*2,box.w)};
        }else if(ending){
            const wide=Math.max(box.w,box.x+box.w-start-size*.3);
            area={x:box.x+box.w-wide,w:wide};
        }
        else if(!single)area.w=Math.min(area.w,box.w*1.06);
        const ground=clearRun(image,back,box.y+box.h+3,surface.height-surface.height*.03,box.x,box.x+Math.min(area.w,box.w),true);
        const high=Math.max(box.h,Math.min(ground-box.y-size*.25,box.h+size*3));
        const fitted=fitText(text,size,Math.min(size,5*scale),style,area.w,high,leading);
        context.fillStyle=rgb(inkColor(image,box,back));
        context.font=(style.bold?'700 ':'400 ')+fitted.size+'px '+style.family;
        context.textAlign=centered?'center':ending?'right':'left';
        const x=centered?middle:ending?area.x+area.w:area.x;
        const lift=fitted.lines.length===1?Math.max(0,(box.h-fitted.size*1.1)/2):0;
        fitted.lines.forEach((line,i)=>context.fillText(line,x,box.y+lift+fitted.size*.95+fitted.size*leading*i));
        context.textAlign='left';
        const wide=Math.max(...fitted.lines.map(line=>measure(line,fitted.size,style)));
        const tall=Math.max(box.h,fitted.lines.length*fitted.size*leading);
        const from=centered?middle-wide/2:ending?area.x+area.w-wide:area.x;
        Object.assign(mark,{x:Math.min(from,box.x),w:Math.max(wide,box.w),h:tall});
    }
    for(const list of areas.values())for(const area of list)for(const key of ['x','y','w','h'])area[key]/=scale;
    return areas;
}
// 訳文の紙面で押せる範囲。右どなりに別の枠が無い行は、本文の右端まで広げる。
let spots=[];
const meets=(from,size,start,length)=>Math.min(from+size,start+length)-Math.max(from,start);
function widenSpots(width){
    if(!spots.length)return;
    const edge=Math.min(width-1,Math.max(width-Math.min(...spots.map(spot=>spot.x)),...spots.map(spot=>spot.x+spot.w)));
    // 上下の行とわずかに重なるだけのものは、同じ行とみなさない。
    const beside=(a,b)=>a!==b && b.x+b.w>a.x+a.w && meets(a.y,a.h,b.y,b.h)>Math.min(a.h,b.h)*.25;
    const alone=spots.filter(a=>!spots.some(b=>beside(a,b)));
    for(const spot of alone)spot.w=Math.max(spot.w,edge-spot.x);
}
// 縮小して見ているときも押しやすい高さにする。上下の枠との間は半分ずつ分け、重ねない。
function sizeSpots(scale){
    const least=24/scale,{height}=hits.viewBox.baseVal;
    for(const a of spots){
        const near=spots.filter(b=>b!==a && meets(a.x,a.w,b.x,b.w)>0);
        const above=Math.max(0,Math.min(a.y*2,...near.filter(b=>b.y<a.y).map(b=>a.y-b.y-b.h)))/2;
        const below=Math.max(0,Math.min((height-a.y-a.h)*2,...near.filter(b=>b.y>a.y).map(b=>b.y-a.y-a.h)))/2;
        const lack=Math.max(0,least-a.h),up=Math.min(above,Math.max(lack/2,lack-below)),down=Math.min(below,lack-up);
        for(const [name,value] of Object.entries({x:a.x,y:a.y-up,width:a.w,height:a.h+up+down}))a.zone.setAttribute(name,value);
    }
}
async function drawTarget(p){
    const mine=++drawing,item=doc,buffer=document.createElement('canvas');
    say(byId('pdfPageNote'),t(p.mode==='image' && p.result?'画像のページは、読み取った文字を順に組んでいます':p.mode!=='blank' && !p.result?'このページはまだ翻訳していません':
        p.mode==='text' && p.result?.some((part,i)=>unmatched(part,p.paragraphs[i]))?'改行の数が原文と違う段落は、元の範囲にまとめて置いています':''));
    hits.replaceChildren();
    let areas;
    try{areas=await typeset(p,item,buffer,1800);}
    catch{if(mine===drawing)notifyAt(warning,'訳文のページを描画できません。「テキスト」表示で確認してください。','bad');return;}
    if(mine!==drawing || doc!==item)return;
    typed.width=buffer.width;
    typed.height=buffer.height;
    typed.getContext('2d').drawImage(buffer,0,0);
    buffer.width=buffer.height=0;
    const size=p.original.getViewport({scale:1});
    hits.setAttribute('viewBox','0 0 '+size.width+' '+size.height);
    hits.setAttribute('preserveAspectRatio','none');
    spots=[];
    hits.replaceChildren(...(p.result||[]).flatMap((part,i)=>(areas.get(part.id)||[]).map(area=>{
        const words=part.translation.slice(area.from,area.to||undefined);
        const zone=svgNode('rect',{class:'zone'+(part.issues.length || !part.translation.trim()?' issue':''),tabindex:0,role:'button','data-part':part.id});
        say(zone,t('段落 {0} を編集 {1}',i+1,clip(words,50)),'aria-label');
        zone.onclick=()=>openEditor(part,zone,area);
        zone.onkeydown=event=>{if(event.key==='Enter' || event.key===' '){event.preventDefault();openEditor(part,zone,area);}};
        spots.push({zone,x:area.x-1,y:area.y-1,w:area.w+2,h:area.h+2});
        return zone;
    })));
    widenSpots(size.width);
    sizeSheets();
    targetPaper.dataset.drawn=String(p.page);
}

/* ---- 書き出し */
function outputPages(){
    return doc.pages.map(p=>({page:p.page,paragraphs:p.result||[]}));
}
function preparePrint(){
    printView.replaceChildren();
    if(!doc?.options)return;
    const compare=doc.mode!=='result';
    printView.append(...outputPages().map(p=>h('article',{},h('h2',{textContent:t('ページ {0}',p.page)}),
        p.paragraphs.map(part=>h('div',{},compare && h('p',{textContent:part.source}),h('p',{textContent:part.translation}))))));
}
async function output(kind){
    if(busy || editing || exporting || !doc?.options)return;
    const item=doc,pages=unresolvedPages();
    if(pages.length && !await ask(t('要確認または未翻訳のページが {0} 件あります（{1} ページ）。',pages.length,new Listed('、',pages)),'このまま続ける','確認が済んでいません'))return;
    if(kind==='print'){preparePrint();window.print();}
    else if(kind==='pdf')return exportPdf(item);
    else saveBlob(new Blob(['﻿',outputPages().map(p=>exportText([p],item.mode!=='result',kind==='md').replace('ページ '+p.page,()=>String(t('ページ {0}',p.page)))).join('\r\n\r\n')],{type:'text/plain;charset=utf-8'}),baseName(item.name)+t('_翻訳')+'.'+kind);
    item.saved=true;
}
async function exportPdf(item){
    const target=byId('pdfExport'),label=target.querySelector('span'),before=[...label.childNodes];
    exporting=true;
    syncViewer();
    const surface=document.createElement('canvas'),pages=[];
    let size=0;
    try{
        for(const p of item.pages){
            say(label,t('書き出し中 {0} / {1}',p.page,item.pages.length));
            await typeset(p,item,surface,2200);
            const flat=p.original.getViewport({scale:1});
            let data=surface.toDataURL('image/png');
            // 写真の多いページは PNG だと大きくなりすぎるので、JPEG に替える。
            if(data.length>2.5*1024*1024)data=surface.toDataURL('image/jpeg',.9);
            const imageBase64=data.slice(data.indexOf(',')+1);
            size+=imageBase64.length;
            if(size>limit)throw Error('export_failed');
            pages.push({widthPt:flat.width,heightPt:flat.height,imageBase64});
        }
        const {pdfData}=await api('pdf/export',{name:baseName(item.name)+t('_翻訳')+'.pdf',pages});
        if(leaving)return;
        saveBlob(new Blob([bytesOf(pdfData)],{type:'application/pdf'}),baseName(item.name)+t('_翻訳')+'.pdf');
        item.saved=true;
        toast('PDFを書き出しました','file-pdf');
    }catch{notifyAt(warning,failureGuide.get('export_failed'),'bad');}
    finally{
        surface.width=surface.height=0;
        exporting=false;
        label.replaceChildren(...before);
        syncViewer();
    }
}
byId('pdfExport').onclick=()=>output('pdf');
byId('pdfMore').onclick=()=>{
    const content=doc.mode==='result'?t('訳文だけ'):t('原文と訳文');
    openMenu(byId('pdfMore'),[
        {label:t('印刷・文字を選べるPDF'),note:t('{0}を段落順に並べます (Ctrl+P)',content),icon:'printer',run:()=>output('print')},
        {label:'Markdown (.md)',note:content,icon:'hash',run:()=>output('md')},
        {label:t('テキスト (.txt)'),note:content,icon:'file-text',run:()=>output('txt')},
        'rule',{label:t('もう一度翻訳する'),icon:'arrows-clockwise',disabled:busy,run:()=>retranslate(doc)}
    ]);
};

/* ---- 段落の手直し */
function openEditor(part,anchor,area){
    if(busy || editing)return;
    editing={part,anchor,page:doc.pages[doc.current-1]};
    byId('pdfReviewed').hidden=!part.issues.length;
    byId('pdfSource').textContent=part.source;
    say(byId('pdfEditStatus'),t(issueText(part)));
    edit.value=part.translation;
    byId('frame').inert=byId('side').inert=true;
    demote([byId('pdfExport')]);
    editor.hidden=shade.hidden=false;
    edit.focus();
    // 紙面で選んだ行を、編集欄でも選んだ状態にする。
    if(area?.to && /\n/.test(part.translation)){
        edit.setSelectionRange(area.from,area.to);
        const passed=area.from/part.translation.length;
        for(const node of [edit,byId('pdfSource')])node.scrollTop=node.scrollHeight*passed-node.clientHeight/3;
    }
}
function finishEdit(){
    dropAsk(editor);
    editing=null;
    editor.hidden=shade.hidden=true;
    byId('frame').inert=byId('side').inert=false;
    demote([byId('pdfExport')],false);
    edit.value=byId('pdfSource').textContent='';
}
function closeEditor(){
    if(!editing || busy)return;
    const {part,anchor}=editing;
    finishEdit();
    const back=anchor.isConnected?anchor:preview.querySelector('[data-id="'+part.id+'"] button');
    (back||byId('pdfBack')).focus();
}
shade.onclick=byId('pdfClose').onclick=byId('pdfDiscard').onclick=async()=>{
    if(!editing || busy)return;
    if(edit.value!==editing.part.translation && !await askInline('変更を破棄しますか？入力した内容は元に戻せません。','変更を破棄',{host:byId('pdfConfirm').parentElement,cover:true,danger:true,back:'編集を続ける'}))return;
    closeEditor();
};
document.addEventListener('keydown',event=>{
    if(dialog.open)return;
    if(view==='pdf' && !modalOpen() && event.ctrlKey && event.key.toLowerCase()==='p'){
        event.preventDefault();
        if(!editing)void output('print');
        return;
    }
    if(!editing)return;
    event.stopImmediatePropagation();
    if(event.ctrlKey && event.key==='Enter' && event.target===edit && !event.isComposing){
        event.preventDefault();
        byId('pdfConfirm').click();
    }
    if(event.key==='Escape'){event.preventDefault();byId('pdfDiscard').click();}
    if(event.key==='Tab'){
        const list=[...editor.querySelectorAll('button:enabled:not([hidden]),textarea:enabled')].filter(node=>!node.closest('[inert]'));
        const first=list[0],last=list[list.length-1];
        if(event.shiftKey && document.activeElement===first){event.preventDefault();last.focus();}
        else if(!event.shiftKey && document.activeElement===last){event.preventDefault();first.focus();}
    }
},true);
byId('pdfConfirm').onclick=()=>commitEdit(false);
byId('pdfReviewed').onclick=()=>commitEdit(true);
function commitEdit(reviewed){
    if(busy || !editing)return;
    const {part,page}=editing,changed=edit.value!==part.translation;
    if(!edit.value.trim() && (!reviewed || changed)){say(byId('pdfEditStatus'),t('訳文が空です。入力してから確定してください。'));return;}
    if(changed){
        part.translation=edit.value;
        part.edited=true;
        doc.saved=false;
    }else if(reviewed)part.reviewed=true;
    if(part.edited || part.reviewed)part.issues=[];
    const block=preview.querySelector('[data-id="'+part.id+'"]');
    if(block)editing.anchor=fillParagraph(block,part,page.mode==='image');
    updateThumb(page);
    preparePrint();
    reportAudit();
    const {id}=part,typeView=!targetPaper.hidden;
    closeEditor();
    if(typeView)void drawTarget(page).then(()=>{
        if(!editing && !modalOpen())hits.querySelector('[data-part="'+id+'"]')?.focus({preventScroll:true});
    });
    if(doc.turn?.card)doc.turn.card.replaceWith(doc.turn.card=documentCard(doc));
}
byId('pdfRetranslate').onclick=async()=>{
    if(busy || !editing)return;
    if(edit.value!==editing.part.translation && !await askInline('入力した内容は、新しい訳文に置き換わります。','訳し直す',{host:editor.querySelector('.drawer-body')}))return;
    if(busy || !editing)return;
    const message=byId('pdfEditStatus');
    startWork('訳し直しています');
    byId('pdfDiscard').hidden=true;
    for(const control of editor.querySelectorAll('button'))control.disabled=true;
    edit.readOnly=true;
    say(message,t('訳し直しています'));
    try{
        const answer=await runJob('text',{...doc.options,text:editing.part.source,back_check:false},null,byId('retryCancel'));
        if(!editing)return;
        edit.value=answer.displayText;
        message.textContent='';
    }catch(error){
        if(error.message==='cancelled')say(message,t('キャンセルしました。入力内容は残っています。'));
        else showFailure(error,message);
    }finally{
        endWork();
        byId('pdfDiscard').hidden=false;
        for(const control of editor.querySelectorAll('button'))control.disabled=false;
        edit.readOnly=false;
        edit.focus();
    }
};
window.addEventListener('pagehide',()=>{for(const item of [...documents])destroy(item);});
failureGuide.set('missing','翻訳結果に不足があります。もう一度翻訳してください。');
