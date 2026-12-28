'use strict';
/* ---- 方眼紙ワークベンチ。原本と翻訳の PDF を見比べ、枠ごとに直して書き出す */
const benches=new Set();
let bench;
const benchPanel=byId('benchPanel'),benchBody=byId('benchBody'),benchTools=byId('benchTools'),benchNotice=byId('benchNotice');
guards.add(()=>[...benches].some(item=>!item.saved));

function pngUrl(base64){
    return URL.createObjectURL(new Blob([bytesOf(base64)],{type:'image/png'}));
}
function fillBench(target,data){
    for(const url of [...target.origPages||[],...target.finalPages||[]])URL.revokeObjectURL(url);
    target.data=data;
    target.report=data.layoutReport;
    target.origPages=data.preview.origPagesPng.map(pngUrl);
    target.finalPages=data.preview.finalPagesPng.map(pngUrl);
    target.sheets=data.preview.sheets;
    target.items=new Map();
    for(const [at,sheet] of target.sheets.entries()){
        for(const cell of sheet.cells)if(cell.itemId)target.items.set(cell.itemId,{state:cell,sheet:at,place:sheet.name+' '+cell.addr,cell:true});
        for(const shape of sheet.shapes)for(const part of shape.paragraphs||[])if(part.itemId)target.items.set(part.itemId,{state:part,sheet:at,place:t('{0} 図形「{1}」',sheet.name,shape.name),shape});
    }
    target.edits=new Map();
    target.saved=false;
}
function benchNames(item){
    const base=baseName(item.name),toJa=item.data.direction==='en_to_ja';
    return {orig:base+(toJa?t('_英語(原本)'):t('_日本語'))+'.pdf',final:base+(toJa?t('_日本語(翻訳)'):t('_英語'))+'.pdf',both:base+t('_日英PDF')+'.zip',book:item.name.replace(/(\.[^.]+)$/,t('_翻訳')+'$1')};
}
// バッジから順にたどる枠。短縮した枠の印が応答に無いときは、自動調整した枠をたどる。
const jumpTitles={adjusted:'自動調整した枠を順に開く',shortened:'短縮した訳の枠を順に開く',smallest:'いちばん小さい文字の枠を順に開く'};
function jumpTargets(item,kind){
    const pick=test=>[...item.items].filter(([,{state}])=>test(state)).map(([id])=>id);
    if(kind==='smallest')return pick(state=>Math.abs(state.effectiveFontPt-item.report.minEffectiveFontPt)<.005);
    return pick(state=>state[kind] || kind==='shortened' && state.heavyShortened);
}
// 紙面でこれより小さい文字は、読みにくいので知らせる。サーバーの警告と同じ境目。
const smallestPt=6.5;
function benchBadgeList(item,live=false){
    const {report}=item,list=[];
    const badge=(text,tone='',jump='')=>{
        // 会話のカードには、ページ数と確かめてほしい箇所だけを出す。
        if(!live && tone!=='warn' && (list.length || item.data.pdfEngine==='none'))return;
        const parts=[tone==='warn' && icon('warning',true),t(text)];
        const kind=jump==='shortened' && !jumpTargets(item,jump).length?'adjusted':jump;
        list.push(live && kind && jumpTargets(item,kind).length
            ?h('button',{type:'button',className:'badge '+tone,title:t(jumpTitles[kind]),'data-jump':jump,'data-lock':'',onclick:()=>jumpTo(jump,kind)},parts,icon('caret-right'))
            :h('span',{className:'badge '+tone},parts));
    };
    const {origPages:before,finalPages:after}=report;
    if(item.data.pdfEngine!=='none')badge(after>before?t('{0}ページに増加（原本 {1}ページ）',after,before):after<before?t('{0}ページ（原本 {1}ページ）',after,before):t('{0}ページ維持',after),after>before?'warn':'');
    if(report.adjustedCells)badge(t('自動調整 {0}箇所',report.adjustedCells),'mark','adjusted');
    if(report.shortenedItems)badge(t('短縮訳 {0}件',report.shortenedItems),'mark','shortened');
    if(report.minEffectiveFontPt)badge(t('最小実効 {0}pt',report.minEffectiveFontPt),report.minEffectiveFontPt<smallestPt?'warn':'','smallest');
    if(report.printScalePercent && report.printScalePercent!==100)badge(t('印刷倍率 {0}%',report.printScalePercent));
    if(report.visionChecked)badge('画像チェック済');
    if(report.overflowItems?.length)badge(t('枠からのはみ出し {0}件',report.overflowItems.length),'warn');
    if(report.untranslatedItems?.length)badge(t('未翻訳 {0}件',report.untranslatedItems.length),'warn');
    return list;
}
// 会話に残るカード。ワークベンチを閉じたあとも、ここから開き直せる。
function benchCard(turn,name,data){
    const item={name,turn,sheet:0,page:0,zoom:0,gridZoom:0,marks:true,single:false,previous:new Map(),jumps:new Map(),selected:null};
    fillBench(item,data);
    item.view=data.pdfEngine==='none'?'grid':'pdf';
    benches.add(item);
    turn.openBench=()=>openBench(item);
    turn.release=()=>{
        benches.delete(item);
        for(const url of [...item.origPages,...item.finalPages])URL.revokeObjectURL(url);
        if(bench===item){bench=null;benchBody.replaceChildren();}
    };
    item.card=h('div',{className:'card plain'});
    drawBenchCard(item);
    return item.card;
}
function drawBenchCard(item){
    const {report,data}=item,pdf=data.pdfEngine!=='none';
    const clean=!report.warnings.length;
    const thumbs=pdf && h('button',{type:'button',className:'pair-thumb','aria-label':t('ワークベンチを開く'),onclick:()=>openBench(item)},
        h('img',{src:item.origPages[0],alt:t('原本の1ページ目')}),h('img',{src:item.finalPages[0],alt:t('翻訳の1ページ目')}));
    item.card.replaceChildren(h('div',{className:'bench-card'},
        h('div',{},h('p',{className:'lead',textContent:t(pdf?(clean?'日英PDFを作成しました':'日英PDFを作成しました。確認が必要な箇所があります'):'翻訳したExcelを作成しました')}),
            h('div',{className:'badges'},benchBadgeList(item))),
        thumbs,
        h('div',{className:'row'},button('ワークベンチを開く','grid-nine','strong sm',()=>openBench(item)),
            pdf && button('日英PDFを両方書き出し (.zip)','download-simple','outline sm',()=>exportBoth(item)),
            !pdf && button('翻訳Excel (.xlsx)','download-simple','outline sm',()=>exportBook(item)))));
}

/* ---- 書き出し */
const crcTable=Uint32Array.from({length:256},(_,n)=>{
    for(let bit=0;bit<8;bit++)n=n&1?n>>>1^0xedb88320:n>>>1;
    return n;
});
function crc32(bytes){
    let crc=0xffffffff;
    for(const byte of bytes)crc=crc>>>8^crcTable[(crc^byte)&255];
    return (crc^0xffffffff)>>>0;
}
// [バイト数,値] の並びを、ZIP の見出しに使うリトルエンディアンの列にする。
function packed(...fields){
    const bytes=new Uint8Array(fields.reduce((sum,[size])=>sum+size,0)),data=new DataView(bytes.buffer);
    let at=0;
    for(const [size,value] of fields){
        if(size===2)data.setUint16(at,value,true);
        else data.setUint32(at,value,true);
        at+=size;
    }
    return bytes;
}
// 圧縮しない ZIP。PDF は中で圧縮済みなので、縮め直しても小さくならない。
function zipOf(files){
    const now=new Date(),body=[],list=[];
    const time=now.getHours()<<11|now.getMinutes()<<5|now.getSeconds()>>1,date=(now.getFullYear()-1980)<<9|(now.getMonth()+1)<<5|now.getDate();
    let offset=0,listed=0;
    for(const file of files){
        const name=new TextEncoder().encode(file.name),size=file.bytes.length;
        // 0x800 は、名前が UTF-8 であることの印。
        const common=[[2,20],[2,0x800],[2,0],[2,time],[2,date],[4,crc32(file.bytes)],[4,size],[4,size],[2,name.length],[2,0]];
        const head=packed([4,0x04034b50],...common),entry=packed([4,0x02014b50],[2,20],...common,[2,0],[2,0],[2,0],[4,0],[4,offset]);
        body.push(head,name,file.bytes);
        list.push(entry,name);
        offset+=head.length+name.length+size;
        listed+=entry.length+name.length;
    }
    return new Blob([...body,...list,packed([4,0x06054b50],[2,0],[2,0],[2,files.length],[2,files.length],[4,listed],[4,offset],[2,0])],{type:'application/zip'});
}
async function readyToExport(item){
    if(!item.edits.size)return true;
    const here=view==='bench' && bench===item;
    return askInline(t('まだ反映していない手直しが {0} 件あります。書き出すファイルには入りません。',item.edits.size),'このまま書き出す',{host:here?benchTools.parentElement:item.card,cover:here});
}
async function exportOne(item,key,name,type){
    if(!item.data[key] || !await readyToExport(item))return;
    saveBlob(new Blob([bytesOf(item.data[key])],{type}),name);
    item.saved=true;
}
const exportBook=item=>exportOne(item,'data',benchNames(item).book,'application/octet-stream');
async function exportBoth(item){
    if(!item.data.pdfData || !item.data.origPdfData || !await readyToExport(item))return;
    const names=benchNames(item);
    // 続けて 2 つ保存すると、Edge が 2 つ目を止める。1 つの ZIP にまとめて 1 回で保存する。
    saveBlob(zipOf([{name:names.orig,bytes:bytesOf(item.data.origPdfData)},{name:names.final,bytes:bytesOf(item.data.pdfData)}]),names.both);
    item.saved=true;
    toast('日英PDFを1つのZIPに書き出しました','file-pdf');
}
byId('benchBoth').onclick=()=>exportBoth(bench);
byId('benchPdf').onclick=()=>exportOne(bench,'pdfData',benchNames(bench).final,'application/pdf');
byId('benchOrig').onclick=()=>exportOne(bench,'origPdfData',benchNames(bench).orig,'application/pdf');
byId('benchXlsx').onclick=()=>exportBook(bench);
// 個別の形式は 1 つのメニューにまとめ、上段には主ボタンだけを出す。
byId('benchMore').onclick=()=>openMenu(byId('benchMore'),[['benchPdf','翻訳PDF','file-pdf'],['benchOrig','原本PDF','file-pdf'],['benchXlsx','翻訳Excel (.xlsx)','file-xls']]
    .map(([id,label,name])=>({label:t(label),icon:name,run:()=>byId(id).click()})));
byId('benchBack').onclick=()=>{showView('chat');source.focus();};

/* ---- 画面 */
function openBench(item){
    if(modalOpen())return;
    drawer(false);
    bench=item;
    byId('benchName').textContent=item.name;
    showView('bench');
    drawBench();
    byId('benchBack').focus({preventScroll:true});
}
function drawBench(){
    const pdf=bench.data.pdfEngine!=='none';
    say(byId('benchPdfView').querySelector('.wide'),bench.data.direction==='en_to_ja'?t('（英 / 日）'):t('（日 / 英）'));
    for(const id of ['benchPdf','benchOrig','benchBoth'])byId(id).hidden=!pdf;
    byId('benchPdfView').disabled=!pdf;
    byId('benchPdfView').setAttribute('aria-pressed',String(bench.view==='pdf'));
    byId('benchGridView').setAttribute('aria-pressed',String(bench.view==='grid'));
    drawBenchState();
    if(bench.view==='pdf')drawPages();
    else drawGrid();
    syncBench();
}
// 状態は上段の 1 行に出す。確かめてほしい箇所を先頭に置き、入りきらない札は「ほかの状態」にまとめる。
function drawBenchState(){
    flagItems();
    benchNotice.replaceChildren();
    const rest=iconButton('ほかの状態','info','xs',()=>openNotes(rest,[...byId('benchBadges').querySelectorAll('.badge[hidden]')].map(node=>{
        const copy=node.cloneNode(true);
        copy.hidden=false;
        if(node.onclick)copy.onclick=()=>{closePop();node.onclick();};
        return copy;
    })));
    rest.id='benchRest';
    rest.setAttribute('aria-haspopup','dialog');
    byId('benchBadges').replaceChildren(...[warningFlags(),...benchBadgeList(bench,true),rest].filter(Boolean));
    fitBadges();
}
function fitBadges(){
    const box=byId('benchBadges'),rest=byId('benchRest');
    if(!rest || !box.clientWidth)return;
    const badges=[...box.children].filter(node=>node.matches('.badge')),over=()=>box.scrollWidth>box.clientWidth;
    for(const node of [...badges,rest])node.hidden=node===rest;
    if(!over())return;
    rest.hidden=false;
    // 右から外す。注意の札は最後まで残す。
    for(const node of [...badges.filter(item=>item.matches('.warn')),...badges.filter(item=>!item.matches('.warn'))].reverse()){
        node.hidden=true;
        if(!over())return;
    }
}
new ResizeObserver(fitBadges).observe(byId('benchBadges'));
function openNotes(anchor,parts){
    const node=h('div',{className:'notes',role:'dialog','aria-label':anchor.getAttribute('aria-label')||anchor.textContent},parts);
    if(openPop(anchor,node))node.querySelector('button')?.focus();
}
// 「要確認: 予算表 C6」と、残りの件数。場所の無い警告だけのときは、押すと文を出す。
function warningFlags(){
    const {warnings}=bench.report;
    if(!warnings.length)return null;
    const places=new Set(warnings.flatMap(warnedItems)),[first]=places;
    const count=warnings.reduce((sum,text)=>sum+Math.max(1,warnedTotal(text,warnedItems(text))),0);
    const open=event=>openNotes(event.currentTarget,warnings.map(text=>h('div',{},warningParts(text))));
    const chip=(className,label,parts,onclick)=>h('button',{type:'button',className:'badge warn'+className,title:label,'aria-label':label,onclick},parts);
    const total=t('確かめてほしい点が {0} 件あります',count);
    if(!first)return h('div',{className:'flags'},chip('',total,[icon('warning',true),t('要確認'),icon('caret-right')],open));
    const {state,sheet,place}=bench.items.get(first),about=placedWarnings.find(([test])=>test.test(warnings.find(text=>warnedItems(text).includes(first))));
    const jump=h('button',{type:'button',className:'badge warn',title:t(about[1]),'data-lock':'','data-flag':first,onclick:()=>openItem(first,'[data-flag]')},icon('warning',true),h('span',{textContent:t('要確認:')}),
        h('span',{className:'spot'},state.addr?[h('span',{textContent:bench.sheets[sheet].name}),h('span',{textContent:' '+state.addr})]:h('span',{textContent:place})),icon('caret-right'));
    return h('div',{className:'flags'},jump,count>1 && chip(' num',total,['+'+(count-1)],open));
}
// 場所つきの警告。[見分け方, 画面での文, 枠に付ける一言]。はみ出しと短縮は、枠の札がもう別にある。
const placedWarnings=[
    [/^大幅な短縮/,'大幅な短縮（意味の省略がないか確認）',''],
    [/^訳せなかった項目が/,'訳せなかった項目があり、原文のまま残しています。','未翻訳'],
    [/^訳の抜けや条件の違い/,'訳の抜けや条件の違いが疑われる箇所があります。原文と見比べてください。','訳の抜け・条件の違いの疑い'],
    [/^文字を小さくしても/,'文字を小さくしても枠に収まらない箇所があります。訳文を短くするか、行の高さを広げてください。',''],
    [/^画像チェックで/,'画像チェックで、文字の収まりを目で確かめてほしい箇所があります。','文字の収まりを要確認'],
    [/^文字ごとの色や太字/,'文字ごとの色や太字が多い箇所は、書式を1種類にまとめました。','書式を1種類に統一']
];
function warnedItems(text){
    if(!placedWarnings.some(([test])=>test.test(text)))return [];
    if(text.startsWith('大幅な短縮'))return jumpTargets(bench,'heavyShortened');
    const from=text.indexOf('（'),to=text.lastIndexOf('）');
    if(from<0 || to<from)return [];
    const places='、'+text.slice(from+1,to).replace(/ ほか$/,'')+'、';
    return [...bench.items].filter(([,{sheet,state,shape}])=>places.includes('、'+bench.sheets[sheet].name+' '+(shape?shape.name:state.addr+'、'))).map(([id])=>id);
}
const warnedTotal=(text,found)=>Math.max(found.length,found.length && Number(text.match(/ (\d+) 件/)?.[1])||0);
// 警告で名指しされた枠に、シートと編集パネルの両方で印を付ける。
function flagItems(){
    bench.flags=new Map();
    for(const text of bench.report.warnings){
        const [,,label]=placedWarnings.find(([test])=>test.test(text))||[];
        if(label)for(const id of warnedItems(text))bench.flags.set(id,[...bench.flags.get(id)||[],label]);
    }
}
// 警告の中の場所を押すと、その枠を開ける。
function warningParts(text){
    const kind=placedWarnings.find(([test])=>test.test(text)),found=warnedItems(text);
    if(!found.length)return [serverText(text)].map(wording);
    const total=warnedTotal(text,found),shown=found.slice(0,12);
    const places=shown.map(id=>{
        return h('button',{type:'button',className:'badge','data-open':id,disabled:busy,onclick:()=>{closePop();openItem(id);}},bench.items.get(id).place,icon('caret-right'));
    });
    return [h('span',{textContent:t(kind[1])}),h('span',{className:'places'},places,total>shown.length && t('ほか {0} 件',total-shown.length))];
}
byId('benchPdfView').onclick=()=>{if(bench.view!=='pdf'){bench.view='pdf';drawBench();}};
byId('benchGridView').onclick=()=>{if(bench.view!=='grid'){bench.view='grid';drawBench();}};
function syncBench(){
    if(view!=='bench' || !bench)return;
    for(const control of benchPanel.querySelectorAll('[data-lock]'))control.disabled=busy;
    const apply=byId('benchApply');
    if(!inlineAsk)demote([byId('benchBoth')],Boolean(apply));
    if(apply){
        apply.disabled=busy || !bench.edits.size;
        say(apply.querySelector('span'),bench.edits.size>1?t('ExcelとPDFに反映（{0}件）',bench.edits.size):t('ExcelとPDFに反映'));
    }
}
window.addEventListener('busychange',syncBench);
window.addEventListener('language',()=>{if(view==='bench' && bench && !busy)drawBench();});
function zoomGroup(label,step,reset,resetTitle){
    const value=h('button',{type:'button',className:'btn ghost sm num',title:t(resetTitle),'aria-label':t(resetTitle),textContent:label,onclick:reset});
    return h('div',{className:'group bench-zoom'},iconButton('縮小','minus','sm',()=>step(-1)),value,iconButton('拡大','plus','sm',()=>step(1)));
}

/* ---- PDF の見比べ */
const pageSteps=[.25,.33,.5,.67,.8,1,1.25,1.5,2,3];
function drawPages(){
    const total=Math.max(bench.origPages.length,bench.finalPages.length);
    bench.page=Math.min(bench.page,total-1);
    const compare=!bench.single;
    const thumbs=h('div',{className:'thumbs','aria-label':t('ページ一覧')},Array.from({length:total},(_,i)=>{
        const url=bench.finalPages[i]||bench.origPages[i];
        const item=h('button',{type:'button','aria-label':t('{0} ページ',i+1),onclick:()=>{bench.page=i;drawPages();}},h('img',{src:url,alt:''}),h('span',{textContent:i+1}));
        item.setAttribute('aria-current',i===bench.page?'page':'false');
        return item;
    }));
    const from=bench.data.direction==='en_to_ja'?'EN':'JA',to=from==='JA'?'EN':'JA';
    const sheet=(url,label,code)=>h('figure',{},h('figcaption',{},t(label),' ',langBadge(code)),h('div',{className:'sheet-scroll'},url?h('img',{src:url,alt:t('{0} {1} ページ',t(label),bench.page+1)}):h('p',{className:'empty',textContent:t('このページはありません')})));
    const spread=h('div',{className:'spread'},compare && sheet(bench.origPages[bench.page],'原本',from),sheet(bench.finalPages[bench.page],'訳文',to));
    benchBody.replaceChildren(...(total>1?[thumbs]:[]),h('div',{className:'sheet-side'},benchNotice,spread));
    const prev=iconButton('前のページ','caret-left','sm',()=>{bench.page--;drawPages();}),next=iconButton('次のページ','caret-right','sm',()=>{bench.page++;drawPages();});
    prev.disabled=bench.page===0;
    next.disabled=bench.page>=total-1;
    const layout=h('div',{className:'seg',role:'group','aria-label':t('並べ方')},[[false,'並べて比較'],[true,'結果のみ']].map(([value,label])=>{
        const choice=h('button',{type:'button',textContent:t(label),onclick:()=>{bench.single=value;drawPages();}});
        choice.setAttribute('aria-pressed',String(bench.single===value));
        return choice;
    }));
    benchTools.replaceChildren(layout,h('div',{className:'group'},prev,h('span',{className:'num pages',textContent:(bench.page+1)+' / '+total}),next),h('div',{className:'group',id:'benchZoom'}));
    sizePages();
    const scrolls=[...spread.querySelectorAll('.sheet-scroll')];
    if(scrolls.length===2)for(const [a,b] of [scrolls,[...scrolls].reverse()])a.onscroll=()=>{
        if(Math.abs(b.scrollTop-a.scrollTop)>1)b.scrollTop=a.scrollTop;
        if(Math.abs(b.scrollLeft-a.scrollLeft)>1)b.scrollLeft=a.scrollLeft;
    };
}
function sizePages(){
    if(!bench || bench.view!=='pdf' || view!=='bench')return;
    const images=[...benchBody.querySelectorAll('.spread img')];
    let shown=1;
    for(const image of images){
        const fit=()=>{
            // 画像は 150 dpi。100% は画面の 96 dpi に合わせた実寸。
            const full=image.naturalWidth*96/150,room=image.parentElement.clientWidth-4;
            const scale=bench.zoom||Math.min(1.5,room/full);
            place(image,{width:Math.round(full*scale)+'px'});
            shown=scale;
            byId('benchZoom')?.replaceChildren(...zoomGroup(Math.round(scale*100)+'%',step=>{
                bench.zoom=nearest(pageSteps,shown,step);
                sizePages();
            },()=>{bench.zoom=0;sizePages();},'幅に合わせる').childNodes);
        };
        if(image.complete && image.naturalWidth)fit();
        else image.onload=fit;
    }
}
function nearest(steps,value,direction){
    const list=direction>0?steps:[...steps].reverse();
    return list.find(step=>direction>0?step>value*1.01:step<value*.99)||list.at(-1);
}
new ResizeObserver(()=>{if(view==='bench' && bench && !busy){if(bench.view==='pdf')sizePages();else if(!bench.gridZoom)drawSheet();}}).observe(benchBody);

/* ---- 方眼紙シート */
const inkMeasure=document.createElement('canvas').getContext('2d');
function measure(text,size,style){
    inkMeasure.font=(style.italic?'italic ':'')+(style.bold?'700 ':'400 ')+'100px '+style.family;
    return inkMeasure.measureText(text).width*size/100;
}
function wrapText(text,width,size,style){
    const lines=[];
    for(const line of text.split(/\r?\n/)){
        let current='';
        for(const piece of line.match(/[\u3000-\u9fff\uf900-\ufaff\uff00-\uffef]|[^\s\u3000-\u9fff\uf900-\ufaff\uff00-\uffef]+\s*|\s+/g)||['']){
            if(current && measure((current+piece).trimEnd(),size,style)>width){lines.push(current.trimEnd());current=piece.trimStart();}
            else current+=piece;
            while(measure(current.trimEnd(),size,style)>width && current.length>1){
                let cut=current.length-1;
                while(cut>1 && measure(current.slice(0,cut),size,style)>width)cut--;
                lines.push(current.slice(0,cut));
                current=current.slice(cut);
            }
        }
        lines.push(current.trimEnd());
    }
    return lines;
}
function svgNode(tag,attributes,...children){
    const node=document.createElementNS(svgSpace,tag);
    for(const [key,value] of Object.entries(attributes))if(value!==undefined && value!==null && value!==false)node.setAttribute(key,String(value));
    node.append(...children.filter(Boolean));
    return node;
}
function offsets(sizes){
    const list=[0];
    for(const size of sizes)list.push(list.at(-1)+size);
    return list;
}
const edgeWidths={hair:.25,thin:.75,dotted:.75,dashed:.75,dashDot:.75,dashDotDot:.75,medium:1.5,mediumDashed:1.5,mediumDashDot:1.5,mediumDashDotDot:1.5,slantDashDot:1.5,thick:2.25,double:.6};
const edgeDashes={hair:'1 1',dotted:'1 1.5',dashed:'3 2',mediumDashed:'5 3',dashDot:'4 2 1 2',mediumDashDot:'6 3 2 3',dashDotDot:'4 2 1 2 1 2',mediumDashDotDot:'6 3 2 3 2 3',slantDashDot:'6 3 2 3'};
function edgePath(paths,edge,x1,y1,x2,y2){
    if(!edge?.style || edge.style==='none')return;
    const key=edge.style+'|'+(edge.color||'#000000');
    const add=(a,b,c,d)=>paths.set(key,(paths.get(key)||'')+'M'+a+' '+b+'L'+c+' '+d);
    if(edge.style!=='double'){add(x1,y1,x2,y2);return;}
    const dx=x1===x2?.9:0,dy=x1===x2?0:.9;
    add(x1-dx,y1-dy,x2-dx,y2-dy);
    add(x1+dx,y1+dy,x2+dx,y2+dy);
}
// 手直し中の値を重ねた、今の枠の状態。
function merged(id,state){
    const edit=bench.edits.get(id);
    if(!edit)return state;
    const next={...state,pending:true};
    if(typeof edit.text==='string')next.text=edit.text;
    if(edit.fontSizePt){next.effectiveFontPt=edit.fontSizePt;next.sizePt=edit.fontSizePt;}
    if(typeof edit.wrap==='boolean')next.wrap=edit.wrap;
    if(typeof edit.shrinkToFit==='boolean')next.shrinkToFit=edit.shrinkToFit;
    if(edit.rowHeightPt)next.rowHeightPt=edit.rowHeightPt;
    return next;
}
function drawText(layer,cell,box,room){
    const pad=1.5,indent=(cell.indent||0)*6.75;
    const family='"'+(cell.font||'Yu Gothic UI').replace(/["\\]/g,'')+'","Yu Gothic UI",sans-serif';
    const style={family,bold:cell.bold,italic:cell.italic};
    let size=(cell.itemId?cell.effectiveFontPt:0)||cell.sizePt||11;
    const turn=cell.rotation||0,angle=turn===255?0:turn>90?turn-90:-turn;
    const sideways=Math.abs(angle)===90,width=(sideways?box.h:box.w)-pad*2-indent;
    let lines;
    if(turn===255)lines=Array.from(cell.text.replace(/\s/g,''));
    else if(cell.wrap || cell.multiline || /\n/.test(cell.text))lines=wrapText(cell.text,Math.max(4,width),size,style);
    else{
        lines=[cell.text];
        const wide=measure(cell.text,size,style);
        if((cell.shrinkToFit || cell.kind==='number') && wide>width)size*=Math.max(.3,width/wide);
    }
    const lead=size*1.2,tall=lines.length*lead;
    const general=!cell.align || cell.align==='general';
    const side=turn===255 || /center|distributed/i.test(cell.align||'')?'middle':cell.align==='right' || (general && cell.kind==='number')?'end':'start';
    const frame=sideways?{x:box.x+box.w/2-box.h/2,y:box.y+box.h/2-box.w/2,w:box.h,h:box.w}:box;
    const x=side==='middle'?frame.x+frame.w/2:side==='end'?frame.x+frame.w-pad-indent:frame.x+pad+indent;
    const top=cell.valign==='top'?frame.y+pad*.5:cell.valign==='center' || cell.valign==='distributed' || cell.valign==='justify' || angle?frame.y+(frame.h-tall)/2:frame.y+frame.h-tall-pad*.3;
    const text=svgNode('text',{'font-family':family,'font-size':size.toFixed(2),'font-weight':cell.bold && 700,'font-style':cell.italic && 'italic',fill:cell.color||'#000000','text-anchor':side,
        'text-decoration':[cell.underline && 'underline',cell.strike && 'line-through'].filter(Boolean).join(' ')||null,
        transform:angle?'rotate('+angle+' '+(box.x+box.w/2)+' '+(box.y+box.h/2)+')':null},
        ...lines.map((line,i)=>{
            const span=svgNode('tspan',{x:x.toFixed(2),y:(top+lead*i+size*.95).toFixed(2)});
            span.textContent=line;
            return span;
        }));
    const longest=Math.max(...lines.map(line=>measure(line,size,style)));
    if(!angle && (longest>room+1 || tall>box.h+size*.5)){
        const left=side==='end'?box.x+box.w-Math.max(room,box.w):side==='middle'?box.x+box.w/2-Math.max(room,box.w)/2:box.x;
        const clipId='cut-'+(++drawText.serial);
        layer.append(svgNode('clipPath',{id:clipId},svgNode('rect',{x:left,y:box.y,width:Math.max(room,box.w),height:box.h})));
        text.setAttribute('clip-path','url(#'+clipId+')');
    }
    layer.append(text);
}
drawText.serial=0;
function buildSheet(sheet){
    const x=offsets(sheet.colsPt),y=offsets(sheet.rowsPt),width=x.at(-1),height=y.at(-1);
    const svg=svgNode('svg',{class:'grid-sheet',viewBox:'0 0 '+width+' '+height,role:'group','aria-label':sheet.name});
    const lines=x.map(at=>'M'+at+' 0V'+height).join('')+y.map(at=>'M0 '+at+'H'+width).join('');
    svg.append(svgNode('path',{d:lines,stroke:'#e3e6ec','stroke-width':.4,fill:'none'}));
    const fills=svgNode('g',{}),edges=svgNode('g',{fill:'none'}),texts=svgNode('g',{}),zones=svgNode('g',{}),paths=new Map();
    for(const cell of sheet.cells){
        const box={x:x[cell.c-1],y:y[cell.r-1]};
        box.w=x[Math.min(x.length-1,cell.c-1+(cell.cs||1))]-box.x;
        box.h=y[Math.min(y.length-1,cell.r-1+(cell.rs||1))]-box.y;
        if(!(box.w>0 && box.h>0))continue;
        if(cell.fill)fills.append(svgNode('rect',{x:box.x,y:box.y,width:box.w,height:box.h,fill:cell.fill}));
        if(cell.borders){
            const [top,right,bottom,left]=cell.borders;
            edgePath(paths,top,box.x,box.y,box.x+box.w,box.y);
            edgePath(paths,right,box.x+box.w,box.y,box.x+box.w,box.y+box.h);
            edgePath(paths,bottom,box.x,box.y+box.h,box.x+box.w,box.y+box.h);
            edgePath(paths,left,box.x,box.y,box.x,box.y+box.h);
        }
        const state=cell.itemId?merged(cell.itemId,cell):cell;
        const frame=cell.itemId?visualBox(state,box,width):box;
        if(state.text)drawText(texts,state,state.align==='centerContinuous'?frame:box,Math.max(box.w,cell.effectiveWidthPt||(cell.wrap?0:width)));
        if(cell.itemId)zones.append(...zone(cell.itemId,state,frame,cell.addr));
    }
    for(const [key,d] of paths){
        const [style,color]=key.split('|');
        edges.append(svgNode('path',{d,stroke:color,'stroke-width':edgeWidths[style]||.75,'stroke-dasharray':edgeDashes[style]}));
    }
    for(const shape of sheet.shapes){
        const box={x:shape.xPt,y:shape.yPt,w:shape.widthPt,h:shape.heightPt};
        if(shape.kind==='line'){edges.append(svgNode('path',{d:'M'+box.x+' '+box.y+'l'+box.w+' '+box.h,stroke:'#666666','stroke-width':.75}));continue;}
        texts.append(svgNode('rect',{x:box.x,y:box.y,width:box.w,height:box.h,fill:shape.kind==='shape'?'#ffffff':'#f1f3f6',stroke:'#666666','stroke-width':.5}));
        const parts=shape.paragraphs||[];
        if(shape.kind!=='shape' && !parts.length){
            drawText(texts,{text:String(shape.kind==='chart'?t('グラフ'):t('画像')),sizePt:10,align:'center',valign:'center',color:'#5a6072'},box,box.w);
            continue;
        }
        let at=box.y+3;
        for(const part of parts){
            const state=part.itemId?merged(part.itemId,part):part;
            const size=state.effectiveFontPt||state.fontSizePt||9;
            const family='"Yu Gothic UI",sans-serif';
            const rows=wrapText(state.text||'',Math.max(4,box.w-8),size,{family});
            const area={x:box.x+2.5,y:at,w:box.w-5,h:Math.min(rows.length*size*1.2+2,Math.max(6,box.y+box.h-at))};
            if(state.text)drawText(texts,{...state,itemId:null,sizePt:size,wrap:true,valign:'top',font:'Yu Gothic UI'},area,area.w);
            if(part.itemId)zones.append(...zone(part.itemId,state,area,t('図形 {0}',shape.name)));
            at+=area.h;
        }
    }
    svg.append(fills,edges,texts,zones);
    const list=[...zones.querySelectorAll('.zone')];
    (list.find(item=>item.dataset.item===bench.selected)||list[0])?.setAttribute('tabindex','0');
    svg.onclick=event=>{const hit=event.target.closest('.zone');if(hit)selectItem(hit.dataset.item);};
    svg.onkeydown=event=>{
        const hit=event.target.closest('.zone');
        if(!hit)return;
        if(event.key==='Enter' || event.key===' '){event.preventDefault();selectItem(hit.dataset.item,true);return;}
        const move={ArrowRight:1,ArrowDown:1,ArrowLeft:-1,ArrowUp:-1}[event.key];
        if(!move)return;
        event.preventDefault();
        const next=list[(list.indexOf(hit)+move+list.length)%list.length];
        hit.setAttribute('tabindex','-1');
        next.setAttribute('tabindex','0');
        next.focus();
        next.scrollIntoView({block:'nearest',inline:'nearest'});
    };
    return {svg,width,height};
}
// 隣の空きマスへはみ出す文字は、見えている幅ぜんぶを 1 つの枠として囲み、押せるようにする。
function visualBox(state,box,width){
    const wide=state.effectiveWidthPt;
    if(!(wide>box.w+.5) || state.wrap || state.shrinkToFit || state.rotation)return box;
    const left=state.align==='right'?box.x+box.w-wide:state.align==='center'?box.x+(box.w-wide)/2:box.x;
    const from=Math.max(0,left);
    return {...box,x:from,w:Math.min(width,left+wide)-from};
}
function zone(id,state,box,place){
    const area={x:box.x,y:box.y,width:box.w,height:box.h};
    const over=state.overflow && !state.pending,warned=!over && bench.flags.has(id),corner=Math.min(8,box.w/3,box.h/2);
    return [state.adjusted && !over && !warned && svgNode('rect',{...area,class:'mark-adjusted'}),
        over && svgNode('rect',{...area,class:'mark-overflow'}),
        warned && svgNode('rect',{...area,class:'mark-check'}),
        warned && svgNode('path',{d:'M'+(box.x+box.w-corner)+' '+box.y+'h'+corner+'v'+corner+'z',class:'mark-corner'}),
        state.pending && svgNode('rect',{...area,class:'mark-pending'}),
        svgNode('rect',{...area,class:'zone'+(bench.selected===id?' picked':''),'data-item':id,tabindex:-1,role:'button',
            'aria-label':place+(over?' '+t('枠に収まっていません'):warned?' '+t('要確認'):'')+' '+clip(state.text||'',60)})].filter(Boolean);
}
function drawGrid(){
    if(!bench.sheets[bench.sheet])bench.sheet=0;
    const stage=h('div',{className:'sheet-stage',id:'sheetStage'});
    const tabs=h('div',{className:'sheet-tabs',role:'group','aria-label':t('シート')},bench.sheets.map((sheet,i)=>{
        const item=h('button',{type:'button',textContent:sheet.name,onclick:()=>{bench.sheet=i;closeCell();drawGrid();}});
        item.setAttribute('aria-pressed',String(i===bench.sheet));
        return item;
    }));
    benchBody.replaceChildren(h('div',{className:'sheet-side'},benchNotice,stage,tabs));
    const tuned=bench.report.adjustedCells>0;
    const marks=h('input',{type:'checkbox',role:'switch',checked:tuned && bench.marks,disabled:!tuned,onchange:event=>{bench.marks=event.target.checked;stage.classList.toggle('no-marks',!bench.marks);}});
    benchTools.replaceChildren(h('label',{className:'legend'},marks,h('span',{textContent:tuned?t('調整箇所を表示'):t('自動調整なし')})),h('div',{className:'group',id:'benchZoom'}));
    if(bench.items.get(bench.selected)?.sheet!==bench.sheet)bench.selected=null;
    if(bench.selected)drawCell();
    drawSheet();
    stage.querySelector('.zone.picked')?.scrollIntoView({block:'nearest',inline:'nearest'});
}
function drawSheet(){
    const stage=byId('sheetStage');
    if(!stage)return;
    const at={top:stage.scrollTop,left:stage.scrollLeft},focused=document.activeElement?.closest?.('.zone')?.dataset.item;
    const {svg,width}=buildSheet(bench.sheets[bench.sheet]);
    // 100% は 96 dpi の実寸（1pt = 4/3px）。はじめは編集パネルを除かない全体の幅に合わせ、パネルを開いても倍率を変えない。
    const scale=bench.gridZoom||Math.max(.5,Math.min(2,(benchBody.clientWidth-46)/(width*4/3)));
    svg.setAttribute('width',(width*4/3*scale).toFixed(1));
    stage.classList.toggle('no-marks',!bench.marks);
    // 枠を選んでも案内の場所は空けたままにして、シートの位置を動かさない。
    const guide=svg.querySelector('.zone') && h('p',{className:'sheet-hint'+(bench.selected?' off':'')},icon('info'),t('枠をクリックすると訳文や文字サイズを手直しできます'));
    stage.replaceChildren(...(guide?[guide]:[]),svg);
    stage.scrollTop=at.top;
    stage.scrollLeft=at.left;
    if(focused)svg.querySelector('.zone[tabindex="0"]')?.focus({preventScroll:true});
    byId('benchZoom').replaceChildren(...zoomGroup(Math.round(scale*100)+'%',step=>{
        bench.gridZoom=nearest([.5,.6,.75,.9,1,1.25,1.5,1.75,2],scale,step);
        drawSheet();
    },()=>{bench.gridZoom=0;drawSheet();},'幅に合わせる').childNodes);
}

/* ---- 枠の手直し */
const roleNames={table_label:t('見出し・項目'),body:t('本文'),note:t('注記'),title:t('表題')};
function selectItem(id,keyboard=false){
    if(busy)return;
    bench.selected=id;
    drawCell();
    drawSheet();
    byId('sheetStage').querySelector('.zone.picked')?.scrollIntoView({block:'nearest',inline:'nearest'});
    if(keyboard)byId('cellText').focus();
}
function jumpTo(jump,kind){
    if(busy)return;
    const list=jumpTargets(bench,kind),last=list.includes(bench.selected)?bench.selected:bench.jumps.get(jump);
    const id=list[(list.indexOf(last)+1)%list.length];
    bench.jumps.set(jump,id);
    openItem(id,'[data-jump='+jump+']');
}
// 押したボタンは描き直しで入れ替わるので、同じものを探してフォーカスを戻す。
function openItem(id,from='[data-flag]'){
    if(busy)return;
    const {sheet}=bench.items.get(id);
    if(bench.view==='grid' && bench.sheet===sheet){selectItem(id);return;}
    bench.selected=id;
    bench.sheet=sheet;
    if(bench.view==='grid'){drawGrid();return;}
    bench.view='grid';
    drawBench();
    const back=benchPanel.querySelector(from);
    (back?.checkVisibility()?back:byId('cellText')).focus({preventScroll:true});
}
function closeCell(){
    dropAsk(benchPanel);
    byId('cellPanel')?.remove();
    syncBench();
    const id=bench.selected;
    bench.selected=null;
    if(!id || !byId('sheetStage'))return;
    drawSheet();
    const back=[...benchBody.querySelectorAll('.zone')].find(item=>item.dataset.item===id);
    if(back){
        benchBody.querySelector('.zone[tabindex="0"]')?.setAttribute('tabindex','-1');
        back.setAttribute('tabindex','0');
        back.focus({preventScroll:true});
    }
}
let redrawTimer;
function editItem(id,key,value){
    const {state}=bench.items.get(id),before={text:state.text,fontSizePt:state.effectiveFontPt,wrap:state.wrap,shrinkToFit:state.shrinkToFit,rowHeightPt:state.rowHeightPt}[key];
    const edit={...bench.edits.get(id)};
    if(value===before)delete edit[key];
    else edit[key]=value;
    if(Object.keys(edit).length)bench.edits.set(id,edit);
    else bench.edits.delete(id);
    syncBench();
    clearTimeout(redrawTimer);
    redrawTimer=setTimeout(()=>{if(view==='bench')drawSheet();},120);
}
function stepper(label,value,step,min,max,onpick){
    const input=h('input',{type:'text',inputMode:'decimal',value:value??'','aria-label':t(label),'data-lock':''});
    const set=next=>{
        const number=Math.round(Math.max(min,Math.min(max,next))*4)/4;
        if(!Number.isFinite(number))return;
        input.value=number;
        onpick(number);
    };
    input.onchange=()=>{const next=Number(input.value.normalize('NFKC'));if(Number.isFinite(next) && next>0)set(next);else input.value=value??'';};
    input.onkeydown=event=>{
        if(event.key==='ArrowUp' || event.key==='ArrowDown'){event.preventDefault();set(Number(input.value)+(event.key==='ArrowUp'?step:-step));}
        if(event.key==='Enter'){event.preventDefault();input.blur();}
    };
    const minus=iconButton(t('{0}を下げる',t(label)),'minus','sm',()=>set(Number(input.value)-step)),plus=iconButton(t('{0}を上げる',t(label)),'plus','sm',()=>set(Number(input.value)+step));
    minus.dataset.lock=plus.dataset.lock='';
    return h('div',{className:'stepper'},minus,input,plus);
}
function drawCell(){
    byId('cellPanel')?.remove();
    const id=bench.selected,item=bench.items.get(id);
    if(!item)return;
    const {state}=item,now=merged(id,state);
    const text=h('textarea',{id:'cellText',className:'field',value:now.text||'',spellcheck:false,maxLength:32000,'data-lock':''});
    const count=h('small',{className:'num'});
    const tally=()=>{
        const length=text.value.length,budget=state.charBudget;
        say(count,budget?t('{0} 文字（1枠の目安 {1} 文字）',length,budget):t('{0} 文字',length));
        count.classList.toggle('over',Boolean(budget) && length>budget);
    };
    text.oninput=()=>{if(text.value.trim())editItem(id,'text',text.value);tally();};
    text.onkeydown=event=>{if(event.key==='Enter' && event.ctrlKey && !event.isComposing){event.preventDefault();void applyEdits();}};
    tally();
    const custom=h('input',{className:'field',maxLength:1000,placeholder:t('例: 略語を使わずに'),'aria-label':t('訳し方の指示'),'data-lock':''});
    const askCustom=()=>{if(custom.value.trim())void applyEdits({itemId:id,mode:'custom',instruction:custom.value.trim()});else custom.focus();};
    custom.onkeydown=event=>{if(event.key==='Enter' && !event.isComposing){event.preventDefault();askCustom();}};
    const lock=node=>{node.dataset.lock='';return node;};
    const previous=bench.previous.get(id);
    const toggleFor=(key,label,note)=>h('label',{className:'ctl'},h('span',{},t(label),note && h('br'),note && h('small',{textContent:t(note)})),
        h('input',{type:'checkbox',role:'switch',checked:Boolean(now[key]),'data-lock':'','data-cell':key,onchange:event=>editItem(id,key,event.target.checked)}));
    const size=Math.round((now.effectiveFontPt||now.sizePt||now.fontSizePt||11)*4)/4;
    const panel=h('div',{className:'drawer',id:'cellPanel',role:'region','aria-label':t('枠の手直し')},
        h('div',{className:'drawer-head'},h('h2',{textContent:item.place}),iconButton('編集パネルを閉じる','x','',closeCell)),
        h('div',{className:'drawer-body'},
            h('div',{className:'facts'},h('span',{className:'badge',textContent:roleNames[state.role]||(item.shape?t('図形の文字'):t('文字'))}),
                state.effectiveWidthPt && h('span',{className:'badge num',textContent:t('有効枠 {0} × {1}pt',Math.round(state.effectiveWidthPt),Math.round(state.effectiveHeightPt))}),
                state.overflow?h('span',{className:'badge warn'},icon('warning',true),t('枠に収まっていません')):state.adjusted && h('span',{className:'badge mark',textContent:t('自動調整あり')}),
                state.heavyShortened && h('span',{className:'badge warn'},icon('warning',true),t('大幅に短縮した訳')),
                ...(bench.flags.get(id)||[]).map(label=>h('span',{className:'badge warn'},icon('warning',true),t(label)))),
            h('label',{textContent:t('原文')}),h('p',{className:'quoted',textContent:state.source||''}),
            h('label',{htmlFor:'cellText',textContent:t('訳文')}),text,count,
            h('div',{className:'ai'},h('div',{className:'row'},
                lock(button('もっと短く訳す','scissors','outline sm',()=>applyEdits({itemId:id,mode:'shorter',instruction:''}))),
                lock(button('別の訳を提案','arrows-split','outline sm',()=>applyEdits({itemId:id,mode:'alternative',instruction:''})))),
                h('div',{className:'row nowrap'},custom,lock(iconButton('この指示で訳す','arrow-up','sm outline',askCustom))),
                previous!==undefined && previous!==now.text && lock(button('直前の訳に戻す','arrow-counter-clockwise','ghost sm',()=>{editItem(id,'text',previous);drawCell();}))),
            h('div',{},h('div',{className:'ctl'},h('span',{textContent:t('文字サイズ (pt)')}),stepper('文字サイズ',size,.5,4,96,value=>editItem(id,'fontSizePt',value))),
                toggleFor('wrap','折り返して全体を表示'),toggleFor('shrinkToFit','縮小して全体を表示'),
                item.cell && state.rowHeightPt>0 && h('div',{className:'ctl'},h('span',{textContent:t('行の高さ (pt)')}),stepper('行の高さ',Math.round(now.rowHeightPt*4)/4,1,3,409,value=>editItem(id,'rowHeightPt',value)))),
            lock(button('自動設定に戻す','arrow-counter-clockwise','ghost sm',()=>{
                const reset={text:null,fontSizePt:null,wrap:null,shrinkToFit:null};
                if(item.cell)reset.rowHeightPt=null;
                bench.edits.set(id,reset);
                void applyEdits();
            }))),
        h('div',{className:'drawer-foot'},button('ExcelとPDFに反映','check','primary',()=>applyEdits())));
    panel.querySelector('.drawer-foot button').id='benchApply';
    panel.onkeydown=event=>{if(event.key==='Escape' && !busy){event.preventDefault();event.stopPropagation();closeCell();}};
    benchBody.append(panel);
    syncBench();
}
async function applyEdits(aiAction){
    if(busy || !bench || (!bench.edits.size && !aiAction))return;
    const item=bench,seconds=h('span',{'aria-hidden':'true'}),line=h('span',{textContent:t('手直しを準備しています')}),spinner=icon('circle-notch');
    const cancel=h('button',{type:'button',className:'btn outline sm',textContent:t('キャンセル')});
    spinner.classList.add('spin');
    const body={workbenchId:item.data.workbenchId,edits:[...item.edits].map(([itemId,edit])=>({itemId,...edit}))};
    if(aiAction)body.aiAction=aiAction;
    const before=aiAction && merged(aiAction.itemId,item.items.get(aiAction.itemId).state).text;
    inlineAsk?.finish(false,false);
    benchNotice.dataset.kind='info';
    benchNotice.setAttribute('role','status');
    benchNotice.replaceChildren(spinner,h('span',{},line,seconds),cancel);
    startWork('手直しを反映しています',item.turn);
    work.marks.add(seconds);
    tickWork();
    let failure;
    try{
        const data=await runJob('xlsx-apply',body,answer=>say(line,waitLabel(answer)),cancel);
        if(leaving)return;
        fillBench(item,data);
        if(aiAction)item.previous.set(aiAction.itemId,before);
        drawBenchCard(item);
        toast(aiAction?'訳し直して、ExcelとPDFに反映しました':'ExcelとPDFに反映しました');
    }catch(error){failure=error;}
    finally{endWork();void refreshBridge();}
    if(leaving || bench!==item)return;
    if(view==='bench')drawBench();
    if(failure)showFailure(failure,benchNotice);
}
