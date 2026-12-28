// 仮想時間は、本物の PDF 処理や起動の読み込みが答える前に尽きることがある。読まれた時点から通信を続けて進み方をそろえる。
const pdfHold={active:true,fetch:window.fetch.bind(window)};
// 通信で仮想時間を止めている間、画面のない Edge は描画の合図を長く出さないことがある。PDF の描画は時計で進める。
window.requestAnimationFrame=step=>setTimeout(()=>step(performance.now()),16);
window.cancelAnimationFrame=clearTimeout;
pdfHold.done=(async()=>{
    while(pdfHold.active){
        // ジョブの返事待ちは画面側の時計で進むので、通信は 1 回で足りる。
        for(let i=0;i<(busy?1:5);i++)await (await pdfHold.fetch('/styles.css',{cache:'no-store'})).arrayBuffer();
        await new Promise(resolve=>setTimeout(resolve,10));
    }
})();
window.addEventListener('load',async()=>{
    const {scenario,files}=pdfTest;
    const violations=[],jobs=[],requests=[],textRequests=[];
    const check=(v,label)=>{if(!v)throw Error(label);};
    const el=id=>{const node=byId(id);check(node,'missing '+id);return node;};
    const click=id=>{const n=el(id);check(n.checkVisibility() && !n.disabled,'inactive '+id);n.click();};
    const all=(selector,scope=document)=>[...scope.querySelectorAll(selector)];
    const bytes=name=>Uint8Array.from(atob(files[name]),c=>c.charCodeAt(0));
    const wait=async(test,label,limit=20000)=>{
        const until=performance.now()+limit;
        while(!test()){
            check(performance.now()<until,label+' busy='+busy+' '+el('status').innerText+el('pdfWarning').innerText);
            await new Promise(resolve=>setTimeout(resolve,30));
        }
    };
    // 500px より狭い表示は、同じ画面を枠に写して測る。
    async function inspectNarrow(state){
        const copy=root.cloneNode(true),frame=document.createElement('iframe');
        for(const node of all('script,iframe',copy))node.remove();
        frame.setAttribute('frameborder','0');
        frame.width=390;
        frame.height=720;
        place(frame,{position:'fixed'});
        const loaded=new Promise(resolve=>{frame.onload=resolve;});
        frame.srcdoc='<!doctype html>'+copy.outerHTML;
        document.body.append(frame);
        try{
            await loaded;
            const page=frame.contentDocument;
            const rules=new frame.contentWindow.CSSStyleSheet();
            rules.replaceSync([...looks.cssRules].map(rule=>rule.cssText).join('\n'));
            page.adoptedStyleSheets=[rules];
            await page.fonts.ready;
            for(const motion of page.getAnimations())if(motion.effect.getTiming().iterations!==Infinity)motion.finish();
            check(frame.contentWindow.innerWidth===390 && page.documentElement.scrollWidth<=390 && page.documentElement.scrollHeight<=720,'narrow '+state+' '+page.documentElement.scrollWidth);
            const box=id=>page.getElementById(id).getBoundingClientRect();
            if(state==='viewer')for(const id of ['pdfBack','pdfExport','pdfCompare','pdfNext'])check(box(id).width>0 && box(id).left>=0 && box(id).right<=390,'narrow '+id);
            if(state!=='drawer')return;
            const sheet=page.getElementById('pdfDrawer'),field=page.getElementById('pdfEdit');
            field.value='日本語の長い訳文を確認し、元の段落に戻ります。'.repeat(60);
            const rect=box('pdfDrawer'),confirm=box('pdfConfirm');
            check(rect.left===0 && rect.width===390 && Math.abs(rect.bottom-720)<=1 && rect.top>=0 && sheet.scrollWidth<=sheet.clientWidth,'390 sheet');
            check(confirm.bottom<=720 && confirm.top>=rect.top && field.scrollHeight>field.clientHeight,'390 scrolling');
        }finally{frame.remove();}
    }
    const pass=detail=>{check(!violations.length,'CSP '+violations.join(','));root.dataset.observed='PASS '+detail;};
    document.addEventListener('securitypolicyviolation',e=>violations.push(e.effectiveDirective));
    new ReportingObserver(list=>{for(const item of list)violations.push(item.body.effectiveDirective);},{types:['csp-violation'],buffered:true}).observe();
    window.addEventListener('unhandledrejection',event=>violations.push('rejection '+event.reason?.message));
    const originalFetch=window.fetch;
    window.fetch=async(url,opts)=>{
        const path=new URL(url,location.href).pathname;
        if(path==='/api/jobs/text')textRequests.push(JSON.parse(opts.body));
        if(path==='/api/jobs/pdf')requests.push(JSON.parse(opts.body));
        const response=await originalFetch(url,opts);
        if(path.startsWith('/api/jobs/'))jobs.push({path,data:await response.clone().json()});
        return response;
    };
    const load=(name,drop=false)=>{
        const transfer=new DataTransfer();
        transfer.items.add(new File([name==='large'?new Uint8Array(45*1024*1024+1):bytes(name)],'sample.pdf',{type:'application/pdf'}));
        if(drop){document.body.dispatchEvent(new DragEvent('drop',{bubbles:true,cancelable:true,dataTransfer:transfer}));return;}
        el('file').files=transfer.files;
        el('file').dispatchEvent(new Event('change',{bubbles:true}));
    };
    const ready=count=>wait(()=>attachment?.doc?.pages.length===count && !attachment.pending,'document '+count,15000);
    const thumbs=()=>all('button',el('pdfThumbs'));
    const completed=(page,state='翻訳済')=>{
        const button=thumbs()[page-1];
        const visible=el('surface').clientWidth>739;
        return button.title===state && button.textContent.trim()===String(page) &&
            button.checkVisibility()===visible && button.querySelector('span').checkVisibility()===visible;
    };
    const preview=()=>el('pdfPreview');
    const paragraph=id=>preview().querySelector('[data-id="'+id+'"]');
    const print=()=>el('pdfPrintView');
    const drawn=page=>wait(()=>el('pdfTarget').dataset.drawn===String(page) && all('.zone',el('pdfHits')).length,'typeset '+page);
    const editButton=()=>{
        const target=paragraph('p1-1')?.querySelector('button');
        check(target?.innerText.trim()==='編集' && target.getAttribute('aria-label')==='段落 1 を編集','edit affordance');
        return target;
    };
    const goto=async page=>{
        thumbs()[page-1].click();
        await wait(()=>thumbs()[page-1].getAttribute('aria-current')==='page' && +el('pdfPage').value===page,'thumb '+page);
    };
    async function translate(){
        const before=jobs.length;
        click('send');
        check(view==='pdf' && busy,'viewer opened');
        await wait(()=>!busy,'translation');
        const done=jobs.slice(before).find(j=>j.data.status==='succeeded');
        check(done,'job '+el('pdfWarning').innerText);
        return done.data;
    }
    async function reextract(){
        const pdf=await import('/vendor/pdfjs/build/pdf.min.mjs');
        pdf.GlobalWorkerOptions.workerSrc='/vendor/pdfjs/build/pdf.worker.compat.mjs';
        const doc=await pdf.getDocument({data:bytes('printed'),isEvalSupported:false,cMapPacked:true,cMapUrl:'/vendor/pdfjs/cmaps/',wasmUrl:'/vendor/pdfjs/wasm/'}).promise;
        let text='';
        for(let i=1;i<=doc.numPages;i++)text+=(await (await doc.getPage(i)).getTextContent()).items.map(item=>item.str).join('');
        await doc.destroy();
        text=text.replace(/\s/g,'');
        check(text.includes('EDITCANARY確認済') && text.includes('-37'),'printed text');
        check(text.includes('SOURCECANARY')===(scenario==='extract-compare'),'printed mode');
        check(!/並べて比較|結果のみ|スナップショット|新しく翻訳|履歴|設定|訳し直す|キャンセル|Markdown|拡大|編集|閉じる|書き出し/i.test(text),'printed controls');
        pass('print '+encodeURIComponent(text.slice(0,240)));
    }
    function contrast(){
        const ctx=document.createElement('canvas').getContext('2d',{willReadFrequently:true});
        const luminance=color=>{
            ctx.fillStyle=color;
            ctx.fillRect(0,0,1,1);
            const c=[...ctx.getImageData(0,0,1,1).data].map(v=>v/255).map(v=>v<=.04045?v/12.92:((v+.055)/1.055)**2.4);
            return .2126*c[0]+.7152*c[1]+.0722*c[2];
        };
        const ratio=(a,b)=>{const x=luminance(a),y=luminance(b);return (Math.max(x,y)+.05)/(Math.min(x,y)+.05);};
        const bg=n=>{const color=getComputedStyle(n).backgroundColor;return color==='rgba(0, 0, 0, 0)'?bg(n.parentElement):color;};
        const samples=[],saved={...prefs};
        prefs.motion='off';
        for(const name of ['space','washi','grove','ocean','ember','iris'])for(const mode of ['light','dark']){
            prefs.preset=name;
            prefs.theme=mode;
            syncTheme();
            const values=[];
            for(const node of [paragraph('p1-1'),el('pdfDrawer'),el('pdfEdit')]){
                const css=getComputedStyle(node),background=bg(node);
                const line=ratio(css.getPropertyValue('--line'),background),body=ratio(css.color,background);
                check(ratio(css.getPropertyValue('--muted'),background)>=3 && line>=3 && body>=4.5,'contrast '+name+mode+' '+line+' '+body);
                values.push(line.toFixed(2),body.toFixed(2));
            }
            samples.push(name+'-'+mode+'='+values.join('/'));
        }
        prefs=saved;
        syncTheme();
        return samples.join(' ');
    }
    const urls=new Map(),downloads=[];
    const create=URL.createObjectURL.bind(URL);
    URL.createObjectURL=blob=>{const url=create(blob);urls.set(url,blob);return url;};
    HTMLAnchorElement.prototype.click=function(){downloads.push({name:this.download,blob:urls.get(this.href)});};
    let printed;
    window.print=()=>{printed=print().textContent;};
    const menuNames={md:'Markdown (.md)',txt:'テキスト (.txt)',print:'印刷・文字を選べるPDF',again:'もう一度翻訳する'};
    function more(kind){
        el('pdfMore').closedAt=0;
        click('pdfMore');
        const item=all('.pop .item').find(row=>row.querySelector('span>span').textContent===menuNames[kind]);
        check(item && !item.disabled,'menu '+kind);
        item.click();
    }
    async function outputs(compare,marker){
        click(compare?'pdfCompare':'pdfResult');
        const valid=text=>text.includes(marker) && text.includes('SOURCECANARY')===compare;
        check(valid(print().textContent),'stale print view');
        printed=undefined;
        more('print');
        check(printed && valid(printed),'print invocation');
        for(const ext of ['md','txt']){
            more(ext);
            const file=downloads.pop();
            check(file?.name==='sample_翻訳.'+ext && file.blob instanceof Blob,'download '+ext);
            const text=await file.blob.text();
            check(valid(text) && text.includes('-37') && /ページ 4/.test(text),'content '+ext);
        }
    }
    async function exportFile(){
        click('pdfExport');
        await wait(()=>downloads.length && !el('pdfExport').disabled,'PDF export');
        const file=downloads.pop();
        check(file.name==='sample_翻訳.pdf' && file.blob.type==='application/pdf' && (await file.blob.slice(0,5).text())==='%PDF-','PDF file');
        // 書き出した PDF を開き直し、ページ数と寸法が原文のままであることを確かめる。
        const pdf=await import('/vendor/pdfjs/build/pdf.min.mjs');
        const made=await pdf.getDocument({data:new Uint8Array(await file.blob.arrayBuffer()),isEvalSupported:false}).promise;
        const size=(await made.getPage(1)).getViewport({scale:1}),count=made.numPages;
        await made.destroy();
        check(Math.abs(size.width-600)<1 && Math.abs(size.height-800)<1,'PDF page size '+size.width+'x'+size.height);
        return count;
    }
    const unloadBlocked=()=>!window.dispatchEvent(new Event('beforeunload',{cancelable:true}));
    try{
        await wait(()=>!document.body.inert && handlers.pdf,'ready');
        const {needsImage,exportText}=await import('/pdf-document.js');
        check(needsImage('?') && needsImage('abcd�') && needsImage('ab\u0001') && !needsImage('売上 15%'),'fallback thresholds');
        const sample=[{page:2,paragraphs:[{source:'source',translation:'# heading\n> quote'}]}];
        check(exportText(sample,false,true).includes('\\# heading\n\\> quote') && exportText(sample,true,false).includes('source\r\n\r\n# heading'),'export escaping');
        if(scenario.startsWith('extract-'))return await reextract();
        if(byId('onboarding').open)byId('dismissIntro').click();
        await pendingSettings;
        check(el('file').accept.includes('.pdf') && !el('pdfPanel').checkVisibility(),'picker');
        if(scenario==='errors'){
            const messages=new Set();
            for(const [name,reason] of Object.entries({encrypted:/暗号化|パスワード/,broken:/破損/,zero:/1 ページ以上/,large:/45 MB/})){
                load(name);
                await wait(()=>reason.test(el('status').innerText) && /。[^。\n]+。/.test(el('status').innerText),'guidance '+name);
                check(!attachment && el('source').checkVisibility() && root.scrollWidth<=innerWidth,'error layout '+name);
                messages.add(el('status').innerText);
            }
            check(messages.size===4 && !requests.length,'distinct causes');
            await inspectNarrow('error');
            load('mixed');
            await ready(4);
            check(/4 ページ/.test(el('attachNote').innerText) && /3、4 ページ/.test(el('status').innerText) && /画像のまま/.test(el('status').innerText),'image notice '+el('status').innerText);
            click('attachView');
            check(view==='pdf' && thumbs().length===4 && !el('pdfTarget').checkVisibility() && !el('pdfExports').checkVisibility(),'original only');
            await inspectNarrow('original');
            click('pdfBack');
            click('detach');
            check(!attachment && !requests.length,'detached');
            return pass(encodeURIComponent([...messages].join('/')));
        }
        await setPref('unitMode','bn');
        if(scenario!=='protect')pickSource('en');
        else{
            pickSource('ja');
            await setPref('unitMode','oku');
        }
        check(byId('langBar').checkVisibility(),'options');
        if(scenario==='cancel'){
            load('six');
            check(attachment.pending && el('send').disabled,'send while loading');
            click('detach');
            check(!attachment,'load cancelled');
            load('mixed');
            await ready(4);
            click('send');
            check(/画像を準備/.test(el('pdfWarning').innerText),'image preparation '+el('pdfWarning').innerText);
            click('pdfCancel');
            await wait(()=>!busy,'image cancel');
            check(!requests.length && thumbs().length===4 && /キャンセルしました/.test(el('pdfWarning').innerText) && el('pdfWarning').querySelector('button'),'sent cancelled images');
            click('pdfBack');
        }
        const file=scenario==='layout'?'layout':scenario==='cancel'?'six':'mixed';
        load(file,scenario==='layout');
        await ready(({layout:2,six:6,mixed:4})[file]);
        const pdf=await import('/vendor/pdfjs/build/pdf.min.mjs');
        check(pdf.GlobalWorkerOptions.workerSrc==='/vendor/pdfjs/build/pdf.worker.compat.mjs','worker');
        if(scenario==='cancel'){
            click('send');
            await wait(()=>jobs.some(j=>j.data.pdf?.page===3) && /ページ 3 \/ 6/.test(el('pdfWarning').innerText),'progress');
            click('pdfNext');
            check(+el('pdfPage').value===2,'browse while translating');
            click('pdfActual');
            const width=el('pdfCanvas').getBoundingClientRect().width;
            click('pdfZoomIn');
            check(el('pdfCanvas').getBoundingClientRect().width>width,'zoom while translating');
            check(!el('pdfExports').checkVisibility() && !el('send').checkVisibility(),'busy lock');
            click('pdfCancel');
            await wait(()=>jobs.some(j=>j.data.status==='cancelled') && !busy,'cancel');
            const partial=jobs.find(j=>j.data.status==='cancelled').data.partial;
            check(partial?.length===2,'completed pages after cancellation');
            click('pdfTextMode');
            for(const n of [1,2]){
                await goto(n);
                const item=partial[n-1].paragraphs[0];
                check(item.translation && paragraph('p'+n+'-1').innerText.includes(item.translation) && completed(n,'翻訳済・画像'),'partial '+n);
            }
            await goto(3);
            check(!preview().querySelector('[data-id]') && thumbs()[2].innerText.includes('未翻訳'),'unfinished page');
            click('pdfBack');
            check(/途中までの訳/.test(chat.turns.at(-1).card.innerText) && /キャンセルしました/.test(chat.turns.at(-1).card.innerText),'partial card');
            load('layout');
            await ready(2);
            await translate();
            check(thumbs().length===2 && chat.turns.length===3,'retry document');
            return pass('cancel partial=1,2 unfinished=3 retry=layout');
        }
        if(file==='mixed')check(/画像のまま業務版 M365 Copilot に送信/.test(el('status').innerText),'image notice');
        const answer=await translate(),pages=requests[0].pages;
        if(scenario==='warnings'){
            const status=el('pdfWarning');
            check(status.checkVisibility() && status.dataset.kind==='warn' && status.innerText.includes('1、3 ページ'),'audit status');
            const warning=status.innerText;
            click('pdfBack');
            check(/要確認 2 ページ/.test(chat.turns.at(-1).card.innerText),'audit card');
            all('button',chat.turns.at(-1).card).find(b=>b.innerText.trim()==='原文と並べて見る').click();
            check(status.checkVisibility() && status.innerText===warning,'audit return');
            for(const kind of ['md','txt','print','pdf'])for(const decision of ['cancel','accept']){
                printed=undefined;
                if(kind==='pdf')click('pdfExport');
                else more(kind);
                const prompt=el('ask').innerText;
                check(/2 件/.test(prompt) && /1、3 ページ/.test(prompt),'page list '+kind);
                check(!printed && !downloads.length,'premature output');
                await answerDialog(decision);
                if(decision==='cancel'){check(!printed && !downloads.length,'declined '+kind);continue;}
                await wait(()=>printed || downloads.length,'approved '+kind);
                if(kind==='pdf'){check(downloads.pop().name==='sample_翻訳.pdf','approved pdf');continue;}
                const content=kind==='print'?printed:await downloads.pop().blob.text();
                check(content.includes('-37') && !content.includes('編集済'),'approved '+kind);
            }
            await wait(()=>!el('pdfExport').disabled,'export finished');
            const missing=answer.audit.missingPages;
            check(missing.length===1 && missing[0]===3 && answer.pages[2].mode==='image' && !answer.pages[2].paragraphs.length,'missing image page');
            const [failed,normal]=answer.pages[0].paragraphs;
            check(failed.id==='p1-1' && failed.issues.includes('translation_audit'),'numeric issue');
            check(normal.id==='p1-2' && !normal.issues.length && normal.translation.includes('-37'),'continued translation');
            const labels=thumbs().map(button=>button.title);
            for(const n of [1,3]){
                const label=thumbs()[n-1].querySelector('small');
                check(label?.checkVisibility() && label.innerText==='要確認','hidden page status '+n);
            }
            check(completed(2) && completed(4,'翻訳済・画像'),'normal thumbnails');
            check(labels.join()==='要確認,翻訳済,要確認,翻訳済・画像','audit thumbnails '+labels.join());
            await goto(1);
            await drawn(1);
            check(el('pdfHits').querySelector('.zone.issue[data-part=p1-1]') && !el('pdfHits').querySelector('.issue[data-part=p1-2]'),'marked zone');
            click('pdfTextMode');
            const mark=paragraph(failed.id).querySelector('small');
            check(mark?.checkVisibility() && mark.innerText==='要確認・数値または訳抜け','numeric warning');
            check(paragraph(normal.id).innerText.includes('-37') && !paragraph(normal.id).innerText.includes('要確認'),'normal paragraph');
            await goto(3);
            const message='文字を読み取れませんでした。';
            check(preview().innerText.includes(message),'missing transcript warning');
            await goto(4);
            check(paragraph('p4-1').checkVisibility() && !preview().innerText.includes(message),'normal transcript');
            await goto(1);
            editButton().click();
            click('pdfConfirm');
            check(thumbs()[0].innerText.includes('要確認') && paragraph(failed.id).innerText.includes('要確認'),'unchanged audit');
            check(el('pdfEdit').checkVisibility() && !el('pdfEdit').value && el('pdfEditStatus').innerText.includes('空'),'empty translation blocked');
            click('pdfReviewed');
            check(!thumbs()[0].innerText.includes('要確認') && !paragraph(failed.id).innerText.includes('要確認') && thumbs()[2].innerText.includes('要確認'),'review only selected');
            check(thumbs()[0].innerText.includes('訳文なし'),'missing translation remains visible');
            more('txt');
            check(el('ask').innerText.includes('1、3'),'missing translation still reported');
            await answerDialog('cancel');
            editButton().click();
            el('pdfEdit').value='修正済み 12.5%';
            click('pdfConfirm');
            check(completed(1) && !status.innerText.includes('1、3'),'corrected page');
            return pass(failed.id+' '+failed.issues.join()+' missing='+missing.join()+' '+encodeURIComponent(labels.join()));
        }
        check(answer.pages.every(page=>page.paragraphs.length>0),'empty output page');
        check(requests[0].unitMode===prefs.unitMode && requests[0].direction===(scenario==='protect'?'ja_to_en':'en_to_ja') && requests[0].name==='sample.pdf','job options');
        check(answer.audit.inputParagraphs===answer.audit.outputParagraphs && !answer.audit.missingPages.length,'audit');
        if(file==='layout'){
            const blocks=pages[0].paragraphs.map(p=>p.text);
            const labels=blocks.join(' ').match(/(?:Left|Right)\d+/g);
            const ten=Array.from({length:10},(_,i)=>i+1);
            check(labels.join()===['Left','Right'].flatMap(side=>ten.map(i=>side+i)).join() && !blocks.some(t=>t.includes('Left') && t.includes('Right')),'columns');
            const cells=pages[1].paragraphs.map(p=>p.text).join(' ').match(/(?:Item|Price|Total)\d/g);
            check(cells.join()===[1,2,3,4].flatMap(i=>['Item','Price','Total'].map(k=>k+i)).join(),'table');
            check(pages[1].paragraphs.some(p=>/Item1 \| Price1 \| Total1/.test(p.text)) && pages.every(p=>p.paragraphs.every(part=>!('lines' in part))),'table rows');
            // 訳文は、元の段と表の枠のあった場所に置く。
            await drawn(1);
            const zones=()=>all('.zone',el('pdfHits')).map(node=>({x:+node.getAttribute('x'),y:+node.getAttribute('y'),w:+node.getAttribute('width'),h:+node.getAttribute('height'),part:node.dataset.part}));
            const left=zones().filter(z=>z.part==='p1-1'),right=zones().filter(z=>z.part==='p1-2');
            check(left.length && right.length && left.every(z=>z.x<200) && right.every(z=>z.x>300),'typeset columns');
            check(left.every(a=>right.every(b=>a.y+a.h<=b.y || b.y+b.h<=a.y || a.x+a.w<=b.x)),'overlapping column targets');
            await goto(2);
            await drawn(2);
            check(new Set(zones().map(z=>Math.round(z.x/60))).size>=3 && zones().length>=12,'typeset cells '+zones().length);
            const count=await exportFile();
            check(count===2,'exported pages '+count);
            await goto(1);
            await drawn(1);
            el('pdfHits').querySelector('.zone').dispatchEvent(new MouseEvent('click',{bubbles:true}));
            check(el('pdfDrawer').checkVisibility() && document.activeElement===el('pdfEdit'),'edit from the page');
            el('pdfEdit').value='一行にまとめた訳文';
            click('pdfConfirm');
            await wait(()=>/改行の数が原文と違う/.test(el('pdfPageNote').innerText),'line note');
            return pass(labels.join()+' '+cells.join());
        }
        check(pages.map(p=>p.mode).join()==='text,text,image,image' && pages.every(p=>p.mode==='image'?p.image.startsWith('iVBOR'):!p.image),'fallback selection');
        check(answer.pages.map(p=>p.page).join()==='1,2,3,4','mixed order');
        check(completed(1) && completed(3,'翻訳済・画像'),'page status');
        check(pages[0].paragraphs.every(p=>p.itemCount>0 && p.bbox.width>0 && p.role),'block metadata');
        const items=answer.pages[0].paragraphs;
        check(items.length===2 && items[0].translation.includes('12.5%') && items[1].translation.includes('-37') && items.every(p=>!p.issues.length),'numbers');
        check(el('pdfPaper').checkVisibility() && el('pdfTarget').checkVisibility() && el('pdfCompare').getAttribute('aria-pressed')==='true','comparison');
        await goto(1);
        await drawn(1);
        const synced=[el('pdfCanvas'),el('pdfTyped')].map(node=>node.getBoundingClientRect().width);
        check(synced[0]===synced[1] && synced[0]>0,'same size');
        click('pdfTextMode');
        check(!el('pdfZoom').checkVisibility() && !el('pdfTarget').checkVisibility(),'text mode');
        if(scenario==='preview'){
            await goto(2);
            const source=paragraph('p2-1').querySelector('.pdf-source');
            check(source.textContent==='売上 <b>15</b>%' && !source.querySelector('b'),'source markup');
            return pass(encodeURIComponent(source.textContent+' '+items.map(p=>p.translation).join('/'))+' text,text,image,image');
        }
        const open=()=>{
            paragraph('p1-1').click();
            check(document.activeElement===el('pdfEdit') && el('frame').inert && el('pdfSource').textContent===items[0].source,'drawer focus');
        };
        const dismiss=id=>{
            if(id==='Escape')document.activeElement.dispatchEvent(new KeyboardEvent('keydown',{key:id,bubbles:true}));
            else click(id);
        };
        const closed=id=>check(!el('pdfDrawer').checkVisibility() && !el('frame').inert && document.activeElement===editButton(),'focus '+id);
        const close=id=>{dismiss(id);closed(id);};
        if(scenario==='protect'){
            check(unloadBlocked(),'translated unload');
            const field=el('pdfEdit');
            for(const method of ['Escape','pdfShade','pdfClose','pdfDiscard']){
                open();
                field.value='draft';
                dismiss(method);
                await answerInline(el('pdfDrawer'),'変更を破棄',method==='Escape'?'escape':'cancel');
                check(field.checkVisibility() && field.value==='draft','lost draft '+method);
                dismiss(method);
                await answerInline(el('pdfDrawer'),'変更を破棄','accept');
                closed(method);
            }
            const run=requests[0];
            check(run.direction==='ja_to_en' && run.style==='full' && run.unitMode==='oku','original conditions');
            // 後から条件を変えても、段落の訳し直しは文書を訳したときの条件を使う。
            pickSource('en');
            setPref('plainStyle','brief');
            await setPref('unitMode','bn');
            open();
            click('pdfRetranslate');
            await wait(()=>textRequests.length && !busy,'paragraph job');
            const sent=textRequests[0];
            check(sent.text===items[0].source && sent.direction===run.direction && sent.style===run.style && sent.unitMode===run.unitMode && !el('pdfEditStatus').textContent,'inherited options');
            field.value=items[0].translation;
            close('pdfDiscard');
        }
        let samples='';
        if(scenario==='edit'){
            click('pdfNext');
            check(+el('pdfPage').value===2,'next');
            click('pdfPrev');
            check(+el('pdfPage').value===1 && el('pdfPrev').disabled,'prev');
            el('pdfPage').value='2';
            el('pdfPage').dispatchEvent(new Event('change',{bubbles:true}));
            check(thumbs()[1].getAttribute('aria-current')==='page','direct');
            click('pdfCompare');
            await goto(1);
            const width=()=>el('pdfCanvas').getBoundingClientRect().width;
            click('pdfActual');
            const original=width();
            check(original===800 && el('pdfActual').innerText==='100%','actual '+original);
            click('pdfZoomIn');
            const enlarged=width();
            check(enlarged>original,'zoom in');
            click('pdfZoomOut');
            check(width()<enlarged,'zoom out');
            click('pdfFit');
            check(width()>0 && width()<=el('pdfCanvas').parentElement.clientWidth+1,'fit');
            await inspectNarrow('viewer');
            click('pdfTextMode');
            for(const id of ['Escape','pdfShade','pdfClose','pdfDiscard']){open();close(id);}
            open();
            samples=contrast();
            await inspectNarrow('drawer');
            for(const motion of el('pdfDrawer').getAnimations())motion.finish();
            const box=el('pdfDrawer').getBoundingClientRect();
            check(box.width>0 && box.left>=0 && box.top>=0 && Math.abs(box.right-innerWidth)<=1 && root.scrollWidth<=innerWidth,'drawer bounds '+[innerWidth,box.left,box.right,box.top].join('/'));
            check(innerWidth<740?box.left<=1 && Math.abs(box.bottom-innerHeight)<=1:box.width===(innerWidth<1024?340:384),'drawer position '+box.width);
            el('pdfEdit').value='old draft';
            click('pdfRetranslate');
            await answerInline(el('pdfDrawer'),'訳し直す','cancel');
            check(!textRequests.length && el('pdfEdit').value==='old draft','overwrite refused');
            click('pdfRetranslate');
            await answerInline(el('pdfDrawer'),'訳し直す','accept');
            await wait(()=>el('pdfEdit').value===items[0].translation && !busy,'retranslation');
            check(requests.length===1 && textRequests.length===1 && textRequests[0].text===items[0].source,'single paragraph');
            close('pdfDiscard');
            await outputs(false,items[0].translation);
            await outputs(true,items[0].translation);
            check(!unloadBlocked(),'saved document');
            click('pdfTextMode');
        }
        const marker=scenario==='markup'?'<img src=x onerror=window.__x=1>':'EDITCANARY確認済 12.5%';
        open();
        el('pdfEdit').value=marker;
        if(scenario==='protect'){
            el('pdfEdit').dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',ctrlKey:true,bubbles:true,cancelable:true}));
            closed('Ctrl+Enter');
            const kept=()=>thumbs().length===4 && paragraph('p1-1').innerText.includes(marker) && paragraph('p1-1').innerText.includes('編集済');
            check(kept() && unloadBlocked(),'edited unload');
            const range=new Range(),translation=all('span',paragraph('p1-1')).find(s=>s.textContent===marker);
            range.selectNodeContents(translation);
            window.getSelection().removeAllRanges();
            window.getSelection().addRange(range);
            check(window.getSelection().toString()===marker && getComputedStyle(translation).userSelect!=='none','selection');
            window.getSelection().removeAllRanges();
            more('again');
            await answerDialog('cancel');
            check(kept() && requests.length===1 && !busy,'declined replacement');
            // 別の PDF を選んでも、手直しした文書は会話のカードに残る。
            const card=chat.turns.at(-1).card;
            for(const [name,drop] of [['broken',false],['large',true],['encrypted',true],['zero',false]]){
                load(name,drop);
                await wait(()=>!attachment && ['bad','warn'].includes(el('status').dataset.kind) && el('status').checkVisibility(),'rejected '+name);
                all('button',card).find(b=>b.innerText.trim()==='原文と並べて見る').click();
                check(view==='pdf' && kept(),'lost edit '+name);
                more('md');
                const file=downloads.pop();
                check(file.name==='sample_翻訳.md' && (await file.blob.text()).includes(marker),'lost export '+name);
                report('');
            }
            open();
            el('pdfEdit').value=marker+'。';
            click('pdfConfirm');
            check(unloadBlocked(),'edited again');
            const document_=chat;
            newChat();
            check(view==='chat' && chat!==document_ && unloadBlocked(),'new chat keeps the document');
            for(const action of ['cancel','accept']){
                const removing=removeChat(document_);
                await answerDialog(action);
                await removing;
                check(chats.includes(document_)===(action==='cancel') && unloadBlocked()===(action==='cancel'),'delete '+action);
            }
            check(!thumbs().length && !preview().textContent && !print().textContent && !el('pdfSource').textContent,'released document');
            return pass('EDITCANARY md broken/large/encrypted/zero 4 pages '+textRequests[0].direction+'/'+textRequests[0].style+'/'+textRequests[0].unitMode);
        }
        close('pdfConfirm');
        // 表示言語を切り替えても、文書の中身と段落の名前を除いて日本語が残らない。戻すと元の画面になる。
        const wording=()=>all('#pdfPanel,#pdfPanel *').filter(node=>!node.closest('.pdf-part>span,#pdfPrintView,#pdfEdit,#pdfOriginal,textarea,.zone,script')).flatMap(node=>[...node.childNodes].filter(item=>item.nodeType===3).map(item=>item.data)
            .concat(['aria-label','title','placeholder','alt'].map(key=>node.getAttribute(key)||'')));
        const shownJapanese=wording().join('\n');
        // 印刷を取り出す回は、紙に出す前の仮想時間を使わない。
        if(!['compare','result'].includes(scenario)){
            setPref('uiLang','en');
            const left=wording().filter(text=>/[ぁ-んァ-ヶ一-龯]/.test(text));
            check(!left.length,'Japanese left '+left.slice(0,6).join(' | '));
            setPref('uiLang','ja');
            check(wording().join('\n')===shownJapanese,'Japanese restored');
            await pendingSettings;
        }
        if(scenario==='markup'){
            check(preview().textContent.includes(marker) && !preview().querySelector('img'),'translation markup');
            click('pdfResult');
            check(print().textContent.includes(marker) && !print().querySelector('img') && window.__x===undefined,'executed markup');
            await wait(()=>all('.zone',el('pdfHits')).some(zone=>zone.getAttribute('aria-label').includes(marker)),'typeset markup');
        }else if(scenario==='edit'){
            await outputs(true,marker);
            await outputs(false,marker);
            check(!print().textContent.includes(items[0].translation),'stale translation');
            check(await exportFile()===4,'exported pages');
        }else{
            click(scenario==='compare'?'pdfCompare':'pdfResult');
            more('print');
            check(printed.includes(marker),'print marker');
        }
        check(!localStorage.length && !sessionStorage.length,'storage');
        check(!all('[style]').length,'style attributes '+all('[style]').map(node=>node.tagName+'#'+node.id).join());
        pass(innerWidth+' '+samples);
    }catch(error){root.dataset.observed='FAIL '+encodeURIComponent(error.message+' '+violations.join());}
    finally{
        pdfHold.active=false;
        leaving=true;
        await pdfHold.done;
        // 残りの仮想時間は描かずに終わらせる。印刷を取り出す回だけは画面を残す。
        if(!['compare','result'].includes(scenario))document.body.hidden=true;
    }
});
