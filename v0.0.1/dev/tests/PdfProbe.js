window.addEventListener('load',async()=>{
    const {scenario,files}=pdfTest;
    const textRequests=[];
    const panel=sections[2], violations=[], jobs=[], requests=[];
    const check=(v,label)=>{if(!v)throw Error(label)};
    const el=id=>{const node=byId(id);check(node,'missing '+id);return node};
    const click=id=>{const n=el(id);check(n.checkVisibility()&&!n.disabled,'inactive '+id);n.click()};
    const change=(node,value)=>{node.value=value;node.dispatchEvent(new Event('change',{bubbles:true}))};
    const bytes=name=>Uint8Array.from(atob(files[name]),c=>c.charCodeAt(0));
    const wait=async(test,label)=>{
        const until=performance.now()+8000;
        while(!test()){
            check(performance.now()<until,label);
            await new Promise(resolve=>setTimeout(resolve,30));
        }
    };
    async function inspectNarrowLayout(state){
        if(innerWidth>=740)return;
        const snapshot=root.cloneNode(true);
        snapshot.querySelectorAll('script').forEach(script=>script.remove());
        const frame=document.createElement('iframe');
        frame.setAttribute('frameborder','0');
        frame.width=390;
        frame.height=720;
        const loaded=new Promise(resolve=>frame.onload=resolve);
        frame.srcdoc='<!doctype html>'+snapshot.outerHTML;
        document.body.append(frame);
        try{
            await loaded;
            const doc=frame.contentDocument;
            await doc.fonts.ready;
            check(frame.contentWindow.innerWidth===390&&doc.documentElement.scrollWidth<=390,'narrow '+state+' '+frame.contentWindow.innerWidth+'/'+doc.documentElement.scrollWidth);
            if(state==='drawer'){
                const sheet=doc.getElementById('pdfDrawer');
                const field=doc.getElementById('pdfEdit');
                field.value='日本語の長い訳文を確認し、元の段落に戻ります。'.repeat(60);
                const confirm=doc.getElementById('pdfConfirm');
                sheet.scrollTop=sheet.scrollHeight;
                const box=sheet.getBoundingClientRect(),button=confirm.getBoundingClientRect();
                check(box.left===0&&box.width===390&&box.bottom===720&&box.top>=0&&sheet.scrollWidth<=sheet.clientWidth,'390 sheet');
                check(button.bottom<=720&&button.top>=box.top&&field.scrollHeight>field.clientHeight,'390 scrolling');
            }
        }finally{frame.remove()}
    }
    const pass=detail=>{check(!violations.length,'CSP '+violations.join(','));root.dataset.observed='PASS '+detail};
    document.addEventListener('securitypolicyviolation',e=>violations.push(e.violatedDirective));
    const originalFetch=window.fetch;
    // Edge virtual time can expire before the real PDF worker responds.
    let active=true;
    async function holdForWorker(){
        while(active){
            const response=await originalFetch('/styles.css',{cache:'no-store'});
            await response.arrayBuffer();
            await new Promise(resolve=>setTimeout(resolve,10));
        }
    }
    const pending=holdForWorker();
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
        if(drop)el('pdfDrop').dispatchEvent(new DragEvent('drop',{bubbles:true,cancelable:true,dataTransfer:transfer}));
        else{
            const input=panel.querySelector('input[type=file]');
            input.files=transfer.files;
            input.dispatchEvent(new Event('change',{bubbles:true}));
        }
    };
    async function waitForDocument(count){
        const input=panel.querySelector('input[type=file]');
        if(input.disabled)await new Promise(resolve=>{
            const observer=new MutationObserver(()=>{
                if(!input.disabled){observer.disconnect();resolve()}
            });
            observer.observe(input,{attributes:true,attributeFilter:['disabled']});
        });
        check(thumbs().length===count&&!el('pdfTranslate').disabled,'document '+count+' got '+thumbs().length+' '+el('status').textContent);
    }
    const thumbs=()=>el('pdfThumbs').querySelectorAll('button');
    const preview=()=>el('pdfPreview');
    const paragraph=id=>preview().querySelector('[data-id="'+id+'"]');
    function editButton(){
        const part=paragraph('p1-1');
        const button=part.querySelector('button');
        check(!part.matches('button') && button?.innerText.trim()==='編集','edit affordance');
        return button;
    }
    const print=()=>el('pdfPrintView');
    const goto=async page=>{
        thumbs()[page-1].click();
        await wait(()=>thumbs()[page-1].matches('[aria-current]:not([aria-current=false])')&&+el('pdfPage').value===page,'thumb '+page);
    };
    async function translate(){
        const before=jobs.length;
        click('pdfTranslate');
        await wait(()=>jobs.slice(before).some(j=>j.data.status==='succeeded')&&!el('pdfTranslate').disabled,'translation');
        return jobs.slice(before).find(j=>j.data.status==='succeeded').data;
    }
    async function reextract(){
        const pdf=await import('/vendor/pdfjs/build/pdf.min.mjs');
        pdf.GlobalWorkerOptions.workerSrc='/vendor/pdfjs/build/pdf.worker.compat.mjs';
        const doc=await pdf.getDocument({data:bytes('printed'),isEvalSupported:false,cMapPacked:true,cMapUrl:'/vendor/pdfjs/cmaps/',wasmUrl:'/vendor/pdfjs/wasm/'}).promise;
        let text='';
        for(let i=1;i<=doc.numPages;i++){
            const page=await doc.getPage(i);
            text+=(await page.getTextContent()).items.map(item=>item.str).join('');
        }
        await doc.destroy();
        text=text.replace(/\s/g,'');
        check(text.includes('EDITCANARY確認済')&&text.includes('-37'),'printed text');
        check(text.includes('SOURCECANARY')===(scenario==='extract-compare'),'printed mode');
        check(!/Excel・CSV翻訳|画面範囲OCR|再翻訳|キャンセル|Markdown保存|拡大|編集|閉じる|サムネイル/i.test(text),'printed controls');
        pass('print '+encodeURIComponent(text.slice(0,240)));
    }
    function contrast(){
        const ctx=document.createElement('canvas').getContext('2d');
        function luminance(color){
            ctx.fillStyle=color;ctx.fillRect(0,0,1,1);
            const c=[...ctx.getImageData(0,0,1,1).data].map(v=>v/255).map(v=>v<=.04045?v/12.92:((v+.055)/1.055)**2.4);
            return .2126*c[0]+.7152*c[1]+.0722*c[2];
        }
        function ratio(a,b){
            const x=luminance(a),y=luminance(b);
            return (Math.max(x,y)+.05)/(Math.min(x,y)+.05);
        }
        function bg(n){
            const color=getComputedStyle(n).backgroundColor;
            return color==='rgba(0, 0, 0, 0)'?bg(n.parentElement):color;
        }
        const samples=[];
        motion.checked=false;
        for(const name of ['space','washi','grove','ocean','ember','iris']){
            for(const mode of ['light','dark']){
                probePreset(name);theme.value=mode;syncTheme();
                const values=[];
                for(const node of [paragraph('p1-1'),el('pdfDrawer'),el('pdfEdit')]){
                    const css=getComputedStyle(node),background=bg(node);
                    const line=ratio(css.getPropertyValue('--line'),background), body=ratio(css.color,background);
                    check(ratio(css.getPropertyValue('--muted'),background)>=3,'muted contrast '+name+mode);
                    check(line>=3&&body>=4.5,'contrast '+name+mode+' '+line+' '+body);
                    values.push(line.toFixed(2),body.toFixed(2));
                }
                samples.push(name+'-'+mode+'='+values.join('/'));
            }
        }
        return samples.join(' ');
    }
    const urls=new Map(),downloads=[];
    const create=URL.createObjectURL.bind(URL);
    URL.createObjectURL=blob=>{const url=create(blob);urls.set(url,blob);return url};
    document.addEventListener('click',event=>{
        const link=event.target.closest('a[download]');
        if(link){event.preventDefault();downloads.push({name:link.download,blob:urls.get(link.href)})}
    },true);
    const nativeClick=HTMLAnchorElement.prototype.click;
    HTMLAnchorElement.prototype.click=function(){
        if(this.isConnected)return nativeClick.call(this);
        downloads.push({name:this.download,blob:urls.get(this.href)});
    };
    let printed;
    window.print=()=>{printed=print().textContent};
    async function outputs(compare,marker){
        click(compare?'pdfCompare':'pdfResult');
        const valid=text=>text.includes(marker)&&text.includes('SOURCECANARY')===compare;
        check(valid(preview().innerText),'preview mode');
        check(valid(print().textContent),'stale print view');
        printed=undefined;
        click('pdfPrint');
        check(printed&&valid(printed),'print invocation');
        for(const ext of ['md','txt']){
            click(ext==='md'?'pdfMarkdown':'pdfText');
            const file=downloads.pop();
            check(file&&file.name==='sample_翻訳.'+ext&&file.blob instanceof Blob,'download '+ext);
            const text=await file.blob.text();
            check(valid(text)&&text.includes('-37')&&/(ページ\s*4|4\s*ページ|Page\s*4)/i.test(text),'content '+ext);
        }
    }
    try{
        await wait(()=>!document.body.inert,'ready');
        const {needsImage,exportText}=await import('/pdf-document.js');
        check(needsImage('?')&&needsImage('abcd\uFFFD\uE010')&&needsImage('ab\u0001')&&!needsImage('売上 15%'),'fallback thresholds');
        const sample=[{page:2,paragraphs:[{source:'source',translation:'# heading\n> quote'}]}];
        check(exportText(sample,false,true).includes('\\# heading\n\\> quote')&&exportText(sample,true,false).includes('source\r\n\r\n# heading'),'export escaping');
        if(scenario.startsWith('extract-'))return await reextract();
        buttons[2].click();
        check(!panel.hidden&&!buttons[2].textContent.includes('予定')&&/印刷/.test(panel.innerText)&&/レイアウト/.test(panel.innerText),'PDF entry');
        check(panel.querySelector('input[type=file][accept=".pdf,application/pdf"]'),'picker');
        check(root.scrollWidth<=innerWidth,'empty overflow');
        if(scenario==='errors'){
            await inspectNarrowLayout('empty');
            const messages=new Set();
            for(const [name,reason] of Object.entries({encrypted:/暗号|パスワード/,broken:/破損|壊|読み込め/,zero:/ページ/,large:/容量|サイズ|MB/})){
                load(name);
                await wait(()=>reason.test(panel.innerText)&&/。[^。\n]+。/.test(panel.innerText),'guidance '+name);
                const line=panel.innerText.split('\n').find(s=>reason.test(s)&&/。[^。]+。/.test(s));
                check(line&&root.scrollWidth<=innerWidth,'error layout '+name);
                messages.add(line);
            }
            check(messages.size===4,'distinct causes');
            await inspectNarrowLayout('error');
            load('mixed');
            await waitForDocument(4);
            return pass(encodeURIComponent([...messages].join('/')));
        }
        change(direction,'ja_to_en');
        check(direction.checkVisibility()&&el('style').checkVisibility(),'options');
        const units=el('unitMode');
        change(units,units.value==='bn'?'oku':'bn');
        await pendingSettings;
        check((await api('settings')).unitMode===units.value&&el('units').value===units.value,'units');
        if(scenario==='protect'){
            change(units,'oku');
            change(el('style'),'full');
            await pendingSettings;
        }else change(direction,'en_to_ja');
        if(scenario==='cancel'){
            load('six');
            click('pdfCancel');
            await wait(()=>!busy,'load cancel');
            check(!thumbs().length && el('pdfWorkspace').hidden,'cancelled document');
            load('mixed');
            await waitForDocument(4);
            click('pdfTranslate');
            check(/画像/.test(el('status').innerText),'image preparation');
            click('pdfCancel');
            await wait(()=>!busy,'image cancel');
            check(!requests.length && thumbs().length===4,'sent cancelled images');
        }
        const file=scenario==='layout'?'layout':scenario==='cancel'?'six':'mixed';
        load(file,scenario==='layout');
        await waitForDocument(({layout:2,six:6,mixed:4})[file]);
        const pdf=await import('/vendor/pdfjs/build/pdf.min.mjs');
        check(pdf.GlobalWorkerOptions.workerSrc==='/vendor/pdfjs/build/pdf.worker.compat.mjs','worker');
        if(scenario==='cancel'){
            click('pdfTranslate');
            await wait(()=>jobs.some(j=>j.data.pdf?.page===3)&&/3\s*\/\s*6/.test(panel.innerText),'progress');
            check(!el('pdfWorkspace').inert && el('pdfTranslate').disabled,'PDF busy lock');
            click('pdfNext');
            check(+el('pdfPage').value===2,'browse while translating');
            click('pdfActual');
            const width=el('pdfCanvas').getBoundingClientRect().width;
            click('pdfZoomIn');
            check(el('pdfCanvas').getBoundingClientRect().width>width,'zoom while translating');
            click('pdfCancel');
            await wait(()=>jobs.some(j=>j.data.status==='cancelled')&&!el('pdfTranslate').disabled,'cancel');
            check(jobs.some(j=>j.path==='/api/jobs/'+jobs.find(j=>j.data.id).data.id+'/cancel'),'cancel route');
            const partial=jobs.find(j=>j.data.status==='cancelled').data.partial;
            check(partial?.length===2,'completed pages after cancellation');
            for(const n of [1,2]){
                await goto(n);
                const item=partial[n-1].paragraphs[0];
                check(item.translation && paragraph('p'+n+'-1').innerText.includes(item.translation) &&
                    thumbs()[n-1].innerText.includes('翻訳済'),'partial '+n);
            }
            await goto(3);
            check(!preview().querySelector('[data-id]') && thumbs()[2].innerText.includes('未翻訳'),'unfinished page');
            load('layout');
            await answerDialog('accept');
            await waitForDocument(2);
            await translate();
            return pass('cancel partial=1,2 unfinished=3 retry=layout');
        }
        if(file==='mixed')check(/画像/.test(panel.innerText)&&/送信/.test(panel.innerText),'image notice');
        const answer=await translate(), pages=requests[0].pages;
        if(scenario==='warnings'){
            const status=el('pdfWarning');
            check(status.checkVisibility()&&status.dataset.kind==='warn'&&status.innerText.includes('1、3 ページ'),'audit status');
            const warning=status.innerText;
            buttons[1].click();
            buttons[2].click();
            check(status.checkVisibility() && status.innerText===warning,'audit return');
            for(const action of ['pdfMarkdown','pdfText','pdfPrint']){
                for(const decision of ['cancel','accept']){
                    printed=undefined;
                    click(action);
                    const prompt=el('ask').innerText;
                    check(/2\s*(件|ページ|か所)/.test(prompt) && /1\s*、\s*3/.test(prompt),'page list '+action);
                    check(!printed && !downloads.length,'premature output');
                    await answerDialog(decision);
                    if(decision==='cancel')check(!printed && !downloads.length,'declined '+action);
                    else{
                        const content=action==='pdfPrint'?printed:await downloads.pop().blob.text();
                        check(content.includes('-37') && !content.includes('編集済'),'approved '+action);
                    }
                }
            }
            const missing=answer.audit.missingPages;
            check(missing.length===1&&missing[0]===3&&answer.pages[2].mode==='image'&&!answer.pages[2].paragraphs.length,'missing image page');
            const [failed,normal]=answer.pages[0].paragraphs;
            check(failed.id==='p1-1'&&failed.issues.includes('translation_audit'),'numeric issue');
            check(normal.id==='p1-2'&&!normal.issues.length&&normal.translation.includes('-37'),'continued translation');
            const labels=Array.from(thumbs(),button=>{
                const label=button.querySelector('small');
                check(label&&label.checkVisibility(),'hidden page status');
                return label.innerText;
            });
            check(labels.join()==='要確認,翻訳済,要確認,翻訳済・画像','audit thumbnails '+labels.join());
            await goto(1);
            const mark=paragraph(failed.id).querySelector('small');
            check(mark&&mark.checkVisibility()&&mark.innerText==='要確認・数値または訳抜け','numeric warning');
            check(paragraph(normal.id).innerText.includes('-37')&&!paragraph(normal.id).innerText.includes('要確認'),'normal paragraph');
            await goto(3);
            const message='文字を読み取れませんでした。';
            check(preview().checkVisibility()&&preview().innerText.includes(message),'missing transcript warning');
            await goto(4);
            check(paragraph('p4-1').checkVisibility()&&!preview().innerText.includes(message),'normal transcript');
            await goto(1);
            editButton().click();
            click('pdfConfirm');
            check(thumbs()[0].innerText.includes('要確認') && paragraph(failed.id).innerText.includes('要確認'),'unchanged audit');
            check(el('pdfEdit').checkVisibility() && !el('pdfEdit').value && el('pdfEditStatus').innerText.includes('空'),'empty translation blocked');
            const review=[...el('pdfDrawer').querySelectorAll('button')].find(b=>b.innerText.trim()==='確認済みにする');
            check(review?.checkVisibility(),'explicit review');
            review.click();
            check(!thumbs()[0].innerText.includes('要確認') && !paragraph(failed.id).innerText.includes('要確認') &&
                thumbs()[2].innerText.includes('要確認'),'review only selected');
            check(thumbs()[0].innerText.includes('訳文なし'),'missing translation remains visible');
            click('pdfText');
            check(el('ask').innerText.includes('1、3'),'missing translation still reported');
            await answerDialog('cancel');
            editButton().click();
            el('pdfEdit').value='修正済み 12.5%';
            click('pdfConfirm');
            check(thumbs()[0].innerText.includes('翻訳済') && !status.innerText.includes('1、3'),'corrected page');
            return pass(failed.id+' '+failed.issues.join()+' missing='+missing.join()+' '+encodeURIComponent(labels.join()));
        }
        check(answer.pages.every(page=>page.paragraphs.length>0),'empty output page');
        check(requests[0].unitMode===units.value&&requests[0].direction===direction.value,'job options');
        check(answer.audit.inputParagraphs===answer.audit.outputParagraphs&&!answer.audit.missingPages.length,'audit');
        if(file==='layout'){
            const blocks=pages[0].paragraphs.map(p=>p.text);
            const labels=blocks.join(' ').match(/(?:Left|Right)\d+/g);
            const ten=Array.from({length:10},(_,i)=>i+1);
            check(labels.join()===['Left','Right'].flatMap(side=>ten.map(i=>side+i)).join()&&!blocks.some(t=>t.includes('Left')&&t.includes('Right')),'columns');
            const cells=pages[1].paragraphs.map(p=>p.text).join(' ').match(/(?:Item|Price|Total)\d/g);
            check(cells.join()===[1,2,3,4].flatMap(i=>['Item','Price','Total'].map(k=>k+i)).join(),'table');
            return pass(labels.join()+' '+cells.join());
        }
        check(pages.map(p=>p.mode).join()==='text,text,image,image'&&pages.every(p=>p.mode==='image'?p.image.startsWith('iVBOR'):!p.image),'fallback selection');
        check(answer.pages.map(p=>p.page).join()==='1,2,3,4','mixed order');
        check(thumbs()[0].innerText.includes('翻訳済')&&thumbs()[2].innerText.includes('画像'),'page status');
        check(pages[0].paragraphs.every(p=>p.itemCount>0&&p.bbox.width>0&&p.role),'block metadata');
        const items=answer.pages[0].paragraphs;
        check(items.length===2&&items[0].translation.includes('12.5%')&&items[1].translation.includes('-37')&&items.every(p=>!p.issues.length),'numbers');
        if(scenario==='preview'){
            await goto(2);
            const source=paragraph('p2-1').querySelector('.pdf-source');
            check(source.textContent==='売上 <b>15</b>%'&&!source.querySelector('b'),'source markup');
            return pass(encodeURIComponent(source.textContent+' '+items.map(p=>p.translation).join('/'))+' text,text,image,image');
        }
        await goto(1);
        const open=()=>{
            editButton().click();
            check(document.activeElement===el('pdfEdit')&&document.querySelector('main').inert,'drawer focus');
        };
        const dismiss=id=>{
            if(id==='Escape')document.activeElement.dispatchEvent(new KeyboardEvent('keydown',{key:id,bubbles:true}));
            else click(id);
        };
        const closed=id=>check(!el('pdfDrawer').checkVisibility()&&document.activeElement===editButton(),'focus '+id);
        const close=id=>{
            dismiss(id);
            closed(id);
        };
        const unloadBlocked=()=>!window.dispatchEvent(new Event('beforeunload',{cancelable:true}));
        if(scenario==='protect'){
            check(unloadBlocked(),'translated unload');
            const field=el('pdfEdit');
            for(const method of ['Escape','pdfShade','pdfClose','pdfDiscard']){
                open();
                field.value='draft';
                field.dispatchEvent(new Event('input',{bubbles:true}));
                dismiss(method);
                await answerDialog('cancel');
                check(field.checkVisibility() && field.value==='draft','lost draft '+method);
                dismiss(method);
                await answerDialog('accept');
                closed(method);
            }
            const run=requests[0];
            check(run.direction==='ja_to_en' && run.style==='full' && run.unitMode==='oku','original conditions');
            const warning=el('pdfWarning');
            const mismatch=()=>warning.checkVisibility() && /条件/.test(warning.innerText);
            for(const [control,value] of [[el('style'),'brief'],[direction,'en_to_ja'],[units,'bn']]){
                const original=control.value;
                change(control,value);
                check(mismatch() && /全文/.test(warning.innerText) && /億円|oku/.test(warning.innerText),'mismatch '+control.id);
                change(control,original);
                check(!mismatch(),'restored '+control.id);
            }
            change(el('style'),'brief');
            change(direction,'en_to_ja');
            change(units,'bn');
            await pendingSettings;
            open();
            click('pdfRetranslate');
            await wait(()=>textRequests.length && !busy,'paragraph job');
            const sent=textRequests[0];
            check(sent.text===items[0].source && sent.direction===run.direction && sent.style===run.style &&
                sent.unitMode===run.unitMode && !el('pdfEditStatus').textContent,'inherited options');
            field.value=items[0].translation;
            close('pdfDiscard');
        }
        let samples='';
        if(scenario==='edit'){
            click('pdfNext');check(+el('pdfPage').value===2,'next');
            click('pdfPrev');check(+el('pdfPage').value===1,'prev');
            change(el('pdfPage'),'2');check(thumbs()[1].matches('[aria-current]:not([aria-current=false])'),'direct');
            await goto(1);
            const width=()=>el('pdfCanvas').getBoundingClientRect().width;
            click('pdfActual');const original=width();
            click('pdfZoomIn');check(width()>original,'zoom in');
            const enlarged=width();
            click('pdfZoomOut');check(width()<enlarged,'zoom out');
            click('pdfFit');check(width()>0&&width()<=el('pdfCanvas').parentElement.clientWidth+1,'fit');
            click('pdfActual');check(width()===original&&original>0,'actual');
            for(const id of ['Escape','pdfShade','pdfClose','pdfDiscard']){open();close(id)}
            open();
            samples=contrast();
            await inspectNarrowLayout('drawer');
            const box=el('pdfDrawer').getBoundingClientRect();
            check(box.width>0&&box.left>=0&&box.top>=0&&Math.abs(box.right-innerWidth)<=1&&root.scrollWidth<=innerWidth,'drawer bounds '+[innerWidth,root.clientWidth,root.scrollWidth,box.left,box.right,box.top].join('/'));
            check(innerWidth<740?box.left<=1&&Math.abs(box.bottom-innerHeight)<=1:box.left>0,'drawer position');
            if(innerWidth>=740&&innerWidth<1024){
                const frame=document.createElement('iframe');
                frame.width='1100';frame.height='800';document.body.append(frame);
                const doc=frame.contentDocument;
                const sheet=document.querySelector('link[rel=stylesheet]').cloneNode();
                const loaded=new Promise((resolve,reject)=>{sheet.onload=resolve;sheet.onerror=reject});
                doc.head.append(sheet);
                doc.body.append(el('pdfDrawer').cloneNode(true));
                await loaded;
                const wide=doc.getElementById('pdfDrawer').getBoundingClientRect().width;
                frame.remove();
                check(box.width<wide,'drawer did not shrink '+box.width+'/'+wide);
            }
            el('pdfEdit').value='old draft';
            click('pdfRetranslate');
            await answerDialog('cancel');
            check(!textRequests.length && el('pdfEdit').value==='old draft','overwrite refused');
            click('pdfRetranslate');
            await answerDialog('accept');
            await wait(()=>el('pdfEdit').value===items[0].translation,'retranslation');
            check(requests.length===1 && textRequests.length===1 && textRequests[0].text===items[0].source,'single paragraph');
            close('pdfDiscard');
            await outputs(false,items[0].translation);
            await outputs(true,items[0].translation);
        }
        const marker=scenario==='markup'?'<img src=x onerror=window.__x=1>':'EDITCANARY確認済 12.5%';
        open();
        el('pdfEdit').value=marker;
        el('pdfEdit').dispatchEvent(new Event('input',{bubbles:true}));
        if(scenario==='protect'){
            el('pdfEdit').dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',ctrlKey:true,bubbles:true,cancelable:true}));
            closed('Ctrl+Enter');
            const kept=()=>thumbs().length===4 && preview().innerText.includes(marker) && paragraph('p1-1').innerText.includes('編集済');
            check(kept() && unloadBlocked(),'edited unload');
            const range=new Range();
            const translation=[...paragraph('p1-1').querySelectorAll('span')].find(s=>s.textContent===marker);
            check(translation && getComputedStyle(translation).userSelect!=='none','selectable text');
            range.selectNodeContents(translation);
            window.getSelection().removeAllRanges();
            window.getSelection().addRange(range);
            check(window.getSelection().toString()===marker,'selection');
            window.getSelection().removeAllRanges();
            for(const action of [()=>load('layout'),()=>load('layout',true),()=>click('pdfTranslate')]){
                action();
                await wait(()=>el('ask').open,'replace confirmation');
                await answerDialog('cancel');
                check(kept() && requests.length===1 && !busy,'declined replacement');
            }
            for(const [name,drop] of [['broken',false],['large',true],['encrypted',true],['zero',false]]){
                load(name,drop);
                const failed=()=>!busy && el('status').dataset.kind==='bad' && el('status').checkVisibility();
                await wait(()=>el('ask').open || failed(),'replacement '+name);
                if(el('ask').open)await answerDialog('accept');
                await wait(failed,'rejected '+name);
                check(kept(),'lost edit '+name);
                click('pdfMarkdown');
                const file=downloads.pop();
                check(file.name==='sample_翻訳.md' && (await file.blob.text()).includes(marker),'lost export '+name);
            }
            buttons[0].click();
            source.value='keep text';
            buttons[2].click();
            click('new');
            await answerDialog('cancel');
            check(kept(),'reset declined');
            click('new');
            await answerDialog('accept');
            await wait(()=>!thumbs().length,'reset accepted');
            check(!panel.hidden && el('pdfWorkspace').hidden && !preview().textContent && !print().textContent &&
                !unloadBlocked() && source.value==='keep text','PDF reset scope');
            return pass('EDITCANARY md broken/large/encrypted/zero 4 pages '+textRequests[0].direction+'/'+textRequests[0].style+'/'+textRequests[0].unitMode+' reset=PDF');
        }
        close('pdfConfirm');
        if(scenario==='markup'){
            click('pdfResult');
            for(const node of [preview(),print()])check(node.textContent.includes(marker)&&!node.querySelector('img'),'translation markup');
            check(window.__x===undefined,'executed markup');
        }else if(scenario==='edit'){
            await outputs(true,marker);await outputs(false,marker);
            check(!preview().innerText.includes(items[0].translation)&&!print().textContent.includes(items[0].translation),'stale translation');
        }else{
            click(scenario==='compare'?'pdfCompare':'pdfResult');
            click('pdfPrint');
            check(printed.includes(marker),'print marker');
        }
        for(const store of [localStorage,sessionStorage]){
            for(const key of Object.keys(store))check(!/SOURCECANARY|TARGETCANARY|EDITCANARY/.test(key+store.getItem(key)),'storage');
        }
        pass(innerWidth+' '+samples);
    }catch(error){root.dataset.observed='FAIL '+encodeURIComponent(error.message)}
    finally{active=false;await pending}
});
