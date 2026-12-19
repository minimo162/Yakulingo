window.addEventListener('load',async()=>{
    const {scenario,files}=pdfTest;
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
        check(!/Excel・CSV翻訳|画面範囲OCR|再翻訳|キャンセル|Markdown保存|拡大|段落編集|訳文を編集|閉じる|サムネイル/i.test(text),'printed controls');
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
                preset.value=name;theme.value=mode;syncTheme();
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
        const units=el('pdfUnits');
        change(units,units.value==='bn'?'oku':'bn');
        await pendingSettings;
        check((await api('settings')).unitMode===units.value&&el('units').value===units.value,'units');
        change(direction,'en_to_ja');
        const file=scenario==='layout'?'layout':scenario==='cancel'?'six':'mixed';
        load(file,scenario==='layout');
        await waitForDocument(({layout:2,six:6,mixed:4})[file]);
        const pdf=await import('/vendor/pdfjs/build/pdf.min.mjs');
        check(pdf.GlobalWorkerOptions.workerSrc==='/vendor/pdfjs/build/pdf.worker.compat.mjs','worker');
        if(scenario==='cancel'){
            click('pdfTranslate');
            await wait(()=>jobs.some(j=>j.data.pdf?.page===3)&&/3\s*\/\s*6/.test(panel.innerText),'progress');
            click('pdfCancel');
            await wait(()=>jobs.some(j=>j.data.status==='cancelled')&&!el('pdfTranslate').disabled,'cancel');
            check(jobs.some(j=>j.path==='/api/jobs/'+jobs.find(j=>j.data.id).data.id+'/cancel'),'cancel route');
            load('layout');
            await waitForDocument(2);
            await translate();
            return pass('cancel retry');
        }
        if(file==='mixed')check(/画像/.test(panel.innerText)&&/送信/.test(panel.innerText),'image notice');
        const answer=await translate(), pages=requests[0].pages;
        if(scenario==='warnings'){
            const status=el('status');
            check(status.checkVisibility()&&status.dataset.kind==='warn'&&status.innerText.includes('1、3 ページ'),'audit status');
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
            paragraph('p1-1').click();
            check(document.activeElement===el('pdfEdit')&&document.querySelector('main').inert,'drawer focus');
        };
        const close=id=>{
            if(id==='Escape')document.activeElement.dispatchEvent(new KeyboardEvent('keydown',{key:id,bubbles:true}));
            else click(id);
            check(!el('pdfDrawer').checkVisibility()&&document.activeElement===paragraph('p1-1'),'focus '+id);
        };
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
            const count=requests.length;
            click('pdfRetranslate');
            await wait(()=>el('pdfEdit').value===items[0].translation,'retranslation');
            if(requests.length>count)check(requests.at(-1).pages.flatMap(p=>p.paragraphs).length===1,'single paragraph');
            close('pdfDiscard');
            await outputs(false,items[0].translation);
            await outputs(true,items[0].translation);
        }
        const marker=scenario==='markup'?'<img src=x onerror=window.__x=1>':'EDITCANARY確認済 12.5%';
        open();
        el('pdfEdit').value=marker;
        el('pdfEdit').dispatchEvent(new Event('input',{bubbles:true}));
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
