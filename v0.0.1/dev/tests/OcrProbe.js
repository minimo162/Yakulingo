window.addEventListener('load',async()=>{
    const page=document.documentElement;
    const panel=byId('ocrPanel');
    const visible=el=>el && el.getClientRects().length>0 && getComputedStyle(el).visibility==='visible';
    const check=(ok,name)=>{if(!ok)throw Error(name);};
    const wait=async(test,name)=>{
        const start=performance.now();
        while(!test()){
            check(performance.now()-start<10000,name+' '+(busy?'busy':status.dataset.kind));
            // Match PdfProbe: virtual timers can otherwise outrun the real worker.
            if(busy)await (await send('/styles.css',{cache:'no-store'})).arrayBuffer();
            await new Promise(resolve=>setTimeout(resolve,30));
        }
    };
    const button=name=>[...panel.querySelectorAll('button')].find(el=>visible(el) && el.textContent.trim()===name);
    function click(name){
        const el=button(name);
        check(el && !el.disabled,'button '+name);
        el.click();
    }
    const preview=()=>[...panel.querySelectorAll('img')].find(visible);
    const status=byId('status');
    const revoked=new Set();
    const revoke=URL.revokeObjectURL.bind(URL);
    URL.revokeObjectURL=url=>{revoked.add(url);revoke(url);};
    function released(url){
        check(![...panel.querySelectorAll('img')].some(img=>img.src===url),'image retained');
        check(!url.startsWith('blob:') || revoked.has(url),'blob retained');
    }
    const send=window.fetch.bind(window);
    const jobs=[],cancels=[];
    let failure,captures=0,lastImage;
    window.fetch=async(path,options)=>{
        if(path==='/api/ocr/capture'){
            captures++;
            if(['capture_failed','selection_too_small','cancelled'].includes(failure))return Response.json({code:failure});
            const response=await send(path,options);
            lastImage=(await response.clone().json()).image;
            return response;
        }
        if(path==='/api/jobs/ocr'){
            const data=JSON.parse(options.body);
            jobs.push(data);
            if(failure)return Response.json({id:'a'.repeat(32)});
        }
        if(path==='/api/jobs/'+'a'.repeat(32) && failure)return Response.json({status:failure,code:failure});
        if(/^\/api\/jobs\/[a-f0-9]{32}\/cancel$/.test(path))cancels.push(path);
        return send(path,options);
    };
    function change(el,value){
        el.value=value;
        el.dispatchEvent(new Event('change',{bubbles:true}));
    }
    const shortcut=key=>document.dispatchEvent(new KeyboardEvent('keydown',{ctrlKey:true,key}));
    async function select(){
        check(visible(byId('ocrSelect')) && !byId('ocrSelect').disabled,'select');
        byId('ocrSelect').click();
        await wait(()=>preview()?.naturalWidth===720,'preview');
        const img=preview();
        check(img.naturalHeight===64 && /^(blob:|data:image\/png)/.test(img.src),'preview bytes');
        return img.src;
    }
    async function narrow(state){
        if(innerWidth>=768)return;
        const snapshot=page.cloneNode(true);
        snapshot.querySelectorAll('script').forEach(el=>el.remove());
        const frame=document.createElement('iframe');
        frame.width=390;
        frame.height=720;
        frame.style.border='0';
        const loaded=new Promise(resolve=>frame.onload=resolve);
        frame.srcdoc='<!doctype html>'+snapshot.outerHTML;
        document.body.append(frame);
        try{
            await loaded;
            const doc=frame.contentDocument;
            await doc.fonts.ready;
            const box=doc.getElementById('ocrPanel');
            if(state==='result'){
                const paragraph=doc.getElementById('ocrText');
                paragraph.textContent='長文の売上見通しと集計結果を照合してください。'.repeat(100);
                paragraph.scrollTop=paragraph.scrollHeight;
                check(paragraph.scrollTop>0 && paragraph.scrollWidth<=paragraph.clientWidth,'long result');
            }
            check(frame.contentWindow.innerWidth===390 && doc.documentElement.scrollWidth<=390 &&
                box.scrollWidth<=box.clientWidth,'390 '+state);
        }finally{frame.remove();}
    }
    function design(){
        const canvas=document.createElement('canvas').getContext('2d',{willReadFrequently:true});
        function light(color){
            canvas.fillStyle=color;
            canvas.fillRect(0,0,1,1);
            const [r,g,b]=Array.from(canvas.getImageData(0,0,1,1).data,v=>v/255).map(v=>v<=.04045?v/12.92:((v+.055)/1.055)**2.4);
            return .2126*r+.7152*g+.0722*b;
        }
        function ratio(a,b){
            const x=light(a),y=light(b);
            return (Math.max(x,y)+.05)/(Math.min(x,y)+.05);
        }
        const colors=sections[4].querySelectorAll('input[type=radio]');
        check(colors.length===6,'themes');
        for(const option of colors)for(const mode of ['light','dark']){
            probePreset(option.value);
            theme.value=mode;
            syncTheme();
            const css=getComputedStyle(panel);
            const color=key=>css.getPropertyValue('--'+key).trim();
            check(page.dataset.preset===option.value && page.dataset.theme===mode,'theme switch');
            for(const bg of ['surface','bg']){
                for(const [key,min] of [['line',3],['ink',4.5],['muted',3]]){
                    check(ratio(color(key),color(bg))>=min,'contrast '+key+' '+bg);
                }
            }
            for(const el of panel.querySelectorAll('button,[aria-pressed],p')){
                if(!visible(el))continue;
                const style=getComputedStyle(el);
                const bg=style.backgroundColor==='rgba(0, 0, 0, 0)'?color('surface'):style.backgroundColor;
                const muted=Math.abs(light(style.color)-light(color('muted')))<.0001;
                check(ratio(style.color,bg)>=(muted?3:4.5),'text '+el.id);
                check(style.transitionDuration.split(',').every(v=>parseFloat(v)===0),'motion');
            }
            check(page.scrollWidth<=innerWidth && panel.scrollWidth<=panel.clientWidth,'horizontal overflow');
        }
    }
    try{
        await wait(()=>!document.body.inert,'startup');
        const nav=document.querySelector('nav [data-view="3"]');
        if(innerWidth<768)byId('toggle').click();
        nav.click();
        check(visible(panel) && !nav.textContent.includes('予定'),'OCR navigation');
        check(visible(byId('options')) && visible(byId('style')),'options');
        change(direction,'en_to_ja');
        check(!visible(byId('style')),'direction');
        change(direction,'ja_to_en');
        change(byId('style'),'brief');
        check(visible(byId('unitMode')),'missing unitMode');
        change(byId('unitMode'),'bn');
        check(byId('units').value==='bn' && visible(byId('unitMode')),'units');
        check(button('画面範囲を選択'),'preview label');
        shortcut(',');
        const confirm=byId('ocrConfirm');
        check(visible(confirm) && confirm.checked,'default confirmation');
        if(motion.checked)motion.click();
        check(page.dataset.motion==='off','motion setting');
        confirm.click();
        await pendingSettings;
        shortcut('4');
        check(button('範囲を選択して送信') && /業務版\s*M365\s*Copilot/.test(panel.innerText) &&
            /数値/.test(panel.innerText) && !captures,'immediate notice');
        if(ocrScenario==='result'){
            shortcut(',');
            confirm.click();
        }
        await pendingSettings;
        shortcut('4');
        check(visible(panel),'Ctrl+4');
        if(ocrScenario==='result'){
            check(button('画面範囲を選択'),'preview restored');
            let url=await select();
            check(!jobs.length && /業務版\s*M365\s*Copilot/.test(panel.innerText) && /画像/.test(panel.innerText) && /送信/.test(panel.innerText),'consent');
            check(button('送信して翻訳') && button('範囲を選び直す'),'confirmation actions');
            design();
            await narrow('preview');
            click('キャンセル');
            released(url);
            check(!jobs.length && !preview(),'sent before confirmation');
            check(document.activeElement===byId('ocrSelect'),'cancel focus');
            url=await select();
            click('送信して翻訳');
            await wait(()=>button('原文') && !busy,'result');
            check(jobs.length===1 && jobs[0].image===lastImage && jobs[0].direction==='ja_to_en' && jobs[0].style==='brief' && jobs[0].unitMode==='bn','job payload');
            check(/数値|否定|要確認/.test(panel.innerText),'warning');
            for(const [name,shown,hidden] of [['原文','OCRINPUT','OCROUTPUT'],['訳文','OCROUTPUT','OCRINPUT']]){
                const peek=button(name);
                peek.focus();
                check(document.activeElement===peek && peek.tabIndex>=0,'keyboard');
                peek.click();
                check(peek.getAttribute('aria-pressed')==='true' && button(name==='原文'?'訳文':'原文').getAttribute('aria-pressed')==='false','pressed');
                check(panel.innerText.includes(shown) && !panel.innerText.includes(hidden),'peek');
            }
            const warning=byId('ocrWarning').innerText;
            check(warning && visible(byId('ocrWarning')),'visible warning');
            const group=button('原文').closest('[role=group]');
            check(group && group.contains(button('訳文')) && !group.contains(byId('ocrCopy')),'toggle group');
            if(innerWidth>=1024){
                const a=preview().getBoundingClientRect(),b=byId('ocrText').getBoundingClientRect();
                check((a.right<=b.left || b.right<=a.left) && a.top<b.bottom && b.top<a.bottom,'side by side');
            }
            let copied;
            Object.defineProperty(navigator,'clipboard',{value:{writeText:async text=>{copied=text;}}});
            click('訳文をコピー');
            await wait(()=>copied==='Sales 13% met the target OCROUTPUT','clipboard');
            await wait(()=>button('コピーしました'),'copy feedback');
            await wait(()=>button('訳文をコピー'),'copy restored');
            shortcut('1');
            source.value='other mode';
            shortcut('4');
            check(visible(byId('ocrWarning')) && byId('ocrWarning').innerText===warning,'warning after copy and return');
            shortcut(',');
            confirm.click();
            await pendingSettings;
            shortcut('4');
            check(button('範囲を選択して送信') && visible(byId('ocrHint')) && /業務版 M365 Copilot/.test(byId('ocrHint').innerText) &&
                /数値/.test(byId('ocrHint').innerText) && preview().src===url,'reselect destination');
            shortcut(',');
            confirm.click();
            await pendingSettings;
            shortcut('4');
            design();
            await narrow('result');
            byId('new').click();
            await answerDialog('cancel');
            const oldText={};
            for(const name of ['原文','訳文']){
                click(name);
                oldText[name]=byId('ocrText').innerText;
                check(oldText[name].includes(name==='原文'?'OCRINPUT':'OCROUTPUT'),'old '+name);
            }
            for(failure of ['cancelled','capture_failed']){
                const before=captures;
                click('範囲を選び直す');
                await wait(()=>captures===before+1 && !busy && ['warn','bad'].includes(status.dataset.kind),'reselect '+failure);
                check(preview()?.src===url && !revoked.has(url) && byId('ocrWarning').innerText===warning &&
                    visible(byId('ocrWarning')),'lost image or warning '+failure);
                for(const name of ['原文','訳文']){
                    click(name);
                    check(byId('ocrText').innerText===oldText[name],'lost '+name);
                }
            }
            failure=undefined;
            click('範囲を選び直す');
            await wait(()=>captures===5 && preview()?.src!==url && preview()?.naturalWidth===720,'reselect');
            released(url);
            url=preview().src;
            byId('new').click();
            await answerDialog('accept');
            released(url);
            check(visible(panel) && source.value==='other mode','OCR reset scope');
            shortcut('4');
            url=await select();
            window.dispatchEvent(new Event('pagehide'));
            released(url);
            check(jobs.length===1 && !source.value,'unexpected resubmit or retained source');
        }else if(ocrScenario==='cancel'){
            const url=await select();
            await wait(()=>jobs.length===1 && button('キャンセル') && !button('キャンセル').disabled,'immediate submit');
            check(!button('送信して翻訳'),'confirmation still shown');
            click('キャンセル');
            await wait(()=>cancels.length===1 && !busy && !preview(),'job cancel');
            released(url);
            check(document.activeElement===byId('ocrSelect'),'processing cancel focus');
        }else{
            const messages=new Set();
            for(failure of ['selection_too_small','cancelled','capture_failed','model_limit','signin_required','truncated','invalid_ocr_output','timeout']){
                const before=captures;
                byId('ocrSelect').click();
                await wait(()=>captures>before && !busy && ['warn','bad'].includes(status.dataset.kind),'error '+failure);
                check(visible(status) && /[ぁ-ん一-龯].*。.+。/.test(status.innerText),'recovery '+failure);
                messages.add(status.innerText);
            }
            check(messages.size===8,'indistinct failures');
        }
        check(!localStorage.length && !sessionStorage.length,'browser storage');
        page.dataset.ocrObserved='PASS '+ocrScenario;
    }catch(error){page.dataset.ocrObserved='FAIL '+error.message;}
});
