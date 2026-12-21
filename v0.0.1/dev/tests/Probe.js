window.addEventListener('load',async()=>{
    const page=document.documentElement;
    function check(value,message){if(!value)throw new Error(message);}
    const change=(control,value)=>{
        control.value=value;
        control.dispatchEvent(new Event('change',{bubbles:true}));
    };
    const wait=async(test,label)=>{
        const start=performance.now();
        while(!test()){
            check(performance.now()-start<8000,label+' busy='+busy+' status='+byId('status').dataset.kind);
            await new Promise(resolve=>setTimeout(resolve,40));
        }
    };
    async function inspectSettings(press){
        page.dataset.observed='FAIL settings incomplete';
        const send=window.fetch.bind(window);
        const settings=sections[4];
        let glossaryError,updateStatus='current',applied=false,applyError=false;
        window.fetch=async(path,options)=>{
            if(path==='/api/glossary' && glossaryError)return Response.json({code:glossaryError},{status:400});
            if(path==='/api/update/check'){
                if(updateStatus==='update_network')return Response.json({code:updateStatus},{status:503});
                return Response.json({status:updateStatus,version:updateStatus==='available'?'0.0.2':'0.0.1'});
            }
            if(path==='/api/update/apply'){
                applied=true;
                if(applyError)return Response.json({code:'update_failed'},{status:500});
                return Response.json({status:'pending',version:'0.0.2'});
            }
            return send(path,options);
        };
        try{
            await api('glossary',{source:'合成語',target:'First'},'POST');
            const guidance=new Set();
            for(const [code,pattern] of [['invalid_term',/入力/],['term_conflict',/重複|登録済|すでに|既に/],['invalid_glossary',/読み込|読込/]]){
                glossaryError=code==='invalid_glossary'?code:undefined;
                if(code==='invalid_glossary'){
                    press('1');
                    press(',');
                }else{
                    byId('term').value=code==='invalid_term'?' ':'合成語';
                    byId('target').value='Synthetic';
                    byId('save').click();
                }
                const message=()=>[...settings.querySelectorAll('[role=alert],[role=status]')].find(n=>
                    n.checkVisibility() && pattern.test(n.innerText) && byId('termForm').compareDocumentPosition(n)&Node.DOCUMENT_POSITION_FOLLOWING &&
                    n.compareDocumentPosition(byId('check'))&Node.DOCUMENT_POSITION_FOLLOWING);
                await wait(message,code);
                guidance.add(message().innerText);
            }
            check(guidance.size===3,'distinct glossary errors');
            glossaryError=undefined;
            press('1');
            press(',');
            const remove=()=>settings.querySelector('button[aria-label="合成語を削除"]');
            await wait(remove,'term loaded');
            remove().click();
            await answerDialog('cancel');
            check(remove() && (await api('glossary')).terms.length===1,'term deletion declined');
            remove().click();
            await answerDialog('accept');
            await wait(()=>!remove(),'term deleted');
            await wait(()=>!byId('check').disabled,'update ready');
            const nav=buttons[4];
            const badge=()=>[...nav.querySelectorAll('*')].filter(n=>n.checkVisibility()).length;
            const before=badge();
            const dot=byId('updateBadge'),applyButton=byId('apply'),checkButton=byId('check');
            function expectUpdate(available,stage){
                const name=available?'設定と更新（更新あり）':'設定と更新';
                check(nav.getAttribute('aria-label')===name,stage+' nav name');
                check(nav.title===name+' (Ctrl+,)',stage+' nav title');
                check(dot.getAttribute('aria-hidden')==='true' && !dot.hasAttribute('aria-label'),stage+' badge accessibility');
                check(dot.hidden===!available && applyButton.hidden===!available,stage+' update visibility');
            }
            async function checkRelease(status){
                updateStatus=status;
                checkButton.click();
                check(checkButton.disabled,'update started');
                expectUpdate(false,'checking');
                await wait(()=>!checkButton.disabled,'update checked');
                expectUpdate(status==='available',status);
            }
            await checkRelease('available');
            applyButton.click();
            await answerDialog('cancel');
            check(!applied,'update declined');
            expectUpdate(true,'declined');
            press('1');
            if(innerWidth>=768)check(badge()>before,'update badge outside settings');
            press(',');
            await checkRelease('current');
            if(innerWidth>=768)check(badge()===before,'stale update badge');
            await checkRelease('available');
            await checkRelease('update_network');
            check(byId('update').textContent.includes('更新先に接続できません'),'update network error');
            await checkRelease('available');
            for(applyError of [true,false]){
                applied=false;
                applyButton.click();
                await answerDialog('accept');
                await wait(()=>applied && !applyButton.disabled,'apply completed');
                expectUpdate(applyError,applyError?'apply failed':'pending');
                if(applyError)check(byId('update').textContent.includes('更新処理に失敗'),'apply error');
            }
        }finally{window.fetch=send;}
    }
    async function inspectJobs(press){
        page.dataset.observed='FAIL jobs incomplete';
        const send=window.fetch.bind(window);
        const create=URL.createObjectURL;
        const cancellations=[],requests=[];
        const revoke=URL.revokeObjectURL,revoked=new Set();
        let signedIn=false,copied,injectLogic=false,backMode='pass',backCount=0,backRoute='',cancelled=false;
        const fakeRoute='/api/jobs/'+'0'.repeat(32);
        window.fetch=async(path,options)=>{
            if(path==='/api/signin'){
                signedIn=options.method==='POST';
                return Response.json({status:'signed_in'});
            }
            if(path==='/api/jobs/text')requests.push(JSON.parse(options.body));
            if(path==='/api/jobs/backcheck'){
                backCount++;
                if(['hold','fail','signin'].includes(backMode)){
                    cancelled=false;
                    return Response.json({id:fakeRoute.split('/').pop()});
                }
                const start=await send(path,options);
                backRoute='/api/jobs/'+(await start.clone().json()).id;
                return start;
            }
            if(path===fakeRoute+'/cancel'){cancelled=true;return Response.json({});}
            if(path===fakeRoute){
                if(backMode==='hold' && !cancelled)return Response.json({status:'running',step:'back_check'});
                const code=cancelled?'cancelled':backMode==='signin'?'signin_required':'timeout';
                return Response.json({status:code,code});
            }
            if(path.endsWith('/cancel'))cancellations.push(path);
            const response=await send(path,options);
            if(/^\/api\/jobs\/[a-f0-9]{32}$/.test(path)){
                const data=await response.clone().json();
                if(data.status==='cancelled')cancellations.push(data.status);
                if(injectLogic && data.logicCheck)return Response.json({...data,logicCheck:{issues:['negation']}});
                if(path===backRoute && backMode==='warn' && data.status==='succeeded'){
                    return Response.json({...data,backCheck:{text:'売上 13%',issues:['numbers']}});
                }
            }
            return response;
        };
        const status=byId('status');
        const edit=value=>{
            source.value=value;
            source.dispatchEvent(new Event('input',{bubbles:true}));
        };
        try{
            check(document.querySelector('link[rel=icon]'),'favicon');
            check(byId('signin').compareDocumentPosition(byId('theme')) & Node.DOCUMENT_POSITION_FOLLOWING,'settings order');
            applyBridge({state:'signin_required'});
            check(byId('firstSignin').textContent==='サインインする' && byId('signStatus').textContent.includes('サインインが必要'),'signin required');
            applyBridge({state:'ready'});
            check(byId('firstSignin').textContent==='サインインを確認' && byId('signStatus').textContent.includes('サインイン済み'),'signin ready');
            showFailure(new Error('signin_required'));
            const action=status.querySelector('button');
            check(action?.innerText.trim()==='サインイン','inline signin');
            action.click();
            await wait(()=>signedIn && !busy,'signin request');
            await pendingSettings;
            check(!byId('onboarding')?.checkVisibility() && (await api('settings')).onboarding==='done','signin onboarding');
            edit('売上 CANCELCANARY');
            byId('translate').click();
            const cancel=()=>[...document.querySelectorAll('main button:enabled')].find(b=>b.checkVisibility() && b.innerText.trim()==='キャンセル');
            await wait(()=>cancel(),'text cancel button');
            check(byId('translate').innerText.includes('翻訳中…'),'text progress');
            check(byId('resultWait').checkVisibility() && byId('resultWait').innerText.includes('秒'),'wait label');
            check(byId('firstSignin').disabled && byId('dismissIntro').disabled,'busy onboarding');
            cancel().click();
            await wait(()=>!busy,'text cancelled');
            check(byId('resultWait').hidden && !result.classList.contains('waiting'),'wait cleared');
            check(cancellations.length===2 && cancellations[1]==='cancelled' && /キャンセル/.test(status.innerText),'cancel terminal');
            edit('売上 12%');
            source.focus();
            source.dispatchEvent(new KeyboardEvent('keydown',{key:'Enter',ctrlKey:true,bubbles:true,cancelable:true}));
            check(requests.length===2,'Ctrl+Enter requests '+requests.length+' focus='+document.activeElement.id);
            await wait(()=>!busy,'Ctrl+Enter');
            check(requests[1].unitMode==='oku' && requests[1].text===source.value,'text request');
            const notice=byId('textNotice'),review=byId('review');
            const toggle=byId('backCheck'),badge=byId('backState'),backText=byId('backText'),note=byId('backStatus');
            const translation=result.value;
            const expanded=()=>toggle.getAttribute('aria-expanded')==='true';
            const state=name=>badge.checkVisibility() && badge.innerText.includes(name);
            check(requests[1].back_check===false && requests[1].review===true && !backCount,'on demand request');
            check(translation.includes('12%') && !byId('copy').disabled && !/戻し訳/.test(notice.innerText),'translation ready');
            check(state('未実施') && toggle.checkVisibility() && toggle.innerText==='戻し訳で確認' &&
                toggle.getAttribute('aria-expanded')==='false' && toggle.offsetHeight>=44 && review.hidden,'review idle');
            check(page.scrollWidth<=innerWidth,'review overflow');
            Object.defineProperty(navigator,'clipboard',{value:{writeText:async value=>{copied=value;}}});
            const copy=byId('copy'),label=copy.innerText,previous=status.textContent;
            copy.click();
            await wait(()=>copy.innerText.trim()==='コピーしました','copy feedback');
            check(copied===translation && status.textContent===previous,'clipboard content');
            await wait(()=>copy.innerText===label,'copy restored');
            backMode='hold';
            toggle.focus();
            toggle.click();
            await wait(()=>!byId('backCancel').hidden && !byId('backCancel').disabled,'back cancel ready');
            check(state('確認中') && toggle.getAttribute('aria-disabled')==='true' && document.activeElement===toggle &&
                review.checkVisibility() && !copy.disabled && byId('translate').disabled,'checking focus');
            byId('backCancel').click();
            await wait(()=>!busy,'back cancelled');
            check(state('未実施') && /キャンセル/.test(status.innerText) && review.hidden,'back cancelled state');
            backMode='fail';
            await toggle.onclick();
            check(state('失敗') && toggle.innerText==='戻し訳を再試行' && review.checkVisibility() &&
                note.innerText.split('。').length>=3 && !copy.disabled,'back retry');
            backMode='signin';
            await toggle.onclick();
            check(state('失敗') && note.querySelector('button')?.checkVisibility() &&
                note.querySelector('button').innerText==='サインイン' && !copy.disabled,'back signin');
            backMode='warn';
            await toggle.onclick();
            const warning=notice.innerText;
            const cached=()=>state('差異あり') && review.checkVisibility() && expanded() &&
                backText.innerText==='売上 13%' && notice.innerText===warning && backCount===4;
            check(cached() && /戻し訳/.test(warning),'back difference');
            toggle.click();
            check(review.hidden && !expanded() && backCount===4,'collapse');
            toggle.click();
            check(cached(),'reopen');
            press('2');
            check(review.hidden && toggle.hidden,'file review hidden');
            press('1');
            check(cached(),'warning after return');
            for(const [control,value] of [[byId('style'),'brief'],[direction,'en_to_ja'],[byId('unitMode'),'bn']]){
                const old=control.value;
                change(control,value);
                check(/条件/.test(notice.innerText) && state('未実施') && toggle.disabled && !backText.textContent,'changed '+control.id);
                change(control,old);
                check(cached(),'restored '+control.id);
            }
            edit('売上 12%増');
            check(result.value===translation && state('未実施') && toggle.disabled &&
                /未反映/.test(notice.innerText) && parseInt(byId('count').innerText)===source.value.length,'stale text');
            edit('売上 12%');
            injectLogic=true;
            await byId('translate').onclick();
            injectLogic=false;
            check(/否定/.test(notice.innerText) && toggle.classList.contains('attention'),'logic attention');
            backMode='pass';
            await toggle.onclick();
            check(state('確認済み') && !notice.textContent && !toggle.classList.contains('attention'),'logic resolved');
            const term={source:'合成語',target:'First'};
            await loadTerms(term,'POST');
            try{
                check(state('未実施') && toggle.disabled && /用語集/.test(notice.innerText),'glossary invalidation');
            }finally{await loadTerms(term,'DELETE');}
            edit('Sales');
            await byId('translate').onclick();
            check(result.value==='Sales' && badge.hidden && toggle.hidden && review.hidden && !/未反映|戻し訳/.test(notice.innerText),'refresh result');
            press('2');
            change(byId('unitMode'),'bn');
            await pendingSettings;
            const transfer=new DataTransfer();
            transfer.items.add(new File(['営業利益は15億円を超えない,00123'],'sample.csv',{type:'text/csv'}));
            const files=new Map();
            URL.revokeObjectURL=url=>{revoked.add(url);revoke.call(URL,url);};
            URL.createObjectURL=blob=>{
                const url=create.call(URL,blob);
                files.set(url,blob);
                return url;
            };
            byId('fileDrop').dispatchEvent(new DragEvent('drop',{bubbles:true,cancelable:true,dataTransfer:transfer}));
            byId('convert').click();
            check(busy && /翻訳中/.test(byId('work').innerText),'file progress');
            await wait(()=>!busy,'file job');
            const link=byId('download');
            check(link.checkVisibility() && link.matches('.primary') &&
                [...sections[1].querySelectorAll('.primary')].filter(b=>b.checkVisibility()).length===1,'save primary');
            URL.createObjectURL=create;
            const csv=await files.get(link.href).text();
            check(csv==='Operating Profit does not exceed 1.5bn,00123','CSV content');
            for(const [control,value] of [[byId('style'),'brief'],[direction,'en_to_ja']]){
                const old=control.value;
                change(control,value);
                check(byId('fileNotice').checkVisibility() && /条件/.test(byId('fileNotice').innerText),'file mismatch '+control.id);
                change(control,old);
                check(!/条件/.test(byId('fileNotice').innerText),'file restored '+control.id);
            }
            change(byId('unitMode'),'oku');
            check(byId('fileNotice').checkVisibility() && /条件/.test(byId('fileNotice').innerText),'file mismatch');
            change(byId('unitMode'),'bn');
            check(!/条件/.test(byId('fileNotice').innerText),'file conditions restored');
            byId('new').click();
            await answerDialog('cancel');
            check(link.checkVisibility() && !revoked.has(link.href) && await files.get(link.href).text()===csv,'retained file');
            byId('new').click();
            await answerDialog('accept');
            check(!sections[1].hidden && !link.href && !byId('file').value && result.value==='Sales','file reset scope');
            await pendingSettings;
        }finally{window.fetch=send;URL.createObjectURL=create;URL.revokeObjectURL=revoke;}
    }
    const canvas=document.createElement('canvas').getContext('2d');
    function luminance(color){
        canvas.fillStyle=color;
        canvas.fillRect(0,0,1,1);
        const rgb=[...canvas.getImageData(0,0,1,1).data].map(v=>v/255).map(v=>v<=.04045?v/12.92:((v+.055)/1.055)**2.4);
        return .2126*rgb[0]+.7152*rgb[1]+.0722*rgb[2];
    }
    function ratio(fg,bg){
        const a=luminance(fg),b=luminance(bg);
        return (Math.max(a,b)+.05)/(Math.min(a,b)+.05);
    }
    // During direct awaits, headless virtual time can expire before a real job answers.
    let active=true;
    const originalFetch=window.fetch.bind(window);
    async function holdForWorker(){
        while(active){
            const response=await originalFetch('/styles.css',{cache:'no-store'});
            await response.arrayBuffer();
            await new Promise(resolve=>setTimeout(resolve,20));
        }
    }
    const pending=holdForWorker();
    page.dataset.observed='FAIL startup incomplete';
    try{
        if(document.body.inert){
            await new Promise(resolve=>{
                const observer=new MutationObserver(()=>{
                    if(!document.body.inert){observer.disconnect();resolve();}
                });
                observer.observe(document.body,{attributes:true,attributeFilter:['inert']});
            });
        }
        check(byId('version').textContent==='v0.0.1','ready');
        check(document.activeElement===source,'startup focus');
        check(probeRequests.join(',')===(probeEnabled?'/api/update/check':''),'startup requests '+probeRequests);
        if(probeEnabled){
            await wait(()=>!byId('check').disabled,'startup check');
            check(!byId('apply').disabled && byId('update').textContent==='最新の版です。','startup result');
        }
        if(!probeEnabled){
            const intro=byId('onboarding');
            if(innerWidth>=768){
                check(intro?.checkVisibility() && /365 Copilot/.test(intro.innerText),'first-run destination');
                const action=name=>[...intro.querySelectorAll('button')].find(b=>b.innerText.trim()===name);
                action('サインインを確認').click();
                await wait(()=>document.activeElement===byId('signin'),'onboarding signin focus');
                navigate(0);
                action('閉じる').click();
                await pendingSettings;
                check((await api('settings')).onboarding==='done','dismiss persisted');
            }
            check(!intro?.checkVisibility(),'dismissed onboarding');
            navigate(4);
            check(/共有フォルダ/.test(sections[4].innerText),'shared distribution');
            for(const id of ['check','apply']){
                const control=byId(id);
                check(!control?.checkVisibility() || control.disabled,'update available '+id);
            }
            check(!probeRequests.length,'settings update request');
            page.dataset.observed='PASS '+innerWidth+' update=0 onboarding=done';
            return;
        }
        const full={direction:'ja_to_en',unitMode:'oku',style:'full'};
        const reverse={...full,direction:'en_to_ja'};
        check(!conditionNotice(null,full) && !conditionNotice(full,full),'unchanged conditions');
        check(!conditionNotice(reverse,{...reverse,style:'brief'}),'irrelevant reverse style');
        check(conditionNotice(full,{...full,style:'brief'}).includes('全文訳'),'original style');
        check(conditionNotice(full,{...full,unitMode:'bn'}).includes('oku'),'original unit');
        check(conditionNotice(full,reverse).includes('日本語 → 英語'),'original direction');
        for(const [name,weight] of Object.entries({Regular:400,Medium:500,SemiBold:600,Bold:700})){
            const type=weight===700?'ttf':'woff2';
            const response=await fetch('/fonts/Figtree-'+name+'.'+type);
            check(response.ok && response.headers.get('Content-Type')==='font/'+type,'MIME '+name);
            const faces=await document.fonts.load(weight+' 15px Figtree','Sales');
            check(faces.length===1 && faces[0].status==='loaded' && faces[0].weight===String(weight),'font '+name);
        }
        if(innerWidth<768){
            check(theme.value==='dark' && sections[4].querySelector('input[type=radio]:checked').value==='iris' && !motion.checked,'settings restored');
        }
        theme.value='system';
        const bubble=document.createElement('div');
        bubble.dataset.content='ai-message';
        const banner=document.createElement('div');
        banner.setAttribute('role','alert');
        banner.textContent='上限に達しました。混雑 セキュリティ確認';
        bubble.append(banner);
        document.body.append(bubble);
        const bridge=readBridge();
        const inside=bridge.latest();
        check(!inside.limit && !inside.security && !inside.blocked,'bubble');
        document.body.append(banner);
        const outside=bridge.latest();
        check(outside.limit && outside.security && outside.blocked,'alert');
        bridge.markStaleBanners();
        check(!bridge.latest().limit,'stale');
        banner.remove();
        bubble.remove();
        const editor=document.querySelector('.editor');
        const bottom=editor.getBoundingClientRect().bottom;
        check(bottom>0 && (innerWidth<768 || bottom<=500),'height '+bottom);
        // Headless Edge limits outer window sizes. Measure the rendered app at the exact viewport too.
        const frame=document.createElement('iframe');
        frame.setAttribute('frameborder','0');
        frame.width=innerWidth<768?390:1100;
        frame.height=500;
        const snapshot=page.cloneNode(true);
        snapshot.querySelectorAll('script').forEach(script=>script.remove());
        const loaded=new Promise(resolve=>{frame.onload=resolve;});
        frame.srcdoc='<!doctype html>'+snapshot.outerHTML;
        document.body.append(frame);
        await loaded;
        const doc=frame.contentDocument;
        await doc.fonts.ready;
        const viewport=frame.contentWindow;
        const layout=viewport.innerWidth+'x'+viewport.innerHeight;
        check(layout===frame.width+'x500' && doc.querySelector('.editor').offsetHeight>0,'viewport '+layout);
        check(doc.documentElement.scrollHeight===500 && doc.documentElement.scrollWidth===viewport.innerWidth,'overflow '+layout+' '+doc.documentElement.scrollHeight);
        for(const [w,h] of [[1100,1000],[740,400],[900,800],[768,800]]){
            frame.width=w;
            frame.height=h;
            const fields=['source','result'].map(id=>doc.getElementById(id));
            for(const field of fields){
                const css=viewport.getComputedStyle(field);
                const usable=field.clientHeight-parseFloat(css.paddingTop)-parseFloat(css.paddingBottom);
                check(usable+1>=3*parseFloat(css.lineHeight),'three lines '+w+' '+usable);
                if(h===1000)check(field.clientHeight>210 && doc.querySelector('.editor').getBoundingClientRect().bottom>=900,'expand '+field.id);
            }
            if(w===768 || w===900)check(fields[1].getBoundingClientRect().top>=fields[0].getBoundingClientRect().bottom,'one column '+w);
            check(doc.documentElement.scrollWidth<=w,'width '+w);
        }
        frame.remove();
        const height=page.scrollHeight;
        check(height<=innerHeight,'scroll '+height+'/'+innerHeight);
        check(byId('side').tabIndex===-1,'aside');
        check(document.querySelector('h1').getBoundingClientRect().left-toggle.getBoundingClientRect().right>=10,'header gap');
        await byId('translate').onclick();
        const status=byId('status');
        check(status.dataset.kind==='warn' && status.checkVisibility() && !source.parentElement.contains(status) && status.getAttribute('role')==='status','empty warning');
        showFailure(new Error('model_limit'));
        check(status.dataset.kind==='warn','limit');
        showFailure(new Error('failed'));
        check(status.dataset.kind==='bad' && status.getAttribute('role')==='alert','failure');
        const guides=new Set([status.innerText]);
        for(const code of ['security_check','service_busy','limit_reached','model_limit','timeout','stall_timeout',
            'cdp_disconnected','model_unavailable','upload_failed','truncated','translation_audit','invalid_item_ids',
            'pass2_issues','signin_required','cancelled','invalid_ocr_output','update_disabled','refused','incomplete',
            'cdp_error','chat_not_ready','profile_in_use','edge_missing','input_failed','send_failed','shorten_logic',
            'shorten_audit','numeric_mask_leak','review_expired']){
            showFailure(new Error(code));
            const message=status.innerText.trim();
            check(status.checkVisibility() && /。.+。/.test(message) && !guides.has(message),'guidance '+code);
            if(['signin_required','security_check'].includes(code))check(status.querySelector('button')?.checkVisibility(),'action '+code);
            if(code==='update_disabled')check(message.includes('共有フォルダ'),'update guidance');
            guides.add(message);
        }
        showFailure(new Error('pass2_issues'));
        check(!/監査|pass2/.test(status.innerText) && /訳文/.test(status.innerText),'audit wording');
        report('');
        check(page.scrollWidth<=innerWidth,'width');
        const input=document.querySelector('#source');
        const marker='合成テスト文字列'.repeat(160);
        input.value=marker;
        document.querySelector('#result').value=marker;
        page.dataset.motion='on';
        const duration=matchMedia('(prefers-reduced-motion: reduce)').matches?0:.12;
        check(getComputedStyle(buttons[0]).transitionDuration.split(',').every(v=>parseFloat(v)===duration),'nav duration');
        const motionInput=document.querySelector('#motion');
        motionInput.checked=false;
        motionInput.dispatchEvent(new Event('change'));
        check(page.dataset.motion==='off','motion');
        const before=page.dataset.theme;
        Object.defineProperty(system,'matches',{value:before!=='dark',configurable:true});
        system.dispatchEvent(new Event('change'));
        check(page.dataset.theme!==before && input.value===marker,'system');
        check(getComputedStyle(buttons[0]).transitionDuration.split(',').every(v=>parseFloat(v)===0),'reduced motion');
        const samples=[],lines=[];
        for(const choice of ['space','washi','grove','ocean','ember','iris']){
            probePreset(choice);
            for(const mode of ['light','dark']){
                theme.value=mode;
                theme.dispatchEvent(new Event('change'));
                check(page.dataset.preset===choice && page.dataset.theme===mode,'selection');
                const link=getComputedStyle(byId('download'));
                const primary=getComputedStyle(byId('translate'));
                check(link.color===primary.color && link.backgroundColor===primary.backgroundColor && link.textDecorationLine==='none','download theme');
                const bg=getComputedStyle(editor).backgroundColor;
                const contrast=ratio(getComputedStyle(input).color,bg);
                const muted=ratio(getComputedStyle(document.querySelector('#count')).color,bg);
                check(contrast>=4.5 && muted>=3,'contrast '+choice);
                const line=getComputedStyle(editor).borderTopColor;
                const borders=[bg,getComputedStyle(document.body).backgroundColor,getComputedStyle(page).getPropertyValue('--tint')].map(c=>ratio(line,c));
                check(Math.min(...borders)>=3,'border '+choice+' '+mode+' '+borders);
                lines.push(choice+'-'+mode+'='+borders.map(v=>v.toFixed(2)).join('/'));
                samples.push(contrast.toFixed(1)+'/'+muted.toFixed(1));
            }
        }
        check(!JSON.stringify([localStorage,sessionStorage]).includes('合成テスト'),'storage');
        const press=key=>document.dispatchEvent(new KeyboardEvent('keydown',{key,ctrlKey:true,cancelable:true}));
        const side=byId('side');
        const observations=[];
        if(innerWidth<768){
            const shade=byId('shade');
            const closeButton=byId('close');
            const main=document.querySelector('main');
            for(const action of ['close','shade','Escape']){
                press('b');
                check(side.offsetWidth>0 && main.inert && toggle.getAttribute('aria-expanded')==='true',action+' open');
                check(document.activeElement===closeButton,action+' initial focus');
                if(action==='Escape'){
                    closeButton.dispatchEvent(new KeyboardEvent('keydown',{key:action,bubbles:true,cancelable:true}));
                }else{
                    const rect=closeButton.getBoundingClientRect();
                    const target=action==='close'
                        ? document.elementFromPoint(rect.left+rect.width/2,rect.top+rect.height/2)
                        : document.elementFromPoint((side.getBoundingClientRect().right+document.documentElement.clientWidth)/2,innerHeight/2);
                    check(byId(action).contains(target),action+' hit test');
                    target.dispatchEvent(new MouseEvent('click',{bubbles:true,cancelable:true}));
                }
                check(!side.offsetWidth && !shade.offsetWidth && !main.inert && toggle.getAttribute('aria-expanded')==='false',action+' closed');
                check(document.activeElement===toggle,action+' focus');
                observations.push(action+':closed:focus=toggle');
            }
        }else{
            press('b');
            check(side.offsetWidth===56,'compact');
            press('b');
            check(side.offsetWidth===256,'wide');
            observations.push('56/256');
        }
        ['2','3','4',',','1'].forEach((key,i)=>{
            press(key);
            check(!sections[(i+1)%5].hidden,'shortcut '+key);
        });
        result.value='';
        press('n');
        check(!input.value && !result.value,'reset without results');
        await pendingSettings;
        const saved=await api('settings');
        check(saved.theme==='dark' && saved.preset==='iris' && saved.motion==='off' && saved.sidebar==='wide','settings saved');
        check(!JSON.stringify(saved).includes('合成テスト'),'stored input');
        page.dataset.observed='FAIL passthrough incomplete';
        input.value='Sales';
        await byId('translate').onclick();
        const noReview=()=>['review','backState','backCheck'].every(id=>byId(id).hidden);
        check(result.value==='Sales' && noReview(),'passthrough response');
        press('2');
        check(!sections[1].hidden && noReview(),'review hidden in files');
        press('1');
        check(!sections[0].hidden && noReview(),'review after return');
        for(const [index,key] of ['1','2','3','4',','].entries()){
            press(key);
            check(buttons[index].title.includes('Ctrl+'+key),'key hint '+key);
            if(index===4){
                press('n');
                check(byId('new').hidden && !sections[4].hidden && result.value==='Sales' && !byId('ask').open,'settings reset');
            }else{
                const unit=byId('unitMode');
                check(byId('options').contains(unit) && unit.checkVisibility() && !unit.disabled,'common units '+key);
                if(index<2)check(/業務版\s*M365\s*Copilot/.test(byId('work').innerText) &&
                    (index===0?/文章|テキスト/:/ファイル/).test(byId('work').innerText),'destination '+key);
            }
        }
        await wait(()=>/登録されていません|登録されていない|未登録/.test(sections[4].innerText),'empty glossary');
        const details=[...sections[4].querySelectorAll('details')].find(d=>d.textContent.includes('SHA256SUMS'));
        check(details && !details.open && details.textContent.includes('TLS') && !sections[4].innerText.includes('SHA256SUMS'),'technical details');
        check(byId('signin').offsetWidth<sections[4].clientWidth*.95,'signin width');
        const radios=sections[4].querySelectorAll('input[type=radio]');
        check(radios.length===6 && [...radios].every(r=>/[ぁ-龯]/.test(r.labels[0].innerText)),'Japanese presets');
        await inspectSettings(press);
        change(byId('units'),'bn');
        await pendingSettings;
        check(byId('unitMode').value==='bn' && (await api('settings')).unitMode==='bn','settings to options');
        press('1');
        change(byId('unitMode'),'oku');
        await pendingSettings;
        check(byId('units').value==='oku' && (await api('settings')).unitMode==='oku','options to settings');
        const reset=byId('new');
        for(const action of ['escape','backdrop','cancel','accept']){
            reset.focus();
            press('n');
            await answerDialog(action);
            if(action!=='accept')check(document.activeElement===reset && result.value==='Sales' && input.value==='Sales','reset '+action);
        }
        check(!input.value && !result.value && !sections[0].hidden,'text reset');
        await inspectJobs(press);
        const messages=new Set();
        for(const code of ['update_network','update_downgrade','update_invalid_manifest','update_url_rejected','update_busy','UPDATE_BLOCKED_JOB','update_package_mismatch','update_version_changed','update_collision','confirmation_required','update_failed']){
            showUpdateFailure(new Error(code));
            check(/。.+。$/.test(update.textContent) && !messages.has(update.textContent),'update message '+code);
            messages.add(update.textContent);
        }
        page.dataset.observed='PASS '+innerWidth+' startupUpdates='+probeRequests.length+' guides='+(guides.size-1)+' viewport='+layout+' height='+height+' fonts=woff2/ttf lines='+lines.join(' ')+' bottom='+bottom+' drawer='+observations.join(',')+' review=idle/cancel/failed/diff/cached/stale/passthrough cancel=cancelled warning=12/13 CSV=1.5bn,00123 errors='+messages.size+' ratios='+samples.join(' ');
    }catch(error){page.dataset.observed='FAIL '+error.message;}
    finally{active=false;await pending;}
});
