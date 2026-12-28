window.addEventListener('load',async()=>{
    const page=document.documentElement;
    const {scenario}=probeCase;
    function check(value,message){if(!value)throw new Error(message);}
    const sleep=ms=>new Promise(resolve=>setTimeout(resolve,ms));
    const wait=async(test,label,limit=20000)=>{
        const start=performance.now();
        while(!test()){
            check(performance.now()-start<limit,label+' busy='+busy+' status='+byId('status').innerText);
            await sleep(40);
        }
    };
    const shown=node=>Boolean(node?.checkVisibility());
    const all=(selector,scope=document)=>[...scope.querySelectorAll(selector)];
    const named=(name,scope=document)=>all('button',scope).find(b=>shown(b) && (b.innerText.trim()===name || b.getAttribute('aria-label')===name));
    const click=(name,scope)=>{
        const node=typeof name==='string'?named(name,scope):name;
        check(node && shown(node) && !node.disabled,'button '+(name.id||name));
        node.click();
        return node;
    };
    const press=(key,target=document,more={ctrlKey:true})=>{
        const event=new KeyboardEvent('keydown',{key,bubbles:true,cancelable:true,...more});
        target.dispatchEvent(event);
        return event;
    };
    const write=(node,value)=>{node.value=value;node.dispatchEvent(new Event('input',{bubbles:true}));};
    const turnOf=()=>chat.turns.at(-1);
    const card=()=>turnOf().card;
    const pick=(anchor,label)=>{
        byId(anchor).click();
        const item=all('.pop:popover-open .item').find(row=>row.querySelector('span>span').textContent===label);
        check(item,'menu '+anchor+' '+label);
        item.click();
        check(!shown(document.querySelector('.pop')),'menu closed '+label);
    };
    async function send(text){
        write(source,text);
        press('Enter',source,{});
        await wait(()=>!busy,'job '+text);
        return card();
    }

    /* 画面から出ていく依頼と、保存されるファイルを見張る */
    const jobs=[],files=[],links=new Map();
    let copied,copiedHtml,intercept,clip={text:'貼り付け 12%'};
    const passThrough=window.fetch.bind(window);
    window.fetch=async(path,options)=>{
        const replaced=intercept?.(path,options);
        if(replaced)return replaced;
        const kind=/^\/api\/jobs\/([a-z-]+)$/.exec(path)?.[1];
        if(kind && options?.body)jobs.push({kind,body:JSON.parse(options.body)});
        return passThrough(path,options);
    };
    const create=URL.createObjectURL.bind(URL);
    URL.createObjectURL=blob=>{const url=create(blob);links.set(url,blob);return url;};
    HTMLAnchorElement.prototype.click=function(){files.push({name:this.download,blob:links.get(this.href)});};
    Object.defineProperty(navigator,'clipboard',{value:{writeText:async value=>{copied=value;copiedHtml='';},
        readText:async()=>{throw Error('unexpected second clipboard read');},
        read:async()=>[{types:clip.html?['text/plain','text/html']:['text/plain'],getType:async type=>new Blob([type==='text/plain'?clip.text:clip.html],{type})}]}});

    // Edge の許可バブルでフォーカスを失い、許可後に 1 回だけ読み直す経路。
    async function pasteAfterFocus(label){
        const read=navigator.clipboard.read,focus=document.hasFocus,query=navigator.permissions.query;
        let focused=false,calls=0;
        try{
            document.hasFocus=()=>focused;
            navigator.permissions.query=async({name})=>{check(name==='clipboard-read','permission type');return {state:'granted'};};
            navigator.clipboard.read=async()=>{
                if(++calls===1)throw new DOMException('Document is not focused','NotAllowedError');
                check(focused,'read before focus');
                return read();
            };
            click(label,byId('starters'));
            await sleep(20);
            check(calls===1 && !source.value,'pending permission');
            focused=true;
            window.dispatchEvent(new Event('focus'));
            await wait(()=>source.value===clip.text,'paste after focus');
            check(calls===2 && !byId('status').innerText,'single retry');
        }finally{
            navigator.clipboard.read=read;
            document.hasFocus=focus;
            navigator.permissions.query=query;
        }
    }
    // ヘッドレスでは利用者の操作が無いので、コピーのイベントだけを本物と同じ形で起こす。
    document.execCommand=name=>{
        const event=new ClipboardEvent(name,{bubbles:true,cancelable:true,clipboardData:new DataTransfer()});
        document.dispatchEvent(event);
        copied=event.clipboardData.getData('text/plain');
        copiedHtml=event.clipboardData.getData('text/html');
        return event.defaultPrevented;
    };
    const unload=()=>!window.dispatchEvent(new Event('beforeunload',{cancelable:true}));

    // 位置や配色の規則は文書に付くシートにあるので、写した枠にも同じものを付ける。
    function copyLooks(frame){
        const sheet=new frame.contentWindow.CSSStyleSheet();
        sheet.replaceSync([...looks.cssRules].map(rule=>rule.cssText).join('\n'));
        frame.contentDocument.adoptedStyleSheets=[sheet];
    }
    /* 今の画面を、決まった大きさの枠に写して寸法を測る。ヘッドレスの Edge は 500px より狭くできないため */
    async function mirror(width,height,inspect){
        const frame=document.createElement('iframe'),copy=page.cloneNode(true);
        for(const node of all('script,iframe',copy))node.remove();
        frame.setAttribute('frameborder','0');
        frame.width=width;
        frame.height=height;
        place(frame,{position:'fixed'});
        const loaded=new Promise(resolve=>{frame.onload=resolve;});
        frame.srcdoc='<!doctype html>'+copy.outerHTML;
        document.body.append(frame);
        try{
            await loaded;
            const doc=frame.contentDocument,label=width+'x'+height;
            copyLooks(frame);
            await doc.fonts.ready;
            for(const motion of doc.getAnimations())if(motion.effect.getTiming().iterations!==Infinity)motion.finish();
            check(frame.contentWindow.innerWidth===width && frame.contentWindow.innerHeight===height,'viewport '+label);
            check(doc.documentElement.scrollWidth<=width && doc.documentElement.scrollHeight<=height,'overflow '+label+' '+doc.documentElement.scrollWidth+'x'+doc.documentElement.scrollHeight);
            const inside=(id,name=id)=>{
                const node=typeof id==='string'?doc.getElementById(id):id,box=node.getBoundingClientRect();
                check(box.width>0 && box.height>0 && box.left>=-1 && box.top>=-1 && box.right<=width+1 && box.bottom<=height+1,
                    'outside '+name+' '+label+' '+[box.left,box.top,box.right,box.bottom].map(Math.round));
                return box;
            };
            await inspect?.(doc,inside,frame.contentWindow);
        }finally{frame.remove();}
    }
    const asModal=(doc,id)=>{
        const copy=doc.getElementById(id);
        copy.close();
        copy.showModal();
        check(copy.scrollWidth<=copy.clientWidth,id+' width');
        return copy;
    };
    const canvas=document.createElement('canvas').getContext('2d',{willReadFrequently:true});
    function luminance(color,under){
        for(const paint of [under,color].filter(Boolean)){canvas.fillStyle=paint;canvas.fillRect(0,0,1,1);}
        const rgb=[...canvas.getImageData(0,0,1,1).data].map(v=>v/255).map(v=>v<=.04045?v/12.92:((v+.055)/1.055)**2.4);
        return .2126*rgb[0]+.7152*rgb[1]+.0722*rgb[2];
    }
    function ratio(fg,bg,under){
        const a=luminance(fg),b=luminance(bg,under);
        return (Math.max(a,b)+.05)/(Math.min(a,b)+.05);
    }

    /* ---- 初回の案内・骨組み・配色 */
    async function finishIntro(){
        // 会話などの確認では、案内を閉じてから始める。
        if(!byId('onboarding').open)return;
        byId('dismissIntro').click();
        await pendingSettings;
    }
    async function shell(){
        const guide=byId('onboarding'),narrow=innerWidth<768;
        check(byId('version').textContent==='v0.0.1','version');
        check(probeRequests.join(',')===(probeEnabled?'/api/update/check':''),'startup requests '+probeRequests);
        if(narrow){
            check(!guide.open && (await api('settings')).onboarding==='done','intro shown twice');
            check(document.activeElement===source,'startup focus');
        }else{
            check(guide.open && guide.matches(':modal') && shown(byId('dismissIntro')),'first run');
            check(/業務版 M365 Copilot/.test(guide.innerText),'destination');
            await mirror(390,844,(doc,inside)=>{
                inside(asModal(doc,'onboarding'),'intro');
                inside('obNext');
                inside('dismissIntro');
            });
            if(probeEnabled)byId('dismissIntro').click();
            else{
                byId('obNext').click();
                all('input[value=ocean]',guide)[0].click();
                check(page.dataset.preset==='ocean' && shown(byId('dismissIntro')),'intro theme');
                click('ライト',guide);
                check(page.dataset.theme==='light','intro light');
                byId('obNext').click();
                applyBridge({state:'signin_required'});
                check(shown(named('サインイン',guide)) && !shown(guide.querySelector('.badge.good')) && /1,200 oku/.test(guide.innerText) && shown(byId('dismissIntro')),'intro connection');
                named('サインイン',guide).focus();
                applyBridge({state:'ready'});
                check(!named('サインイン',guide) && shown(guide.querySelector('.badge.good')) && /サインイン済み/.test(guide.innerText) && document.activeElement===byId('obNext'),'intro signed in');
                const unitNames=scope=>all('[data-setting=unitMode] button',scope).map(choice=>choice.textContent).join();
                check(unitNames(guide)==='億 (1,200 oku),十億 (120bn)' && unitNames(guide)===unitNames(byId('settings')),'unit names '+unitNames(guide));
                click('十億 (120bn)',guide);
                check(prefs.unitMode==='bn','intro unit');
                byId('obBack').click();
                byId('obNext').click();
                byId('obNext').click();
                check(byId('obNext').textContent==='はじめる' && !shown(byId('dismissIntro')),'intro end');
                byId('obBack').click();
                check(shown(byId('dismissIntro')),'intro skip back');
                byId('obNext').click();
                byId('obNext').click();
            }
            await pendingSettings;
            const saved=await api('settings');
            check(!guide.open && saved.onboarding==='done' && document.activeElement===source,'intro finished');
            if(!probeEnabled)check(saved.preset==='ocean' && saved.theme==='light' && saved.unitMode==='bn','intro saved');
        }
        if(!probeEnabled){
            openSettings('link');
            check(byId('check').disabled && byId('apply').hidden && /共有フォルダ/.test(byId('update').innerText) && !probeRequests.length,'updates disabled');
            settings.close();
            return 'update=0 onboarding=done';
        }
        for(const [name,weight] of Object.entries({Regular:400,Medium:500,SemiBold:600,Bold:700})){
            const type=weight===700?'ttf':'woff2',response=await fetch('/fonts/Figtree-'+name+'.'+type);
            check(response.ok && response.headers.get('Content-Type')==='font/'+type,'MIME '+name);
            const faces=await document.fonts.load(weight+' 15px Figtree','Sales');
            check(faces.length===1 && faces[0].status==='loaded' && faces[0].weight===String(weight),'font '+name);
        }
        if(narrow)check(page.dataset.theme==='dark' && page.dataset.preset==='iris' && page.dataset.motion==='off' && prefs.sendKey==='ctrl_enter','settings restored');
        inspectBanner();
        for(const [w,h] of [[1100,500],[1100,800],[900,800],[768,800],[740,400],[390,844],[390,500]])await mirror(w,h,(doc,inside)=>{
            for(const id of ['composer','send','attach','modeSettings','srcLang','stylePick','fitToggle','snapshot','toggle'])inside(id);
            if(h>=500)inside('headline');
            check(doc.getElementById('source').offsetHeight>=24,'input '+w);
            const side=doc.getElementById('side'),out=side.getBoundingClientRect().right<=0 || !side.checkVisibility({visibilityProperty:true});
            check(out===(w<768),'sidebar '+w);
            // モードの名前はいつも見える。480px より狭いときだけ、選んでいないモードをアイコンにする。
            const names=all('#modes span',doc).filter(shown).map(node=>node.textContent).join(),room=doc.getElementById('surface').clientWidth;
            check(names===(room<480?'翻訳':'翻訳,チャット,学習'),'mode names '+w+' '+names);
        });
        inspectMotion();
        const samples=inspectColors();
        inspectFailures();
        await inspectNavigation(narrow);
        if(!narrow){
            openSettings('look');
            check(all('input[type=radio]',preset).length===6 && all('label',preset).every(label=>/[ぁ-龯]/.test(label.innerText)),'theme names');
            all('input[value=iris]',preset)[0].click();
            click('ダーク',byId('theme'));
            settings.querySelector('[data-pane=general]').click();
            click('改行する',settings);
            motion.click();
            settings.close();
            await pendingSettings;
            const saved=await api('settings');
            check(saved.preset==='iris' && saved.theme==='dark' && saved.motion==='off' && saved.sendKey==='ctrl_enter','settings saved '+JSON.stringify(saved));
        }
        return 'colors='+samples;
    }
    function inspectBanner(){
        // 上限などの通知は、会話の吹き出しの中にある同じ言葉と取り違えない。
        const bubble=document.createElement('div'),banner=document.createElement('div');
        bubble.dataset.content='ai-message';
        banner.setAttribute('role','alert');
        banner.textContent='上限に達しました。混雑 セキュリティ確認';
        bubble.append(banner);
        document.body.append(bubble);
        const bridge=readBridge(),inside=bridge.latest();
        check(!inside.limit && !inside.security && !inside.blocked,'bubble');
        document.body.append(banner);
        const found=bridge.latest();
        check(found.limit && found.security && found.blocked,'alert');
        bridge.markStaleBanners();
        check(!bridge.latest().limit,'stale');
        banner.remove();
        bubble.remove();
    }
    function inspectMotion(){
        const seconds=node=>getComputedStyle(node).transitionDuration.split(',').map(parseFloat);
        const before=prefs.motion,quiet=matchMedia('(prefers-reduced-motion: reduce)').matches;
        prefs.motion='on';
        syncTheme();
        if(!quiet){
            check(Math.max(...seconds(page))===.5,'theme fade '+seconds(page));
            page.dataset.fade='mode';
            check(Math.max(...seconds(page))===.25,'mode fade');
            delete page.dataset.fade;
        }
        prefs.motion='off';
        syncTheme();
        for(const node of [page,byId('new'),byId('send'),byId('side')])check(seconds(node).every(value=>value===0),'still '+node.id);
        drawHeadline();
        check(byId('headline').textContent===headlines[headlineAt],'still headline');
        prefs.motion=before;
        syncTheme();
    }
    function inspectColors(){
        const saved={...prefs},swab=document.createElement('span'),worst={text:99,soft:99,edge:99};
        document.body.append(swab);
        const color=name=>{place(swab,{color:'var(--'+name+')'});return getComputedStyle(swab).color;};
        prefs.motion='off';
        for(const choice of ['space','washi','grove','ocean','ember','iris'])for(const theme of ['light','dark']){
            const tints=new Set();
            for(const mode of ['translate','chat','learn']){
                prefs.preset=choice;
                prefs.theme=theme;
                syncTheme();
                page.dataset.mode=mode;
                const label=choice+' '+theme+' '+mode;
                const need=(kind,least,fg,bg,under)=>{
                    const value=ratio(color(fg),color(bg),under && color(under));
                    check(value>=least,'contrast '+fg+' on '+bg+' '+label+' '+value.toFixed(2));
                    worst[kind]=Math.min(worst[kind],value);
                };
                for(const bg of ['bg','surface','card','fill']){
                    need('text',4.5,'ink',bg);
                    need('soft',3,'muted',bg);
                }
                for(const bg of ['bg','surface','card'])need('edge',3,'line',bg);
                need('text',4.5,'on-primary','primary');
                need('text',4.5,'on-tint','tint');
                for(const tone of ['good','warn','bad'])need('text',4.5,tone,tone+'-bg','card');
                for(const [node,under] of [[source,byId('composer')],[byId('bridgeLabel'),document.body],[byId('new'),byId('new')],[byId('destination'),byId('surface')]]){
                    const value=ratio(getComputedStyle(node).color,getComputedStyle(under).backgroundColor);
                    check(value>=4.5,'element '+node.id+' '+label+' '+value.toFixed(2));
                }
                tints.add(color('tint'));
            }
            check(tints.size===3,'mode colors '+choice+' '+theme);
        }
        prefs.theme='system';
        const before=matchMedia('(prefers-color-scheme: dark)').matches;
        for(const dark of [!before,before]){
            Object.defineProperty(system,'matches',{value:dark,configurable:true});
            system.dispatchEvent(new Event('change'));
            check(page.dataset.theme===(dark?'dark':'light'),'system theme');
        }
        swab.remove();
        prefs=saved;
        page.dataset.mode=chat.mode;
        syncTheme();
        return Object.entries(worst).map(([key,value])=>key+':'+value.toFixed(2)).join('/');
    }
    function inspectFailures(){
        const status=byId('status'),guides=new Set();
        showFailure(new Error('unknown'));
        check(status.dataset.kind==='bad' && status.getAttribute('role')==='alert','failure role');
        guides.add(status.innerText);
        for(const code of failureGuide.keys()){
            showFailure(new Error(code));
            const message=status.firstChild.textContent;
            check(shown(status) && /。.+。$/.test(message) && !guides.has(message),'guidance '+code);
            check(!/監査|pass2|JSON|token/i.test(message),'wording '+code);
            check(Boolean(status.querySelector('button'))===['signin_required','security_check'].includes(code),'action '+code);
            guides.add(message);
        }
        check(guides.size>45,'guides '+guides.size);
        showFailure(new Error('model_limit'));
        check(status.dataset.kind==='warn' && status.getAttribute('role')==='status','limit role');
        report('');
        check(!shown(status),'empty status');
        const updates=new Set();
        for(const code of ['update_network','update_downgrade','update_invalid_manifest','update_url_rejected','update_busy','UPDATE_BLOCKED_JOB','update_package_mismatch','update_version_changed','update_collision','confirmation_required','update_failed']){
            showUpdateFailure(new Error(code));
            check(/。.+。$/.test(update.textContent) && !updates.has(update.textContent),'update message '+code);
            updates.add(update.textContent);
        }
    }
    // 狭い画面では、設定を開いた直後の一覧からそのまま閉じられる。
    async function inspectSettingsList(){
        const closers=(scope=document)=>all('#settings [aria-label=閉じる]',scope).filter(shown).map(node=>node.id).join();
        for(const [w,h,ids] of [[390,844,'settingsListClose'],[740,400,'settingsListClose'],[768,800,'settingsClose']])await mirror(w,h,(doc,inside)=>{
            asModal(doc,'settings');
            check(closers(doc)===ids,'list close '+w+' '+closers(doc));
            const box=inside(ids),hit=doc.elementFromPoint(box.left+box.width/2,box.top+box.height/2);
            check(doc.getElementById(ids).contains(hit),'list close covered '+w);
            check(w>767 || box.width>=40 && box.height>=40,'list close size '+w+' '+box.width+'x'+box.height);
        });
        for(const way of ['click','Escape']){
            if(way==='Escape'){
                click(toggle);
                byId('settingsOpen').focus();
                click(byId('settingsOpen'));
            }
            check(settings.open && !settings.classList.contains('detail') && closers()==='settingsListClose','settings list '+way);
            // 合成した Escape は dialog に届かないので、Escape と同じ「閉じる要求」をブラウザーに出す。
            if(way==='Escape')settings.requestClose();
            else click(byId('settingsListClose'));
            await sleep(0);
            check(!settings.open && document.activeElement===(way==='click'?source:toggle),'settings list closed by '+way);
        }
        press(',');
        settingsNav.querySelector('button').click();
        check(closers()==='settingsClose','detail close '+closers());
        write(settingsSearch,'金額');
        check(closers()==='settingsListClose','search close '+closers());
        write(settingsSearch,'');
    }
    async function inspectNavigation(narrow){
        const side=byId('side');
        if(narrow){
            for(const way of ['close','shade','Escape']){
                press('b');
                check(side.getBoundingClientRect().right>0 && side.checkVisibility({visibilityProperty:true}) && byId('frame').inert && toggle.getAttribute('aria-expanded')==='true' && document.activeElement===byId('close'),way+' open');
                if(way==='Escape')press('Escape',byId('close'),{});
                else{
                    const box=byId('close').getBoundingClientRect();
                    const hit=way==='close'?document.elementFromPoint(box.left+box.width/2,box.top+box.height/2):document.elementFromPoint((side.getBoundingClientRect().right+innerWidth)/2,innerHeight/2);
                    check(byId(way).contains(hit),way+' hit test');
                    hit.dispatchEvent(new MouseEvent('click',{bubbles:true}));
                }
                check(!byId('frame').inert && toggle.getAttribute('aria-expanded')==='false' && document.activeElement===toggle,way+' closed');
            }
        }else{
            const before=prefs.motion;
            prefs.motion='off';
            syncTheme();
            press('b');
            check(side.offsetWidth===56 && toggle.getAttribute('aria-expanded')==='false','compact '+side.offsetWidth);
            press('b');
            check(side.offsetWidth===256 && toggle.getAttribute('aria-expanded')==='true','wide');
            prefs.motion=before;
            syncTheme();
        }
        check(shown(named('Excel・PDF・文書を選択',byId('starters'))),'file starter');
        const expected={chat:['2','新しく会話',3],learn:['3','新しく学習',3],translate:['1','新しく翻訳',3]};
        for(const [mode,[key,name,count]] of Object.entries(expected)){
            check(press(key).defaultPrevented,'handled '+key);
            const item=document.querySelector('#modes [data-mode='+mode+']');
            check(chat.mode===mode && page.dataset.mode===mode && item.getAttribute('aria-checked')==='true' && all('#modes [aria-checked=true]').length===1,'mode '+mode);
            check(byId('newLabel').textContent===name && byId('starters').children.length===count && document.activeElement===source,'mode labels '+mode);
            const now=item.getBoundingClientRect(),thumb=modeThumb.getBoundingClientRect();
            check(still()===false || Math.abs(now.left-thumb.left)<1 && Math.abs(now.width-thumb.width)<1,'mode thumb '+mode);
            check(shown(byId('langBar'))===(mode==='translate') && shown(byId('learnBar'))===(mode==='learn'),'bars '+mode);
        }
        press('3');
        click('特訓',byId('learnKind'));
        check(shown(byId('levelPick')) && !byId('send').disabled && byId('send').innerText.trim()==='出題する','quiz without topic');
        click('添削',byId('learnKind'));
        press('1');
        check(byId('send').disabled,'empty send');
        press('k');
        check(search.matches(':modal') && document.activeElement===searchInput && /履歴はまだありません/.test(searchList.innerText),'search shortcut');
        search.close();
        source.focus();
        press(',',source);
        check(settings.matches(':modal') && all('#settingsNav button').length===10,'settings shortcut');
        if(narrow)await inspectSettingsList();
        else check(shown(byId('settingsClose')) && !shown(byId('settingsListClose')),'one close on desktop');
        settings.close();
        write(source,'消える下書き');
        press('n');
        check(!source.value && !chat.turns.length,'new chat');
        // 変換を確定する Enter では送信しない。改行の設定も守る。
        write(source,'かな');
        const enter=prefs.sendKey==='enter';
        press('Enter',source,{isComposing:true});
        press('Enter',source,enter?{shiftKey:true}:{});
        check(!busy && source.value==='かな','composition');
        write(source,'');
        check(!Object.keys(await api('settings')).some(key=>/text|history|draft/i.test(key)),'stored input');
    }

    /* ---- 翻訳の会話 */
    async function translate(){
        await finishIntro();
        await wait(()=>writingStyles.presets.length>8,'styles');
        pick('stylePick','フォーマル');
        await pendingSettings;
        byId('modeSettings').click();
        const panel=document.querySelector('.pop.panel');
        click('詳しく',panel.querySelector('[data-setting=notesLevel]'));
        closePop();
        let result=await send('売上は12%増加した。');
        let body=jobs.at(-1).body;
        check(body.action==='translate' && body.style==='formal' && body.notesLevel==='detailed' && body.direction==='auto' && body.manner==='natural' && body.back_check===false && body.useGlossary===true,'request '+JSON.stringify(body));
        check(result.querySelector('.tab').textContent==='日本語から英語フォーマル' && /12%/.test(result.querySelector('.card-text').innerText),'result '+result.innerText);
        check(all('.notes li',result).length===3,'notes');
        check(byId('sessionName').textContent==='売上は12%増加した。' && byId('history').innerText.includes('売上は12%') && byId('history').innerText.includes('今日'),'history');
        check(!shown(byId('hero')) && !source.value,'after send');
        const text=result.querySelector('.card-text').innerText;
        click('コピー',result);
        await wait(()=>named('コピー済',result),'copy feedback');
        check(copied===text,'clipboard');
        await wait(()=>named('コピー',result),'copy restored');

        // 戻し訳。伝わる・直せる・誤りの 3 段階
        click('戻し訳',result);
        await wait(()=>!busy,'back');
        const verdict=()=>card().querySelector('[data-verdict]');
        check(verdict().dataset.verdict==='ok' && shown(card().querySelector('.back')) && named('戻し訳',card()).getAttribute('aria-pressed')==='true','back ok');
        const checks=jobs.filter(job=>job.kind==='backcheck').length;
        click('戻し訳',card());
        check(!card().querySelector('.back') && document.activeElement===named('戻し訳',card()),'back hidden');
        click('戻し訳',card());
        check(verdict() && jobs.filter(job=>job.kind==='backcheck').length===checks,'back kept');
        pick('stylePick','ビジネス');
        setPref('notesLevel','off');
        setPref('autoBackCheck','on');
        await send('CAUTIONCANARY を 3 件出す。');
        check(verdict()?.dataset.verdict==='caution' && all('.back li',card()).length===2 && !card().querySelector('.notes'),'back caution '+card().innerText);
        setPref('autoBackCheck','off');
        await send('WRONGCANARY を 3 件出す。');
        check(!card().querySelector('.back'),'back on demand');
        click('戻し訳',card());
        await wait(()=>!busy,'back wrong');
        check(verdict().dataset.verdict==='wrong' && shown(named('もう一度確かめる',card())),'back wrong');
        const wrong=turnOf();
        click('指摘に沿って直す',card());
        await wait(()=>!busy,'fix');
        body=jobs.at(-1).body;
        check(turnOf()!==wrong && body.action==='refine' && /WRONGCANARY/.test(body.instruction) && body.quotedTranslation && /^Revised/.test(card().querySelector('.card-text').innerText),'fix request');

        // 戻し訳が失敗しても、訳文は残す
        intercept=path=>path==='/api/jobs/backcheck' && Response.json({code:'timeout'},{status:503});
        click('戻し訳',card());
        await wait(()=>!busy,'back failed');
        intercept=null;
        check(card().querySelector('.back .alert') && /^Revised/.test(card().querySelector('.card-text').innerText) && shown(named('もう一度確かめる',card())),'back failure');

        // 別の訳・調整・質問
        await send('売上は12%増加した。');
        const first=card().querySelector('.card-text').innerText;
        click('別の訳',card());
        await wait(()=>!busy,'alternatives');
        check(all('.alt',card()).length===3,'alternatives');
        check(shown(named('この訳を使う',card().querySelector('.alt'))),'alternative action');
        click(card().querySelector('.alt'));
        check(/^In short/.test(card().querySelector('.card-text').innerText) && card().querySelector('.alt p').innerText===first,'adopted');
        click('調整',card());
        check(shown(byId('quote')) && !shown(byId('langBar')) && /どう直しましょうか/.test(byId('quoteAsk').innerText) && document.activeElement===source,'refine bar');
        press('Escape',source,{});
        check(!shown(byId('quote')),'refine cancelled');
        click('調整',card());
        await send('もっと短く');
        check(jobs.at(-1).body.action==='refine' && jobs.at(-1).body.instruction==='もっと短く' && /訳文の調整/.test(turnOf().node.innerText) && card().querySelector('.notes'),'refined');
        click('質問',card());
        await send('なぜこの単語ですか？');
        check(jobs.at(-1).body.action==='ask' && card().querySelector('.callout') && /ヒント/.test(card().innerText),'asked');

        // 言語と条件
        check(byId('swap').getAttribute('aria-disabled')==='true','swap locked');
        byId('swapWrap').dispatchEvent(new PointerEvent('pointerenter'));
        check(shown(tip) && /入れ替えできません/.test(tip.innerText),'swap hint');
        byId('swapWrap').dispatchEvent(new PointerEvent('pointerleave'));
        pick('srcLang','日本語');
        byId('swap').click();
        check(byId('srcLang').innerText.trim().endsWith('英語') && byId('dstLang').innerText.trim().endsWith('日本語'),'swapped');
        setPref('manner','literal');
        setPref('unitMode','bn');
        await send('Sales increased by 12%.');
        body=jobs.at(-1).body;
        check(body.direction==='en_to_ja' && body.manner==='literal' && body.unitMode==='bn' && /直訳/.test(card().querySelector('.tab').innerText) && /売上/.test(card().innerText),'reverse '+card().innerText);
        pick('srcLang','自動判定');
        check(byId('srcLang').innerText.trim()==='自動判定' && byId('dstLang').innerText.trim()==='日英自動','automatic language labels');
        pick('dstLang','日英自動');
        setPref('manner','natural');

        // 自動コピーと読み上げ
        setPref('autoCopy','on');
        await send('営業利益は15億円。');
        await wait(()=>copied===card().querySelector('.card-text').innerText,'auto copy');
        setPref('autoCopy','off');
        const spoken=[];
        intercept=(path,options)=>{
            if(path!=='/api/tts')return;
            spoken.push(JSON.parse(options.body));
            return Response.json({available:false});
        };
        click('読み上げ',card());
        await wait(()=>!speech,'speech end');
        intercept=null;
        check(spoken[0].lang==='en' && spoken[0].rate==='normal' && shown(named('読み上げ',card())),'speech request');

        // キャンセルとやり直し
        setPref('writingStyle','brief');
        write(source,'売上 CANCELCANARY');
        press('Enter',source,{});
        await wait(()=>busy && !byId('cancel').disabled,'cancel ready');
        const waiting=card().querySelector('.wait');
        check(!shown(byId('send')) && byId('cancel').innerText.trim()==='キャンセル' && shown(waiting) && /秒/.test(waiting.innerText),'progress');
        check(!shown(byId('progress')) && /秒/.test(byId('progress').textContent),'duplicate progress');
        byId('cancel').click();
        await wait(()=>!busy,'cancelled');
        check(card().matches('.failed') && /キャンセルしました/.test(card().innerText) && shown(byId('send')),'cancel card');
        setPref('writingStyle','business');
        for(const code of ['signin_required','timeout']){
            intercept=path=>path==='/api/jobs/text' && Response.json({code},{status:503});
            await send('売上 12%');
            check(card().matches('.failed') && Boolean(named('サインイン',card()))===(code==='signin_required'),'failure '+code);
        }
        intercept=null;
        click('もう一度',card());
        await wait(()=>!busy,'retried');
        check(!card().matches('.failed') && /12%/.test(card().innerText),'retry');
        write(source,'あ'.repeat(100001));
        press('Enter',source,{});
        check(!busy && /長すぎます/.test(byId('status').innerText) && source.value.length===100001,'length limit');
        write(source,'');
        await snippets();
        await inspectEnglish();
        for(const [w,h] of [[1100,500],[390,844],[390,500]])await mirror(w,h,(doc,inside)=>{
            inside('composer');
            check(all('.card',doc).every(node=>node.scrollWidth<=node.clientWidth+1),'card width '+w);
        });
        return 'turns='+chat.turns.length+' jobs='+jobs.length;
    }

    /* ---- Excel の一部を短く訳す */
    function paste(text,html=''){
        // ブラウザーと同じ順：貼り付けの知らせ、入力欄への反映、入力の知らせ。
        source.select();
        const data=new DataTransfer();
        data.setData('text/plain',text);
        if(html)data.setData('text/html',html);
        source.dispatchEvent(new ClipboardEvent('paste',{bubbles:true,cancelable:true,clipboardData:data}));
        write(source,text);
    }
    async function snippets(){
        const bar=byId('excelBar'),toggleFit=byId('fitToggle'),state=()=>byId('excelState').innerText;
        const line=()=>card().querySelector('.fit-line p').innerText,level=name=>{named(name,card().querySelector('.fit-line')).focus();click(name,card().querySelector('.fit-line'));};
        const sent=()=>jobs.filter(job=>job.body.action==='snippet_fit').length;

        // 1 つの文。長さを 3 段階で切り替え、一度訳した長さは送り直さない
        check(!shown(bar) && toggleFit.getAttribute('aria-pressed')==='false','snippet off');
        click(toggleFit);
        check(shown(bar) && state()==='短め部分訳' && shown(byId('excelLimit')) && !shown(byId('excelLines')) && document.activeElement===source,'snippet bar');
        check(byId('excelLevel').querySelector('[aria-checked=true]').innerText==='ちょうど良い短め','default length');
        await send('生産技術部 設備計画グループ');
        let body=jobs.at(-1).body;
        check(body.action==='snippet_fit' && body.fitLevel==='compact' && body.maxChars===0 && body.lineByLine===true && body.cellHints===null,'snippet request '+JSON.stringify(body));
        const compact=card().querySelector('.card-text').innerText;
        check(compact==='Prod. Eng., Equip. Planning' && line()==='原文幅 27 / 訳文幅 27（原文比 100%・目安内）' && !/枠/.test(card().innerText),'honest width '+line());
        check(card().querySelector('.tab').innerText.includes('短め部分訳（ちょうど良い短め）') && !named('別の訳',card()),'snippet tab');
        const count=sent();
        level('標準');
        await wait(()=>!busy,'standard length');
        body=jobs.at(-1).body;
        check(sent()===count+1 && body.fitLevel==='standard' && body.text==='生産技術部 設備計画グループ' && /^Production Engineering Department/.test(card().querySelector('.card-text').innerText) && /標準/.test(card().querySelector('.tab').innerText),'standard '+card().innerText);
        level('さらに短く');
        await wait(()=>!busy,'tight length');
        check(sent()===count+2 && jobs.at(-1).body.fitLevel==='tight','tight');
        level('ちょうど良い短め');
        check(!busy && sent()===count+2 && card().querySelector('.card-text').innerText===compact && document.activeElement.innerText==='ちょうど良い短め','cached length');
        click('コピー',card());
        await wait(()=>copied===compact && copiedHtml==='','snippet copy');
        click('戻し訳',card());
        await wait(()=>!busy,'snippet back');
        check(card().querySelector('.back') && jobs.at(-1).kind==='backcheck' && jobs.at(-1).body.id,'snippet back check');
        // サーバーの警告はカードに出し、同じ種類をまとめの警告で繰り返さない。戻し訳で確かめた抜けは消す。
        const noted=turnOf().run;
        check(Array.isArray(noted.warnings),'warnings kept');
        Object.assign(noted,{warnings:['大幅な短縮（意味の省略がないか確認）: 単文','訳文で「否定」が抜けていないか確認してください: 単文'],logic:['negation'],back:null});
        redraw(turnOf(),noted);
        check(all('.alert',card()).length===1 && all('.alert li',card()).map(node=>node.innerText).join('|')===noted.warnings.join('|'),'snippet warnings '+card().innerText);
        noted.back={text:'確認',verdict:'ok',issues:[]};
        redraw(turnOf(),noted);
        check(card().querySelector('.alert p').innerText===noted.warnings[0],'checked warning '+card().innerText);
        write(byId('excelLimit'),'900');
        byId('excelLimit').dispatchEvent(new Event('change'));
        check(byId('excelLimit').value==='500','limit range');
        write(byId('excelLimit'),'40');
        await send('生産技術部 設備計画グループ');
        check(jobs.at(-1).body.maxChars===40 && /目安内/.test(line()),'limit sent '+line());

        // 縦 1 列。空の行も位置も保つ
        write(source,'申請部署\n\n投資区分\n合計\n1,234');
        check(state()==='複数行（行ごとに翻訳）' && shown(byId('excelLines')) && !shown(byId('excelLimit')),'column bar '+state());
        await send(source.value);
        body=jobs.at(-1).body;
        check(body.lineByLine===true && body.maxChars===0 && all('.mini-table tr',card()).length===5 && line().startsWith('5行×1列・') && /セル目安内（全体 原文比 \d+%）$/.test(line()),'column '+line());
        click('コピー',card());
        await wait(()=>copied.split('\n').length===5 && copied.split('\n')[1]==='' && copied.endsWith('1,234') && copiedHtml==='','column copy');
        write(source,'一行目\n二行目');
        byId('excelLines').querySelector('input').click();
        check(state()==='短め部分訳' && shown(byId('excelLimit')),'one paragraph');
        byId('excelLines').querySelector('input').click();
        click(byId('excelClose'));
        check(!shown(bar) && !chat.fit && document.activeElement===source,'snippet closed');
        write(source,'');

        // Excel の範囲。結合・枠の幅・はみ出した文字・行ごとの補助の行を読み分ける
        const sheet=(rows,cols='<col width=21 span=4 style=\'width:16pt\'>')=>'<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><style>\n<!--table\n.xl65 {background:#CCFF99;}\n-->\n</style></head><body><table border=0 style=\'border-collapse:collapse\'>'+cols+'<!--StartFragment-->'+rows+'<!--EndFragment--></table></body></html>';
        const text='申請部署\t\t\t生産技術部 設備計画グループ\r\n\t\t\t1,234\r\n合計\t\t\t\r\n';
        const html=sheet('<tr height=20><td colspan=3 rowspan=2 class=xl65 width=63>申請部署</td><td class=xl65 width=200>生産技術部<span> </span>設備計画グループ</td></tr><tr><td class=xl65 align=right>1,234</td></tr><tr><td colspan=2 class=xl65 style=\'mso-ignore:colspan\'>合計</td><td></td><td></td></tr><![if supportMisalignedColumns]><tr height=0 style=\'display:none\'><td width=21></td><td width=21></td><td width=21></td><td width=200></td></tr><![endif]>','<col width=21 span=3><col width=200>');
        paste(text,html);
        check(shown(bar) && state()==='Excel範囲 3行×4列（枠幅取得済）' && !shown(byId('excelLimit')) && !shown(byId('excelLines')),'excel paste '+state());
        await mirror(390,844,(doc,inside)=>{for(const id of ['excelBar','excelLevel','excelClose','fitToggle','stylePick','send'])inside(id);});
        await send(source.value);
        body=jobs.at(-1).body;
        const hints=body.cellHints.cells;
        check(body.cellHints.hasBoxWidths && hints.length===3 && hints.every(row=>row.length===4) && JSON.stringify(hints[0])==='[{"colspan":3,"rowspan":2,"boxChars":7},{"skip":true},{"skip":true},{"colspan":1,"rowspan":1,"boxChars":25}]' && hints[1].filter(cell=>cell.skip).length===3 && hints[2][0].colspan===1 && hints[2][0].boxChars===4,'hints '+JSON.stringify(hints));
        check(!shown(bar) && !chat.fit,'automatic mode ends');
        const cells=all('.mini-table td',card());
        check(cells[0].colSpan===3 && cells[0].rowSpan===2 && cells[0].title.includes('原文：申請部署') && /枠目安 7字に対し \d+字/.test(cells[0].title) && cells.length===7,'mini table '+cells.length);
        check(/^3行×4列・\d\/3セル枠目安内（全体 原文比 \d+%）$/.test(line()) && Boolean(card().querySelector('td.over'))===/色の付いたセル/.test(card().innerText) && card().innerText.includes('貼り付け先も同じ範囲（3行×4列）を選択します'),'table notes '+card().innerText);
        const first=cells[0].innerText;
        click('コピー',card());
        await wait(()=>copiedHtml && named('コピー済（3行×4列のまま貼付）',card()),'merged copy');
        await wait(()=>named('コピー',card()),'merged copy restored');
        check(copied===turnOf().run.fit.displayText && /^<style>[\s\S]*#CCFF99/.test(copiedHtml) && copiedHtml.includes('<td colspan=3 rowspan=2 class=xl65 width=63>'+first+'</td>') && copiedHtml.includes('align=right>1,234</td>') && !/申請部署|生産技術部|Fragment|supportMisaligned/.test(copiedHtml),'merged html '+copiedHtml);
        level('さらに短く');
        await wait(()=>!busy,'tight table');
        check(JSON.stringify(jobs.at(-1).body.cellHints)===JSON.stringify(body.cellHints) && jobs.at(-1).body.fitLevel==='tight' && /さらに短く/.test(card().querySelector('.tab').innerText),'table length');
        copiedHtml='';
        click('コピー',card());
        await wait(()=>/#CCFF99/.test(copiedHtml),'merged copy after switch');

        // 形を変えたら枠の情報を捨てる。書式を読めない貼り付けはタブで見分け、普通の文では入らない
        paste(text,html);
        write(source,source.value.replace('申請部署','申請部門'));
        check(/枠幅取得済/.test(state()),'same shape kept');
        write(source,source.value.replace('\t',''));
        check(!chat.excel && state()==='表の範囲 3行×4列','changed shape '+state());
        paste('申請部署\t合計\n投資区分\t1,234');
        check(state()==='表の範囲 2行×2列','plain table');
        await send(source.value);
        check(jobs.at(-1).body.cellHints===null && !/左上1セル/.test(card().innerText) && /セル目安内/.test(line()),'plain result');
        check(/\n目安幅 \d+ に対し \d+（原文比 \d+%・目安(内|超過)）$/.test(card().querySelector('td').title),'plain title '+card().querySelector('td').title);
        copiedHtml='x';
        click('コピー',card());
        await wait(()=>copiedHtml==='','text only copy');
        check(copied.split('\n').length===2 && copied.split('\t').length===3,'plain copy');
        paste('申請部署\n合計',sheet('<tr><td width=72>申請部署</td></tr><tr><td>合計</td></tr>','<col width=72>'));
        check(state()==='Excel範囲 2行×1列（枠幅取得済）' && !shown(byId('excelLines')),'excel column '+state());
        paste('普通の文です。','<p>普通の文です。</p>');
        check(!shown(bar) && !chat.fit,'prose paste');
        write(source,'');
        const kept=chat;
        press('n');
        clip={text:'合計',html:sheet('<tr><td width=72>合計</td></tr>','<col width=72>')};
        click('Excel範囲を短め設定で貼り付け',byId('starters'));
        await wait(()=>source.value==='合計','starter paste');
        check(state()==='Excel範囲 1行×1列（枠幅取得済）' && shown(byId('excelLimit')),'starter range '+state());
        press('n');
        check(!shown(bar),'fresh mode');
        // 読み取りの許可に答えないまま待たせても、欄はすぐ開く。取りやめたあとに届いた内容は入れない
        const readNow=navigator.clipboard.read;
        let allow;
        navigator.clipboard.read=()=>new Promise(resolve=>{allow=()=>resolve(readNow());});
        click('Excel範囲を短め設定で貼り付け',byId('starters'));
        check(shown(bar) && document.activeElement===source,'starter while waiting');
        click(byId('excelClose'));
        allow();
        await new Promise(resolve=>setTimeout(resolve,50));
        check(!source.value && !shown(bar),'late clipboard ignored');
        navigator.clipboard.read=readNow;
        clip={text:'A\tB\n1\t2'};
        await pasteAfterFocus('Excel範囲を短め設定で貼り付け');
        check(state()==='表の範囲 2行×2列','first permission range '+state());
        press('n');
        navigator.clipboard.read=async()=>{throw new Error('denied');};
        click('Excel範囲を短め設定で貼り付け',byId('starters'));
        await new Promise(resolve=>setTimeout(resolve,50));
        check(shown(bar) && document.activeElement===source && shown(byId('status')) && /読み取れませんでした。.*Ctrl\+V/.test(byId('status').innerText),'starter denied');
        click(byId('excelClose'));
        navigator.clipboard.read=readNow;
        clip={text:''};
        click('Excel範囲を短め設定で貼り付け',byId('starters'));
        await wait(()=>shown(bar) && /文章がありません。.*コピー/.test(byId('status').innerText),'starter empty');
        check(shown(byId('status')) && document.activeElement===source,'starter empty warning');
        await send('合計');
        check(shown(bar) && chat.fit==='on','chosen mode stays');
        click(byId('excelClose'));
        showChat(kept);
    }

    /* ---- チャット・学習・履歴 */
    async function lessons(){
        await finishIntro();
        await send('売上は12%増加した。');
        press('2');
        check(chat.turns.length===1 && /相談/.test(source.placeholder),'same thread');
        await send('15% をどう書きますか？');
        let job=jobs.at(-1);
        check(job.kind==='chat' && job.body.history.length===0 && /数値は 15/.test(card().innerText) && card().querySelector('.callout[data-tone=warn]'),'chat '+card().innerText);
        check(document.querySelector('.divider').innerText.includes('チャットに切り替え'),'divider');
        for(const text of ['二つ目','三つ目','四つ目','五つ目'])await send(text);
        check(jobs.at(-1).body.history.length===6,'history sent '+jobs.at(-1).body.history.length);

        press('3');
        await send('Thank you for the informations.');
        job=jobs.at(-1).body;
        check(job.submode==='correction','correction');
        check(card().querySelector('del') && all('.scores>div',card()).length===4 && /CEFR B1/.test(card().innerText) && /3 \/ 4/.test(card().innerText),'marks '+card().innerText);
        click('修正後のみ',card());
        check(!card().querySelector('del') && /for the information\./.test(card().querySelector('.diff').innerText),'clean text');
        check(card().querySelector('.phrases') && /もっと自然な言い方/.test(card().innerText),'phrases');
        click('質問',card());
        await send('なぜ s を付けないのですか？');
        check(jobs.at(-1).kind==='chat' && /informations/.test(jobs.at(-1).body.message) && /添削への質問/.test(turnOf().node.innerText),'lesson question');
        press('3');
        click('解説',byId('learnKind'));
        await send('put off');
        check(jobs.at(-1).body.submode==='explain' && all('.phrase',card()).length===2 && /語源・成り立ち/.test(card().innerText) && !/\[object/.test(card().innerText),'explain');

        click('特訓',byId('learnKind'));
        pick('levelPick','上級');
        write(source,'');
        byId('send').click();
        await wait(()=>!busy,'quiz');
        job=jobs.at(-1).body;
        check(job.submode==='quiz_generate' && job.level==='advanced' && !job.avoid.length,'quiz request');
        const question=turnOf();
        check(!shown(card().querySelector('.quiz .callout')),'hint closed');
        click('ヒント',card());
        check(shown(card().querySelector('.quiz .callout')),'hint');
        const field=card().querySelector('textarea');
        check(named('回答する',card()).disabled,'empty answer');
        write(field,'Could we share informations?');
        press('Enter',field);
        await wait(()=>!busy,'grade');
        job=jobs.at(-1).body;
        check(job.submode==='quiz_grade' && job.question===question.quiz.question && card().querySelector('.verdict.close') && /模範解答/.test(card().innerText) && field.readOnly,'grade '+card().innerText);
        click('次の問題',card());
        await wait(()=>!busy,'next quiz');
        check(jobs.at(-1).body.avoid.includes(question.quiz.question) && turnOf().quiz.question!==question.quiz.question,'next question');
        await mirror(390,844,doc=>check(all('.card',doc).every(node=>node.scrollWidth<=node.clientWidth+1),'lesson width'));

        await inspectEnglish();
        // 履歴は画面のメモリだけにあり、探す・名前を変える・消すができる
        const kept=chat;
        press('n');
        check(chat!==kept && chat.mode==='learn' && !chat.turns.length,'fresh thread');
        press('1');
        await send('別の会話です。');
        press('k');
        write(searchInput,'informations');
        check(searchRows.length===1 && /informations/.test(searchList.innerText),'found');
        write(searchInput,'読み上げ');
        check(/一致する履歴がありません/.test(searchList.innerText),'labels excluded');
        write(searchInput,'informations');
        press('Enter',searchInput,{});
        check(!search.open && chat===kept,'opened');
        const row=()=>byId('history').querySelector('[aria-current=true]').parentElement;
        const operate=label=>{
            const menu=row().querySelector('[aria-haspopup=menu]');
            menu.closedAt=0;
            menu.click();
            all('.pop:popover-open .item').find(item=>item.innerText.trim()===label).click();
        };
        operate('名前を変更');
        const input=byId('history').querySelector('input');
        input.value='英語の練習';
        press('Enter',input,{});
        check(chat.title==='英語の練習' && byId('sessionName').textContent==='英語の練習','renamed');
        for(const action of ['escape','backdrop','cancel']){
            operate('削除');
            await answerDialog(action);
            check(chats.includes(kept),'kept '+action);
        }
        operate('削除');
        await answerDialog('accept');
        check(!chats.includes(kept) && !chat.turns.length && !document.body.innerText.includes('英語の練習'),'deleted');
        const saved=JSON.stringify(await api('settings'));
        check(!/informations|売上/.test(saved) && !localStorage.length && !sessionStorage.length && !(await indexedDB.databases()).length,'persisted');
        window.dispatchEvent(new Event('pagehide'));
        check(!source.value && !stream.childElementCount && !byId('history').childElementCount,'cleared on close');
        return 'jobs='+jobs.length;
    }

    /* ---- 添付 */
    const upload=(name,content,type='')=>{
        const transfer=new DataTransfer();
        transfer.items.add(new File([content],name,{type}));
        return transfer;
    };
    const choose=transfer=>{
        byId('file').files=transfer.files;
        byId('file').dispatchEvent(new Event('change',{bubbles:true}));
    };
    async function attachments(){
        await finishIntro();
        press('2');
        const csv=upload('実績.csv','営業利益は15億円を超えない,00123','text/csv');
        window.dispatchEvent(new DragEvent('dragenter',{dataTransfer:csv}));
        check(shown(byId('dropCover')),'drop cover');
        document.body.dispatchEvent(new DragEvent('drop',{bubbles:true,cancelable:true,dataTransfer:csv}));
        check(!shown(byId('dropCover')) && chat.mode==='translate' && byId('attachName').innerText==='実績.csv' && !shown(source) && !shown(byId('gridBar')),'attached');
        byId('detach').click();
        check(!attachment && shown(source) && document.activeElement===source,'detached');
        setPref('unitMode','bn');
        choose(csv);
        byId('send').click();
        await wait(()=>!busy,'csv');
        check(jobs.at(-1).kind==='file' && jobs.at(-1).body.name==='実績.csv' && jobs.at(-1).body.unitMode==='bn' && !jobs.at(-1).body.layoutMode,'csv request');
        check(/Operating Profit does not exceed 1.5bn/.test(card().querySelector('.peek')?.innerText),'csv preview '+card().innerText);
        click('ダウンロード',card());
        let file=files.pop();
        check(file.name==='実績_翻訳.csv' && await file.blob.text()==='Operating Profit does not exceed 1.5bn,00123','csv content');
        choose(upload('memo.txt','売上は12%増加した。\r\n'));
        byId('send').click();
        await wait(()=>!busy,'text file');
        click('ダウンロード',card());
        file=files.pop();
        check(file.name==='memo_翻訳.txt' && /12%/.test(await file.blob.text()) && /12%/.test(card().querySelector('.peek').innerText),'text content');
        const count=jobs.length;
        for(const [name,content,reason] of [['setup.zip','x',/対応していない/],['empty.csv','',/空です/]]){
            choose(upload(name,content));
            check(!attachment && reason.test(byId('status').innerText),'rejected '+name);
            write(source,'売');
            check(!shown(byId('status')),'notice left after typing '+name);
            choose(upload(name,content));
            check(shown(byId('status')),'rejected again '+name);
            choose(upload('実績.csv','売上,1','text/csv'));
            check(attachment && !shown(byId('status')),'notice left after attaching '+name);
            byId('detach').click();
            write(source,'');
        }
        report('接続の失敗','bad');
        write(source,'売');
        check(shown(byId('status')),'other failure kept');
        write(source,'');
        report('');
        const big=new File(['x'],'large.csv');
        Object.defineProperty(big,'size',{value:48*1024*1024});
        attachFile(big);
        check(!attachment && /大きすぎます/.test(byId('status').innerText) && jobs.length===count,'large file');
        choose(upload('帳票.xlsx','PK'));
        check(shown(byId('gridBar')) && byId('gridFit').checked && byId('gridVision').checked,'grid options');
        await mirror(390,844,(doc,inside)=>{for(const id of ['composer','gridFit','gridVision','send'])inside(id);});
        byId('gridFit').click();
        await pendingSettings;
        check(byId('gridVision').disabled && (await api('settings')).xlsxLayoutMode==='preserve','grid off');
        byId('gridFit').click();
        byId('gridVision').click();
        byId('send').click();
        await wait(()=>!busy,'broken book');
        const body=jobs.at(-1).body;
        check(body.layoutMode==='grid_pdf_fit' && body.visionCheck===false && card().matches('.failed') && /Excel/.test(card().innerText),'broken book '+card().innerText);
        await inspectEnglish();
        press('n');
        click('クリップボードから貼り付け');
        await wait(()=>source.value==='貼り付け 12%','paste');
        press('n');
        await pasteAfterFocus('クリップボードから貼り付け');
        return 'jobs='+jobs.length;
    }

    /* ---- 設定 */
    async function preferences(){
        await finishIntro();
        press(',');
        await wait(()=>/登録用語/.test(byId('termCount').textContent) && byId('presetStyles').childElementCount>9,'settings data');
        const panesShown=()=>all('.pane',settings).filter(shown).map(pane=>pane.dataset.pane);
        for(const item of all('#settingsNav button')){
            item.click();
            check(panesShown().join()===item.dataset.pane && byId('settingsTitle').innerText===item.innerText.trim() && settings.scrollWidth<=settings.clientWidth,'pane '+item.dataset.pane);
        }
        for(const [w,h] of [[390,844],[1100,500]])await mirror(w,h,(doc,inside)=>{
            inside(asModal(doc,'settings'),'settings');
            inside('settingsClose');
        });
        write(settingsSearch,'金額');
        check(panesShown().includes('general') && shown(byId('units')) && !shown(byId('motion')),'search hit');
        write(settingsSearch,'菖蒲');
        check(panesShown().join()==='look','search theme '+panesShown());
        write(settingsSearch,'zzzz');
        check(!panesShown().length && shown(byId('settingsEmpty')),'search empty');
        write(settingsSearch,'');
        check(panesShown().length===1,'search cleared');

        showPane('general');
        const oku=byId('units').querySelector('[data-value=oku]');
        oku.focus();
        press('ArrowRight',oku,{});
        check(prefs.unitMode==='bn' && document.activeElement.dataset.value==='bn' && byId('unitSample').innerText==='120bn','arrow keys');
        await pendingSettings;
        check((await api('settings')).unitMode==='bn','unit saved');

        await inspectThemes();
        await inspectLanguage();

        // 文体
        showPane('styles');
        const addStyle=(name,instruction)=>{
            click(byId('styleAdd'));
            write(byId('styleName'),name);
            write(byId('styleInst'),instruction);
            byId('styleSave').click();
        };
        addStyle('社内報','STYLECANARY 親しみやすく書く');
        await wait(()=>writingStyles.custom.length===1 && byId('styleForm').hidden,'style added');
        addStyle('社内報','別の指示');
        await wait(()=>shown(byId('styleStatus')),'style conflict');
        check(/同じ名前/.test(byId('styleStatus').innerText) && !byId('styleForm').hidden,'conflict message');
        byId('styleCancel').click();
        click(byId('settings').querySelector('.row-main[aria-label="社内報を編集"]'));
        check(byId('styleInst').value.includes('STYLECANARY') && byId('styleSave').innerText==='文体を保存','style form');
        write(byId('styleDesc'),'記事向け');
        byId('styleSave').click();
        await wait(()=>/記事向け/.test(byId('customStyles').innerText),'style edited');

        // 用語集
        showPane('terms');
        const save=(from,to)=>{write(term,from);write(target,to);byId('save').click();};
        save('合成語','First');
        await wait(()=>glossaryTerms.length===1,'term added');
        save('合成語','Second');
        await wait(()=>shown(byId('termStatus')),'term conflict');
        check(/すでに登録/.test(byId('termStatus').innerText),'conflict wording');
        click(byId('settings').querySelector('.row-main[aria-label="合成語を編集"]'));
        check(term.readOnly && target.value==='First' && shown(byId('reset')),'term form');
        write(target,'Synthetic');
        byId('save').click();
        await wait(()=>glossaryTerms[0]?.Target==='Synthetic' && !term.readOnly,'term edited');
        save('試験語','Trial');
        await wait(()=>glossaryTerms.length===2,'second term');
        write(byId('termFilter'),'trial');
        check(all('#terms .set-row').length===1 && /登録用語 2 件/.test(byId('termCount').innerText),'term filter');
        write(byId('termFilter'),'');
        for(const code of ['invalid_term','invalid_glossary']){
            intercept=path=>path==='/api/glossary' && Response.json({code},{status:400});
            await loadTerms({source:'x',target:'y'},'POST');
            check(/。.+。/.test(byId('termStatus').innerText),'term failure '+code);
        }
        intercept=null;
        await loadTerms();
        click('試験語を削除');
        await answerInline(byId('settings'),'用語を削除','cancel');
        check(glossaryTerms.length===2,'term kept');
        click('試験語を削除');
        await answerInline(byId('settings'),'用語を削除','accept');
        await wait(()=>glossaryTerms.length===1,'term deleted');

        await inspectUpdates();
        await inspectConnection();
        showPane('shot');
        check(shown(byId('ocrConfirm')) && byId('hotkeyState').innerText,'snapshot settings');
        byId('ocrConfirm').click();
        await pendingSettings;
        check((await api('settings')).ocrConfirm==='off','capture confirmation saved');
        settings.dispatchEvent(new MouseEvent('click',{bubbles:true,clientX:1,clientY:1}));
        await sleep(0);
        check(!settings.open && document.activeElement===byId('settingsOpen'),'closed by backdrop');

        // 作った文体と用語で訳し、使っている文体を消したら既定へ戻る
        pick('stylePick','社内報');
        await send('合成語は12%です。');
        check(jobs.at(-1).body.style.startsWith('custom:') && /^Custom: /.test(card().querySelector('.card-text')?.innerText) && /社内報/.test(card().querySelector('.tab').innerText),'custom style '+card().innerText);
        openSettings('styles');
        await wait(()=>named('社内報を削除'),'style row');
        click('社内報を削除');
        await answerInline(byId('settings'),'文体を削除','cancel');
        check(writingStyles.custom.length===1,'style kept');
        click('社内報を削除');
        await answerInline(byId('settings'),'文体を削除','accept');
        await wait(()=>!writingStyles.custom.length,'style deleted');
        check(prefs.writingStyle==='business' && /ビジネス/.test(byId('stylePick').textContent),'style fallback');
        settings.close();
        intercept=(path,options)=>path==='/api/settings' && options.method==='POST' && Response.json({code:'settings_save_failed'},{status:500});
        await setPref('notesLevel','concise');
        intercept=null;
        check(/設定を保存できません/.test(byId('status').innerText),'save failure');
        return 'panes=10 updates='+probeRequests.length;
    }
    /* ---- 表示言語。利用者の入力・ファイル名・Copilot の文・見本の帳票を除き、日本語が残っていないことを見る */
    const foreign='.bubble,.card-text,.prose,.diff,.notes,.alts p,.alts small,.back .text,.back li,.mini-table,.remarks,.phrases h4,.phrases h4+span,.phrases dd,.quiz .q,.quiz-scene,.callout p,.card-head h3,.peek,'+
        '.past,.fname,#sessionName,#quoteText,#attachName,.saved span,.quoted,textarea,.grid-sheet,.sheet-tabs,#terms,#customStyles,#customThemes,.places,#pdfThumbs canvas,#pdfPrintView,.ob-art text,[translate=no],script';
    // 文の中に入る利用者の付けた名前（シート・テーマ）は、取り除いてから見る。
    const givenNames=()=>[...customThemes.map(item=>item.name),...(bench?bench.sheets.map(item=>item.name):[])].sort((a,b)=>b.length-a.length);
    const japanese={test:text=>/[ぁ-んァ-ヶ一-龯]/.test(givenNames().reduce((rest,name)=>rest.replaceAll(name,''),String(text)))};
    function leftovers(){
        const found=[],walker=document.createTreeWalker(document.body,NodeFilter.SHOW_ELEMENT|NodeFilter.SHOW_TEXT,
            node=>node.nodeType===1 && node.matches(foreign)?NodeFilter.FILTER_REJECT:NodeFilter.FILTER_ACCEPT);
        while(walker.nextNode()){
            const node=walker.currentNode;
            if(node.nodeType===3){if(japanese.test(node.data))found.push(node.parentElement.id+':'+node.data);continue;}
            for(const key of ['aria-label','title','placeholder','alt','data-title'])if(japanese.test(node.getAttribute(key)||''))found.push(node.id+' '+key+':'+node.getAttribute(key));
        }
        // 言語名のように訳さない要素も、読み上げの名前は英語にする。
        for(const node of all('[translate=no][aria-label],[translate=no] [aria-label],[data-setting][aria-label]')){
            const name=node.getAttribute('aria-label');
            if(japanese.test(name))found.push(node.id+' aria-label:'+name);
        }
        for(const node of [source,byId('styleInst')])if(japanese.test(node.placeholder))found.push(node.id+':'+node.placeholder);
        return found;
    }
    const inEnglish=label=>{const found=leftovers();check(!found.length,'Japanese left '+label+' '+found.slice(0,6).join(' | '));};
    const wordsNow=()=>all('body *').filter(node=>!node.closest('#headline,script,#progress')).flatMap(node=>[...node.childNodes].filter(item=>item.nodeType===3).map(item=>item.data)
        .concat(['aria-label','title','placeholder','alt','data-title'].map(key=>node.getAttribute(key)||''))).join('\n');
    async function inspectEnglish(){
        const before=wordsNow();
        setPref('uiLang','en');
        check(page.lang==='en','page language');
        inEnglish(scenario);
        check(all('.card').every(node=>node.scrollWidth<=node.clientWidth+1),'English card width');
        setPref('uiLang','ja');
        check(page.lang==='ja' && wordsNow()===before,'Japanese restored');
        await pendingSettings;
    }
    async function inspectLanguage(){
        showPane('general');
        const before=wordsNow();
        click('English',byId('uiLang'));
        check(page.lang==='en' && byId('settingsTitle').innerText==='General' && settings.open,'switched without reload');
        check(byId('uiLang').getAttribute('aria-label')==='Display language','language label in English');
        await pendingSettings;
        check((await api('settings')).uiLang==='en','language saved');
        for(const item of all('#settingsNav button')){
            item.click();
            check(item.scrollHeight<=item.clientHeight && byId('settingsTitle').innerText===item.innerText.trim() && settings.scrollWidth<=settings.clientWidth,'English pane '+item.dataset.pane);
            check(all('.btn,.seg button',settings).filter(shown).every(node=>node.scrollWidth<=node.clientWidth+1),'English buttons '+item.dataset.pane);
        }
        write(settingsSearch,'theme');
        check(shown(settings.querySelector('[data-pane=look]')) && byId('settingsTitle').innerText==='Search results','English search');
        write(settingsSearch,'');
        click(byId('styleAdd').offsetParent?byId('styleAdd'):settingsNav.querySelector('[data-pane=styles]'));
        inEnglish('settings');
        for(const [names,show] of [[styleErrors,styleFailure],[themeErrors,themeFailure]])for(const code of [...names.keys(),'other']){show(new Error(code));inEnglish('failure '+code);}
        notifyAt(byId('styleStatus'),'','info');
        notifyAt(byId('themeStatus'),'','info');
        const updateNow=[...update.childNodes];
        for(const code of updateMessages.keys()){showUpdateFailure(new Error(code));inEnglish('update '+code);}
        update.replaceChildren(...updateNow);
        for(const code of [...failureGuide.keys(),'other']){showFailure(new Error(code));inEnglish('failure '+code);}
        report('');
        for(const step of [undefined,...Object.keys(stepLabels),'other']){const label=waitLabel({step});check(!japanese.test(label),'step '+step);}
        for(const message of ['大幅な短縮（意味の省略がないか確認）: Form!A1、Form!B2','訳文で「税抜」が抜けていないか確認してください: 2行3列','訳せなかった項目が 2 件あり、原文のまま残しています（Form A1、Form B2 ほか）。',
            '訳の抜けや条件の違いが疑われる箇所が 1 件あります。原文と見比べてください（Form A1）。','翻訳後のページ数が原本より増えました（原本 1 ページ、翻訳後 2 ページ）。',
            '文字を小さくしても枠に収まらない箇所が 1 件あります。訳文を短くするか、行の高さを広げてください（Form A1）。','原本の文字サイズ、印刷倍率、または指定した文字サイズにより、紙面で 6.5pt を下回る文字が 3 件あります。',
            '画像チェックで、文字の収まりを目で確かめてほしい箇所が 1 件あります（Form A1）。','文字ごとの色や太字が多く、書式を 1 種類にまとめた箇所が 1 件あります（Form A1）。','訳せなかった箇所が 2 か所あり、原文のまま残しています。',
            '枠からのはみ出し: Form!A1','PDF を作れませんでした。翻訳した Excel ファイルは保存できます。','原文の税込に当たる表現が、訳文に見当たりません。','原文の否定（ない・未達など）に当たる語が、訳文に見当たりません。見比べて確かめてください。','原文と訳文で、数値がそろっていません（12、15%）。']){
            const text=String(serverText(message));
            check(!japanese.test(text) && (!/A1/.test(message) || /A1/.test(text)),'server wording '+text);
        }
        settings.close();
        for(const mode of ['chat','learn','translate']){
            setMode(mode);
            inEnglish('mode '+mode);
            byId('modeSettings').click();
            inEnglish('options '+mode);
            closePop();
        }
        for(const anchor of ['srcLang','dstLang','stylePick']){byId(anchor).click();inEnglish('menu '+anchor);closePop();byId(anchor).closedAt=0;}
        openSearch();
        inEnglish('search');
        search.close();
        openOnboarding();
        for(let i=0;i<4;i++){
            inEnglish('intro '+i);
            check(intro.scrollWidth<=intro.clientWidth,'English intro width '+i);
            if(i<3)byId('obNext').click();
        }
        await finishOnboarding();
        for(const [w,h] of [[1100,500],[768,800],[390,844]])await mirror(w,h,(doc,inside)=>{
            for(const id of ['composer','send','modeSettings','srcLang','stylePick','fitToggle','snapshot','headline'])inside(id);
            check(all('.side-note,#bridgeLabel',doc).every(node=>node.scrollWidth<=node.clientWidth),'English sidebar '+w);
        });
        check(!untranslated.size,'missing wording '+[...untranslated].slice(0,5).join(' | '));
        byId('settingsOpen').focus();
        click(byId('settingsOpen'));
        click('日本語',byId('uiLang'));
        check(page.lang==='ja' && byId('settingsTitle').innerText==='一般' && byId('newLabel').textContent==='新しく翻訳','Japanese again');
        check(byId('uiLang').getAttribute('aria-label')==='表示言語','language label in Japanese');
        await pendingSettings;
        check((await api('settings')).uiLang==='ja' && wordsNow().length>=before.length*.9,'Japanese saved');
        const tray=settings.querySelector('[data-setting=trayResident]');
        check(!tray.checked && /タスクトレイに常駐/.test(tray.closest('.set-row').innerText),'tray default');
        for(const value of ['on','off']){
            tray.click();
            await pendingSettings;
            check((await api('settings')).trayResident===value,'tray '+value);
        }
    }
    /* ---- カスタムテーマ */
    async function inspectThemes(){
        showPane('look');
        const form=byId('themeForm'),list=byId('customThemes'),color=name=>getComputedStyle(page).getPropertyValue('--'+name).trim();
        const slide=(id,value)=>write(byId(id),String(value)),started=prefs.preset;
        const settled=async()=>{await pendingSettings;await sleep(0);};
        prefs.motion='off';
        applyPrefs();
        check(!shown(form) && !shown(list),'no theme yet');
        click(byId('themeAdd'));
        check(shown(form) && page.dataset.preset==='custom:draft' && document.activeElement===byId('themeName'),'theme form');
        const first=color('hue');
        slide('themeHue',20);
        slide('themeAccent',140);
        click('鮮やか',byId('themeSurface'));
        check(color('hue')==='20' && first!=='20' && byId('themeHueValue').innerText==='20°' && page.dataset.preset==='custom:draft','live preview '+color('hue'));
        const swab=document.createElement('span');
        settings.append(swab);
        const paint=name=>{place(swab,{color:'var(--'+name+')'});return getComputedStyle(swab).color;};
        for(const surface of byId('themeSurface').children)for(const theme of ['light','dark'])for(const hue of [0,60,120,195,260,320]){
            surface.click();
            slide('themeHue',hue);
            slide('themeAccent',(hue+90)%360);
            prefs.theme=theme;
            syncTheme();
            for(const [fg,bg,least] of [['ink','bg',4.5],['ink','fill',4.5],['muted','fill',4.5],['muted','bg',4.5],['on-primary','primary',4.5],['on-tint','tint',4.5],['line','card',3]]){
                const value=ratio(paint(fg),paint(bg));
                check(value>=least,'theme contrast '+[surface.dataset.value,theme,hue,fg,bg,value.toFixed(2)]);
            }
        }
        swab.remove();
        prefs.theme='system';
        syncTheme();
        byId('themeCancel').click();
        check(!shown(form) && page.dataset.preset===started && prefs.preset===started,'preview reverted');
        click(byId('themeAdd'));
        write(byId('themeName'),'夕暮れ');
        slide('themeHue',20);
        slide('themeAccent',140);
        byId('themeSave').click();
        await wait(()=>customThemes.length===1 && !shown(form),'theme added');
        await settled();
        const {id}=customThemes[0];
        check(id===prefs.preset && page.dataset.preset===id && (await api('settings')).preset===id && color('hue')==='20' && byId('themeNow').innerText==='今は「夕暮れ」です','theme saved '+id);
        check(list.querySelector('input').checked && all('input[type=radio]',preset).length===6 && !all('input:checked',preset).length,'one theme chosen');
        click(byId('settings').querySelector('.row-main[aria-label="夕暮れを編集"]'));
        check(byId('themeName').value==='夕暮れ' && byId('themeHue').value==='20' && byId('themeAccent').value==='140' && byId('themeSave').innerText==='テーマを保存','theme form filled');
        write(byId('themeName'),'朝焼け');
        slide('themeHue',40);
        byId('themeSave').click();
        await wait(()=>customThemes[0].name==='朝焼け' && !shown(form),'theme edited');
        await settled();
        check(color('hue')==='40' && page.dataset.preset===id && byId('themeNow').innerText==='今は「朝焼け」です','edit applied');
        write(settingsSearch,'朝焼け');
        check(shown(settings.querySelector('[data-pane=look]')),'theme search');
        write(settingsSearch,'');
        showPane('look');
        all('input[value=ocean]',preset)[0].click();
        check(page.dataset.preset==='ocean' && !list.querySelector('input').checked,'back to preset');
        list.querySelector('input').click();
        check(page.dataset.preset===id,'custom again');
        await settled();
        click(byId('themeAdd'));
        settings.close();
        await wait(()=>!themeDraft,'draft dropped');
        check(page.dataset.preset===id && !shown(form),'closing drops the draft');
        openSettings('look');
        await settled();
        await inspectEnglish();
        intercept=(path,options)=>path==='/api/themes' && options.method==='DELETE' && Response.json({code:'theme_locked'},{status:409});
        click('朝焼けを削除');
        await answerInline(byId('settings'),'テーマを削除','accept');
        await wait(()=>shown(byId('themeStatus')),'theme failure');
        intercept=null;
        check(customThemes.length===1 && /読み込めない/.test(byId('themeStatus').innerText),'theme kept');
        click('朝焼けを削除');
        await answerInline(byId('settings'),'テーマを削除','cancel');
        check(customThemes.length===1,'theme not deleted');
        click('朝焼けを削除');
        await answerInline(byId('settings'),'テーマを削除','accept');
        await wait(()=>!customThemes.length,'theme deleted');
        await settled();
        check(prefs.preset==='space' && page.dataset.preset==='space' && (await api('settings')).preset==='space' && !shown(list),'default after delete');
        // 読み込めないテーマが選ばれていても、画面は止まらない。
        prefs.preset='custom:000000000000';
        applyPrefs();
        check(byId('themeNow').innerText==='今は「カスタム」です' && color('hue') && page.dataset.preset===prefs.preset,'unknown theme');
        prefs.preset='space';
        applyPrefs();
    }
    async function inspectUpdates(){
        showPane('link');
        let status='available',applied=0,broken=false;
        intercept=path=>{
            if(path==='/api/update/check')return status==='update_network'?Response.json({code:status},{status:503}):Response.json({status,version:status==='available'?'0.0.2':'0.0.1'});
            if(path!=='/api/update/apply')return;
            applied++;
            return broken?Response.json({code:'update_failed'},{status:500}):Response.json({status:'pending',version:'0.0.2'});
        };
        const badge=byId('updateBadge'),nav=byId('settingsOpen');
        const state=available=>check(badge.hidden===!available && byId('apply').hidden===!available && nav.getAttribute('aria-label')===(available?'設定（更新あり）':'設定'),'update badge '+available);
        await wait(()=>!byId('check').disabled,'update ready');
        const again=async next=>{
            status=next;
            click(byId('check'));
            check(byId('check').disabled,'update checking');
            await wait(()=>!byId('check').disabled,'update checked');
            state(next==='available');
        };
        await again('available');
        byId('apply').click();
        await answerInline(byId('settings'),'次回起動で更新','cancel');
        check(!applied && /0\.0\.2/.test(update.innerText),'update declined');
        await again('current');
        await again('update_network');
        check(/更新先に接続できません/.test(update.innerText),'update network');
        await again('available');
        for(broken of [true,false]){
            const before=applied;
            byId('apply').click();
            await answerInline(byId('settings'),'次回起動で更新','accept');
            await wait(()=>applied>before && !byId('apply').disabled,'applied');
            state(broken);
        }
        check(/閉じてもう一度起動/.test(update.innerText),'update pending');
        intercept=null;
    }
    async function inspectConnection(){
        applyBridge({state:'signin_required'});
        check(byId('bridge').dataset.state==='signin_required' && /サインインが必要/.test(byId('signStatus').innerText) && /サインインが必要/.test(byId('bridgeLabel').textContent),'signin required');
        let asked=0;
        intercept=path=>{
            if(path!=='/api/signin')return;
            asked++;
            return Response.json({status:'signed_in'});
        };
        click(byId('signin'));
        check(byId('signin').disabled,'signin once');
        await wait(()=>!busy,'signin');
        intercept=null;
        check(asked===1 && byId('bridge').dataset.state==='ready' && /サインイン済み/.test(byId('signStatus').innerText),'signin ready');
    }

    /* ---- 方眼紙ワークベンチ。合成した申請書を、隠れた Excel で本当に仕上げる */
    async function workbench(){
        await finishIntro();
        const pdf=async name=>{
            const file=files.shift();
            check(file?.name===name && (await file.blob.slice(0,5).text())==='%PDF-','saved '+name+' got '+file?.name);
        };
        // 書き出した ZIP を末尾の一覧から読み、中の PDF と照らす。
        const zipped=async(name,inner)=>{
            const file=files.shift(),bytes=new Uint8Array(await file.blob.arrayBuffer()),data=new DataView(bytes.buffer);
            check(file.name===name && [...bytes.slice(0,4)].join()==='80,75,3,4','zip '+file.name);
            const end=bytes.length-22;
            check(data.getUint32(end,true)===0x06054b50 && data.getUint16(end+10,true)===inner.length,'zip end');
            let at=data.getUint32(end+16,true);
            check(at+data.getUint32(end+12,true)===end,'zip directory');
            for(const [title,base64] of inner){
                const size=data.getUint32(at+24,true),length=data.getUint16(at+28,true),head=data.getUint32(at+42,true);
                const text=(from)=>new TextDecoder().decode(bytes.slice(from,from+length));
                check(data.getUint32(at,true)===0x02014b50 && data.getUint32(head,true)===0x04034b50 && data.getUint16(at+8,true)===0x800 && text(at+46)===title && text(head+30)===title,'zip entry '+text(at+46));
                const saved=bytes.slice(head+30+length,head+30+length+size),wanted=bytesOf(base64);
                check(size===wanted.length && saved.every((byte,i)=>byte===wanted[i]) && String.fromCharCode(...saved.slice(0,5))==='%PDF-','zip content '+title);
                at+=46+length;
            }
        };
        const calm=(label,limit=250000)=>wait(()=>!busy,label,limit);
        choose(upload('申請書.xlsx',bytesOf(probeCase.book)));
        byId('send').click();
        await wait(()=>card()?.querySelector('.steps .now'),'steps',60000);
        check(all('.steps li',card()).length===4 && /画像で確かめる/.test(card().innerText),'step list');
        await calm('grid job');
        check(!card().matches('.failed'),'grid result '+card().innerText);
        await wait(()=>view==='bench','bench opened');
        let body=jobs.at(-1).body;
        check(body.layoutMode==='grid_pdf_fit' && body.visionCheck===true && body.name==='申請書.xlsx','grid request');
        check(bench.data.pdfEngine==='excel_com' && bench.report.origPages===1 && bench.report.finalPages===1,'engine '+bench.data.pdfEngine);
        const badges=byId('benchBadges').textContent;
        for(const pattern of [/1ページ維持/,/自動調整 \d+箇所/,/最小実効 [\d.]+pt/,/画像チェック済/])check(pattern.test(badges),'badge '+pattern+' '+badges);
        check(byId('benchPdfView').getAttribute('aria-pressed')==='true' && byId('benchPdfView').innerText.startsWith('PDF仕上がり比較') && byId('benchPdfView').textContent.trim()==='PDF仕上がり比較（日 / 英）' && byId('benchGridView').innerText.trim()==='方眼紙シート編集','views');
        await wait(()=>all('.spread img',benchBody).length===2 && all('.spread img',benchBody).every(image=>image.naturalWidth>1000 && image.offsetWidth>100),'page images');
        const pair=all('.spread img',benchBody).map(image=>image.getBoundingClientRect());
        check(pair[0].right<=pair[1].left && Math.abs(pair[0].top-pair[1].top)<2,'side by side');
        click('結果のみ',benchTools);
        check(all('.spread img',benchBody).length===1,'single');
        click('並べて比較',benchTools);
        check(unload(),'unsaved bench');
        click(byId('benchBoth'));
        await wait(()=>files.length,'zip file');
        await sleep(600);
        check(files.length===1,'one download '+files.length);
        await zipped('申請書_日英PDF.zip',[['申請書_日本語.pdf',bench.data.origPdfData],['申請書_英語.pdf',bench.data.pdfData]]);
        check(crc32(new TextEncoder().encode('123456789'))===0xcbf43926,'crc');
        check(!unload(),'saved bench');
        // 英語の原本では、表記と保存名の向きが入れ替わる。
        bench.data.direction='en_to_ja';
        drawBench();
        check(byId('benchPdfView').innerText.startsWith('PDF仕上がり比較') && byId('benchPdfView').textContent.trim()==='PDF仕上がり比較（英 / 日）' && all('.spread .lang,.spread figcaption',benchBody)[0].textContent.includes('EN'),'english source');
        click(byId('benchBoth'));
        await wait(()=>files.length,'english zip');
        await zipped('申請書_日英PDF.zip',[['申請書_英語(原本).pdf',bench.data.origPdfData],['申請書_日本語(翻訳).pdf',bench.data.pdfData]]);
        bench.data.direction='ja_to_en';
        drawBench();
        const exportFromMenu=async label=>{
            check(shown(byId('benchMore')),'export menu');
            pick('benchMore',label);
            await sleep(250); // メニューを閉じた直後の再オープン防止時間を待つ
        };
        await exportFromMenu('翻訳PDF');
        await wait(()=>files.length,'one file');
        await pdf('申請書_英語.pdf');
        await exportFromMenu('原本PDF');
        await wait(()=>files.length,'original file');
        await pdf('申請書_日本語.pdf');
        await exportFromMenu('翻訳Excel (.xlsx)');
        await wait(()=>files.length,'book file');
        const book=files.shift();
        check(book.name==='申請書_翻訳.xlsx' && (await book.blob.slice(0,2).text())==='PK','book');
        for(const [w,h] of [[1100,500],[390,844]])await mirror(w,h,(doc,inside)=>{
            for(const id of ['benchBoth','benchBack','benchPdfView','benchGridView'])inside(id);
            inside('benchMore');
        });

        // シートの編集。バッジからは、PDF の画面にいても該当する枠へ移る。
        const jumpBadge=kind=>byId('benchBadges').querySelector('[data-jump='+kind+']');
        const jumpFromBadge=async kind=>{
            const badge=jumpBadge(kind);
            if(shown(badge))return click(badge);
            click(byId('benchRest'));
            click(document.querySelector('.pop.notes:popover-open [data-jump='+kind+']'));
            await sleep(250);
        };
        await jumpFromBadge('smallest');
        check(bench.view==='grid' && shown(byId('cellPanel')) && bench.items.get(bench.selected).state.effectiveFontPt===bench.report.minEffectiveFontPt && document.activeElement===(shown(jumpBadge('smallest'))?jumpBadge('smallest'):byId('cellText')),'smallest jump');
        closeCell();
        const tuned=[...bench.items].filter(([,{state}])=>state.adjusted).map(([key])=>key),visited=[];
        for(let i=0;i<=tuned.length;i++){
            await jumpFromBadge('adjusted');
            check(benchBody.querySelector('.zone.picked').dataset.item===bench.selected && shown(byId('cellPanel')),'jump drawer '+i);
            visited.push(bench.selected);
            if(i===0)closeCell();
        }
        check(tuned.length===bench.report.adjustedCells && visited.join('|')===[...tuned,tuned[0]].join('|'),'jump order');
        check(getComputedStyle(benchBody.querySelector('.sheet-hint')).visibility==='hidden','hint while editing');
        const sheetTop=benchBody.querySelector('.grid-sheet').getBoundingClientRect().top+byId('sheetStage').scrollTop;
        closeCell();
        const guideLine=benchBody.querySelector('.sheet-hint');
        check(getComputedStyle(guideLine).visibility==='visible' && /枠をクリックすると訳文や文字サイズを手直しできます/.test(guideLine.innerText),'hint');
        check(Math.abs(benchBody.querySelector('.grid-sheet').getBoundingClientRect().top+byId('sheetStage').scrollTop-sheetTop)<1,'hint moved the sheet');
        const adjustedCount=bench.report.adjustedCells;
        bench.report.adjustedCells=0;
        drawBench();
        check(benchTools.querySelector('input[role=switch]').disabled && !benchTools.querySelector('input[role=switch]').checked && /自動調整なし/.test(benchTools.innerText),'nothing adjusted');
        bench.report.adjustedCells=adjustedCount;
        click(byId('benchPdfView'));
        click(byId('benchGridView'));
        const zones=()=>all('.zone',benchBody),zoneOf=words=>zones().find(zone=>bench.items.get(zone.dataset.item).state.source.includes(words));
        check(zones().length>10 && /申請書/.test(benchBody.querySelector('.sheet-tabs').innerText) && benchBody.querySelector('.grid-sheet text'),'sheet');
        // 結合していない見出しは、隣の空きマスまで含めた幅で囲む。右端と中央も、文字のそろえに合わせる。
        const spill=zoneOf('投資の目的'),spilled=bench.items.get(spill.dataset.item).state,columns=bench.sheets[0].colsPt;
        check(!spilled.cs && spilled.effectiveWidthPt>columns[spilled.c-1]*5 && Math.abs(Number(spill.getAttribute('width'))-spilled.effectiveWidthPt)<1,'spilled frame '+spill.getAttribute('width')+' '+spilled.effectiveWidthPt);
        const spillArea=spill.getBoundingClientRect();
        spill.scrollIntoView({block:'center'});
        const spillNow=spill.getBoundingClientRect();
        check(document.elementFromPoint(spillNow.left+spillArea.width*.6,spillNow.top+spillNow.height/2)===spill,'spilled click area');
        const lone={x:100,y:0,w:10,h:12};
        for(const [state,x,w] of [[{align:'right'},50,60],[{align:'center'},75,60],[{align:'left'},100,60],[{align:'left',wrap:true},100,10],[{align:'left',shrinkToFit:true},100,10]]){
            const framed=visualBox({effectiveWidthPt:60,...state},lone,500);
            check(framed.x===x && framed.w===w,'frame '+JSON.stringify([state,framed]));
        }
        const marks=benchTools.querySelector('input[role=switch]');
        const marked=benchBody.querySelector('.mark-adjusted');
        check(marked && getComputedStyle(marked).display!=='none','adjusted marks');
        marks.click();
        check(byId('sheetStage').matches('.no-marks') && getComputedStyle(benchBody.querySelector('.mark-adjusted')).display==='none','marks hidden');
        marks.click();
        const place=zoneOf('申請部署'),id=place.dataset.item;
        const sheetWidth=()=>benchBody.querySelector('.grid-sheet').getBoundingClientRect().width,before=sheetWidth();
        place.focus();
        press('Enter',place,{});
        const panel=()=>byId('cellPanel');
        check(shown(panel()) && document.activeElement===byId('cellText') && panel().querySelector('.quoted').innerText==='申請部署' && panel().getBoundingClientRect().width===384,'cell drawer '+panel()?.getBoundingClientRect().width);
        check(sheetWidth()===before,'zoom moved');
        for(const name of ['もっと短く訳す','別の訳を提案','自動設定に戻す','ExcelとPDFに反映'])check(shown(named(name,panel())),'drawer '+name);
        check(byId('benchApply').disabled && benchBody.querySelector('.zone.picked').dataset.item===id,'nothing to apply');
        press('Escape',byId('cellText'),{});
        check(!panel() && document.activeElement.dataset.item===id,'drawer closed');
        selectItem(id);
        write(byId('cellText'),'Applicant');
        const size=panel().querySelector('input[aria-label="文字サイズ"]'),next=Number(size.value)-1;
        click('文字サイズを下げる',panel());
        click('文字サイズを下げる',panel());
        check(Number(size.value)===next && !byId('benchApply').disabled,'stepper '+size.value);
        await wait(()=>benchBody.querySelector('.mark-pending') && all('.grid-sheet text',benchBody).some(node=>node.textContent==='Applicant'),'pending text');
        click(byId('benchBoth'));
        await answerInline(benchTools.parentElement,'このまま書き出す','cancel');
        check(!files.length,'unapplied export');
        await mirror(390,844,(doc,inside)=>{
            const sheet=inside('cellPanel');
            check(sheet.width===390 && Math.abs(sheet.bottom-844)<=1,'bottom sheet');
            inside('benchApply');
        });
        press('Enter',byId('cellText'));
        check(busy && byId('benchApply').disabled && named('キャンセル',benchNotice)!==null,'apply progress');
        await calm('apply');
        body=jobs.at(-1);
        check(body.kind==='xlsx-apply' && body.body.edits.length===1 && body.body.edits[0].itemId===id && body.body.edits[0].text==='Applicant' && body.body.edits[0].fontSizePt===next && !body.body.aiAction,'edit request '+JSON.stringify(body.body));
        check(bench.items.get(id).state.text==='Applicant' && !bench.edits.size && unload() && shown(panel()),'edit applied '+benchNotice.innerText);
        const custom=panel().querySelector('input[aria-label="訳し方の指示"]');
        write(custom,'略語を使わずに');
        press('Enter',custom,{});
        check(busy,'instruction sent');
        await calm('rewrite');
        body=jobs.at(-1).body;
        check(body.aiAction.itemId===id && body.aiAction.mode==='custom' && body.aiAction.instruction==='略語を使わずに' && bench.items.get(id).state.text!=='Applicant','rewritten '+benchNotice.innerText);
        click('直前の訳に戻す',panel());
        check(byId('cellText').value==='Applicant' && bench.edits.get(id).text==='Applicant','previous text');
        intercept=path=>path==='/api/jobs/xlsx-apply' && Response.json({code:'workbench_expired'},{status:404});
        click(byId('benchApply'));
        await calm('expired');
        intercept=null;
        check(/控えが消えました/.test(benchNotice.innerText) && bench.edits.size===1,'edit kept');
        drawBench();
        // 大幅に短縮した枠へは、警告の場所からも「短縮訳」のバッジからも移れる。
        const reportNow=bench.report,given=[...bench.items.values()].filter(({state})=>state.heavyShortened),heavy=[...bench.items].filter(([,{cell}])=>cell).slice(1,3);
        for(const {state} of given)delete state.heavyShortened;
        for(const [,{state}] of heavy)state.heavyShortened=true;
        bench.report={...reportNow,shortenedItems:2,warnings:['大幅な短縮（意味の省略がないか確認）: '+heavy.map(([,{state}])=>'申請書!'+state.addr).join('、'),'PDF を作れませんでした。翻訳した Excel ファイルは保存できます。']};
        bench.view='pdf';
        bench.selected=null;
        drawBench();
        const flag=byId('benchBadges').querySelector('.flags [data-flag]'),moreFlags=byId('benchBadges').querySelector('.flags .num');
        const address=i=>'申請書 '+heavy[i][1].state.addr;
        check(!benchNotice.textContent && shown(flag) && flag.dataset.flag===heavy[0][0] && flag.textContent.endsWith(address(0)),'first warning');
        check(moreFlags.innerText.trim()==='+2','remaining warnings');
        click(moreFlags);
        const places=all('.pop.notes:popover-open [data-open]');
        check(places.length===2 && places.every((node,i)=>shown(node) && node.dataset.open===heavy[i][0] && node.innerText.trim()===address(i)),'heavy places');
        click(places[1]);
        check(bench.view==='grid' && bench.selected===heavy[1][0] && shown(panel()) && /大幅に短縮した訳/.test(panel().innerText),'heavy place opened');
        closeCell();
        const reached=new Set();
        for(let i=0;i<jumpTargets(bench,'shortened').length;i++){await jumpFromBadge('shortened');reached.add(bench.selected);}
        check(heavy.every(([key])=>reached.has(key)),'heavy jump');
        await inspectEnglish();
        bench.view='pdf';
        drawBench();
        await wait(()=>all('.spread img',benchBody).every(image=>image.offsetWidth>100),'pages again');
        await inspectEnglish();
        for(const [,{state}] of heavy)delete state.heavyShortened;
        for(const {state} of given)state.heavyShortened=true;
        bench.report=reportNow;
        bench.view='grid';
        drawBench();
        click(byId('benchBack'));
        check(view==='chat' && shown(named('ワークベンチを開く',card())) && shown(named('日英PDFを両方書き出し (.zip)',card())),'card');
        click('ワークベンチを開く',card());
        check(view==='bench' && bench.view==='grid' && bench.edits.size===1,'reopened');
        return 'badges='+badges.replace(/\s+/g,'_')+' zones='+zones().length;
    }

    // 待っている間に仮想時間が先に尽きないよう、本物の通信を続けて進み方をそろえる。
    let active=true;
    async function holdForWorker(){
        while(active){
            for(let i=0;i<(scenario==='bench'?12:3);i++)await (await passThrough('/styles.css',{cache:'no-store'})).arrayBuffer();
            await sleep(20);
        }
    }
    const pending=holdForWorker();
    page.dataset.observed='FAIL startup incomplete';
    try{
        await wait(()=>!document.body.inert,'startup');
        const detail=await {shell,translate,lessons,files:attachments,settings:preferences,bench:workbench}[scenario]();
        check(!localStorage.length && !sessionStorage.length,'storage');
        check(!all('[style]').length,'style attributes '+all('[style]').map(node=>node.tagName+'#'+node.id).join());
        check(page.scrollWidth<=innerWidth,'page width');
        check(!probeViolations.length,'violations '+probeViolations.join(' / '));
        page.dataset.observed='PASS '+innerWidth+' '+scenario+' csp=0 '+detail.replace(/"/g,'');
    }catch(error){page.dataset.observed=('FAIL '+scenario+' '+error.message+' '+probeViolations.join(' / ')).replace(/"/g,"'");}
    finally{active=false;leaving=true;await pending;}
});
