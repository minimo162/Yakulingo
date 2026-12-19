window.addEventListener('load',async()=>{
    const page=document.documentElement;
    function check(value,message){if(!value)throw new Error(message);}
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
        for(const [name,weight] of Object.entries({Regular:400,Medium:500,SemiBold:600,Bold:700})){
            const type=weight===700?'ttf':'woff2';
            const response=await fetch('/fonts/Figtree-'+name+'.'+type);
            check(response.ok && response.headers.get('Content-Type')==='font/'+type,'MIME '+name);
            const faces=await document.fonts.load(weight+' 15px Figtree','Sales');
            check(faces.length===1 && faces[0].status==='loaded' && faces[0].weight===String(weight),'font '+name);
        }
        if(innerWidth<768){
            check(theme.value==='dark' && preset.value==='iris' && !motion.checked,'settings restored');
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
        frame.remove();
        const height=page.scrollHeight;
        check(height<=innerHeight,'scroll '+height+'/'+innerHeight);
        check(byId('side').tabIndex===-1,'aside');
        check(document.querySelector('h1').getBoundingClientRect().left-toggle.getBoundingClientRect().right>=10,'header gap');
        await byId('translate').onclick();
        const status=byId('status');
        check(status.dataset.kind==='warn' && status.previousElementSibling.contains(byId('translate')),'empty warning');
        showFailure(new Error('model_limit'));
        check(status.dataset.kind==='warn','limit');
        showFailure(new Error('failed'));
        check(status.dataset.kind==='bad','failure');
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
            preset.value=choice;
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
        press('n');
        check(!input.value && !result.value,'reset');
        await pendingSettings;
        const saved=await api('settings');
        check(saved.theme==='dark' && saved.preset==='iris' && saved.motion==='off' && saved.sidebar==='wide','settings saved');
        check(!JSON.stringify(saved).includes('合成テスト'),'stored input');
        for(const enabled of [true,false]){
            input.value='Sales';
            byId('back').checked=enabled;
            await byId('translate').onclick();
            check(result.value==='Sales' && byId('backText').textContent===(enabled?'Sales':''),'passthrough response');
            check(byId('review').hidden===!enabled,'review immediately');
            press('2');
            check(!sections[1].hidden && byId('review').hidden,'review hidden in files');
            press('1');
            check(!sections[0].hidden && byId('review').hidden===!enabled,'review after return');
        }
        const messages=new Set();
        for(const code of ['update_network','update_downgrade','update_invalid_manifest','update_url_rejected','update_busy','UPDATE_BLOCKED_JOB','update_package_mismatch','update_version_changed','update_collision','confirmation_required','update_failed']){
            showUpdateFailure(new Error(code));
            check(/。.+。$/.test(update.textContent) && !messages.has(update.textContent),'update message '+code);
            messages.add(update.textContent);
        }
        page.dataset.observed='PASS '+innerWidth+' viewport='+layout+' height='+height+' fonts=woff2/ttf lines='+lines.join(' ')+' bottom='+bottom+' drawer='+observations.join(',')+' review=on/off+return errors='+messages.size+' ratios='+samples.join(' ');
    }catch(error){page.dataset.observed='FAIL '+error.message;}
});
