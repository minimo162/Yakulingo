// 起動の読み込みの間に仮想時間が先走らないよう、読まれた時点から通信を続ける。
const ocrBoot={active:true};
ocrBoot.done=(async()=>{
    while(ocrBoot.active){
        for(let i=0;i<5;i++)await (await fetch('/styles.css',{cache:'no-store'})).arrayBuffer();
        await new Promise(resolve=>setTimeout(resolve,10));
    }
})();
window.addEventListener('load',async()=>{
    const page=document.documentElement,panel=byId('ocrPanel'),status=byId('status');
    const violations=[];
    document.addEventListener('securitypolicyviolation',event=>violations.push(event.effectiveDirective));
    new ReportingObserver(list=>{for(const item of list)violations.push(item.body.effectiveDirective);},{types:['csp-violation'],buffered:true}).observe();
    window.addEventListener('unhandledrejection',event=>violations.push('rejection '+event.reason?.message));
    const check=(ok,name)=>{if(!ok)throw Error(name);};
    const shown=node=>Boolean(node?.checkVisibility());
    const all=(selector,scope=document)=>[...scope.querySelectorAll(selector)];
    const send=window.fetch.bind(window);
    const wait=async(test,name)=>{
        const start=performance.now();
        while(!test()){
            check(performance.now()-start<10000,name+' '+(busy?'busy':status.innerText));
            // 仮想時間だけが先に進むと、本物の処理が追いつかない。通信を挟んで進み方をそろえる。
            for(let i=0;busy && i<3;i++)await (await send('/styles.css',{cache:'no-store'})).arrayBuffer();
            await new Promise(resolve=>setTimeout(resolve,10));
        }
    };
    const named=(name,scope)=>all('button',scope).find(node=>shown(node) && node.innerText.trim()===name);
    function click(name,scope){
        const node=named(name,scope);
        check(node && !node.disabled,'button '+name);
        node.click();
        return node;
    }
    const press=key=>document.dispatchEvent(new KeyboardEvent('keydown',{ctrlKey:true,key,bubbles:true,cancelable:true}));
    const card=()=>chat.turns.at(-1)?.card;
    const image=byId('ocrImage');

    /* 画面から出ていく依頼と、画像の後始末を見張る */
    const jobs=[],cancels=[],downloads=[],links=new Map(),revoked=new Set();
    let failure,overlay,painted,captures=0,lastImage,copied;
    const create=URL.createObjectURL.bind(URL),revoke=URL.revokeObjectURL.bind(URL);
    URL.createObjectURL=blob=>{const url=create(blob);links.set(url,blob);return url;};
    URL.revokeObjectURL=url=>{revoked.add(url);revoke(url);};
    HTMLAnchorElement.prototype.click=function(){downloads.push({name:this.download,blob:links.get(this.href)});};
    Object.defineProperty(navigator,'clipboard',{value:{writeText:async text=>{copied=text;}}});
    window.fetch=async(path,options)=>{
        if(path==='/api/ocr/capture'){
            captures++;
            if(['capture_failed','selection_too_small','cancelled'].includes(failure))return Response.json({code:failure});
            const response=await send(path,options);
            const taken=await response.json();
            if(painted)taken.image=painted;
            lastImage=taken.image;
            return Response.json(taken);
        }
        if(path==='/api/jobs/ocr'){
            jobs.push(JSON.parse(options.body));
            if(failure)return Response.json({id:'a'.repeat(32)});
        }
        if(path==='/api/jobs/'+'a'.repeat(32) && failure)return Response.json({status:failure,code:failure});
        if(/^\/api\/jobs\/[a-f0-9]{32}\/cancel$/.test(path))cancels.push(path);
        const response=await send(path,options);
        if(!overlay || !/^\/api\/jobs\/[a-f0-9]{32}$/.test(path))return response;
        // 位置の読み取りは Windows の文字認識しだいなので、重ね表示は決まった位置で確かめる。
        const data=await response.json();
        if(data.translation)data.overlays=overlay;
        return Response.json(data);
    };
    const released=url=>check(revoked.has(url) && image.getAttribute('src')!==url,'image retained');
    async function shoot(how){
        const before=captures;
        how();
        await wait(()=>captures===before+1 && !busy && shown(panel) && image.naturalWidth===720,'preview');
        check(image.naturalHeight===64 && image.src.startsWith('blob:'),'preview bytes');
        check(document.activeElement===byId('ocrSend'),'preview focus');
        return image.src;
    }

    /* 390px 幅は、今の画面を枠に写して測る */
    async function narrow(state){
        const frame=document.createElement('iframe'),copy=page.cloneNode(true);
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
            const doc=frame.contentDocument;
            const sheet=new frame.contentWindow.CSSStyleSheet();
            sheet.replaceSync([...looks.cssRules].map(rule=>rule.cssText).join('\n'));
            doc.adoptedStyleSheets=[sheet];
            await doc.fonts.ready;
            for(const motion of doc.getAnimations())if(motion.effect.getTiming().iterations!==Infinity)motion.finish();
            check(frame.contentWindow.innerWidth===390 && doc.documentElement.scrollWidth<=390 && doc.documentElement.scrollHeight<=720,'390 '+state);
            const inside=node=>{
                const box=node.getBoundingClientRect();
                check(box.width>0 && box.left>=0 && box.right<=390 && box.top>=0 && box.bottom<=720,'390 '+state+' '+(node.id||node.className));
            };
            if(state==='preview')for(const id of ['ocrSend','ocrReselect','ocrCancel','ocrImage','ocrConsent'])inside(doc.getElementById(id));
            else{
                const lens=doc.querySelector('.lens'),stream_=doc.getElementById('stream');
                check(lens.scrollWidth<=lens.clientWidth && stream_.scrollWidth<=stream_.clientWidth,'390 lens');
                for(const node of all('.card-ops button,.seg button',lens.parentElement)){
                    if(!node.checkVisibility())continue;
                    const box=node.getBoundingClientRect();
                    check(box.left>=0 && box.right<=390,'390 '+node.textContent);
                }
                if(state==='text'){
                    const text=all('.both p',doc)[1];
                    text.textContent='長文の売上見通しと集計結果を照合してください。'.repeat(100);
                    check(text.scrollWidth<=text.clientWidth && doc.documentElement.scrollWidth<=390,'390 long text');
                }
            }
        }finally{frame.remove();}
    }
    const canvas=document.createElement('canvas').getContext('2d',{willReadFrequently:true});
    function light(...layers){
        // 半透明の背景は、下の色に重ねてから測る。
        for(const color of layers){canvas.fillStyle=color;canvas.fillRect(0,0,1,1);}
        const rgb=Array.from(canvas.getImageData(0,0,1,1).data,v=>v/255).map(v=>v<=.04045?v/12.92:((v+.055)/1.055)**2.4);
        return .2126*rgb[0]+.7152*rgb[1]+.0722*rgb[2];
    }
    function ratio(a,under){
        const x=light(a),y=light(...under);
        return (Math.max(x,y)+.05)/(Math.min(x,y)+.05);
    }
    function design(scope){
        const saved={...prefs};
        prefs.motion='off';
        for(const choice of ['space','washi','grove','ocean','ember','iris'])for(const mode of ['light','dark']){
            prefs.preset=choice;
            prefs.theme=mode;
            syncTheme();
            check(page.dataset.preset===choice && page.dataset.theme===mode,'theme switch');
            for(const motion of document.getAnimations())if(motion.effect.getTiming().iterations!==Infinity)motion.finish();
            for(const node of all('button,p,h3',scope)){
                if(!shown(node) || node.disabled)continue;
                const under=[];
                for(let back=node;back;back=back.parentElement)under.unshift(getComputedStyle(back).backgroundColor);
                const value=ratio(getComputedStyle(node).color,under);
                check(value>=4.5,'contrast '+choice+' '+mode+' '+(node.id||node.textContent.slice(0,12))+' '+value.toFixed(2));
            }
            check(page.scrollWidth<=innerWidth && scope.scrollWidth<=scope.clientWidth,'horizontal overflow');
        }
        prefs=saved;
        syncTheme();
    }
    /* 背景の補完。色の変わる面の上で、枠の中が元の背景に近く、外は変わらず、文字が読めることを見る */
    async function inspectGround(){
        const W=720,H=64,box={x:60,y:16,w:500,h:30};
        const grounds={
            across:(x,y)=>[30+x/W*180,80+x/W*90,200-x/W*60],
            slant:(x,y)=>[20+x/W*90+y/H*50,30+x/W*60+y/H*40,60+x/W*70+y/H*30],
            down:(x,y)=>[250-y/H*90,240-y/H*70,220-y/H*30]
        };
        for(const [name,color] of Object.entries(grounds)){
            const sheet=document.createElement('canvas'),pen=sheet.getContext('2d',{willReadFrequently:true}),data=new ImageData(W,H),dark=name!=='down';
            sheet.width=W;
            sheet.height=H;
            for(let y=0;y<H;y++)for(let x=0;x<W;x++)data.data.set([...color(x,y).map(Math.round),255],(y*W+x)*4);
            pen.putImageData(data,0,0);
            pen.fillStyle=dark?'#fff':'#111';
            pen.font='22px sans-serif';
            pen.fillText('売上の見通しは前年を上回りました 12.5%',box.x+2,box.y+23);
            painted=sheet.toDataURL('image/png').split(',')[1];
            overlay=[{...box,source:'売上',translation:'Up'}];
            const count=jobs.length;
            byId('snapshot').click();
            await wait(()=>jobs.length===count+1 && !busy,'ground '+name);
            const out=card().querySelector('.stage canvas');
            check(out && out.width===W*2 && out.height===H*2,'ground canvas '+card().innerText);
            const plain=document.createElement('canvas'),brush=plain.getContext('2d',{willReadFrequently:true});
            plain.width=W*2;
            plain.height=H*2;
            brush.drawImage(sheet,0,0,W*2,H*2);
            const now=out.getContext('2d').getImageData(0,0,W*2,H*2).data,was=brush.getImageData(0,0,W*2,H*2).data;
            const under=light('rgb('+color(box.x+15,box.y+15).map(Math.round).join()+')');
            let worst=0,outside=0,far=0,ink=null;
            for(let y=0;y<H*2;y++)for(let x=0;x<W*2;x++){
                const at=(y*W*2+x)*4,away=x<box.x*2-6 || x>=(box.x+box.w)*2+6 || y<box.y*2-6 || y>=(box.y+box.h)*2+6;
                const want=away?[was[at],was[at+1],was[at+2]]:color(x/2,y/2),gap=Math.max(...[0,1,2].map(i=>Math.abs(now[at+i]-want[i])));
                if(away)outside=Math.max(outside,gap);
                // 短い訳文「Up」が載る左端を除き、消した跡が背景になじんでいる。
                else if(x>=box.x*2+120)worst=Math.max(worst,gap);
                else if(x>=box.x*2 && gap>far){far=gap;ink=[now[at],now[at+1],now[at+2]];}
            }
            check(outside<=3 && worst<=14,'ground '+name+' '+worst.toFixed(1)+' '+outside);
            const value=light('rgb('+ink.join()+')'),best=(Math.max(value,under)+.05)/(Math.min(value,under)+.05);
            check(best>=4.5,'ground ink '+name+' '+best.toFixed(2));
        }
        painted=overlay=undefined;
    }
    /* 表示言語。画像の文字とその訳を除き、日本語が残っていないこと */
    async function inspectEnglish(label){
        setPref('uiLang','en');
        const skip='.both p,.peek,.past,.bubble,textarea,#sessionName,#quoteText,.phrases,[translate=no],script,#onboarding,#settings,.grid-sheet,.quiz,#headline';
        const found=all('body *').filter(node=>!node.closest(skip) && node.checkVisibility()).flatMap(node=>[...node.childNodes].filter(item=>item.nodeType===3).map(item=>item.data)
            .concat(['aria-label','title','alt'].map(key=>node.getAttribute(key)||''))).filter(text=>/[ぁ-んァ-ヶ一-龯]/.test(text));
        check(!found.length,'Japanese left '+label+' '+found.slice(0,5).join(' | '));
        setPref('uiLang','ja');
        await pendingSettings;
    }
    const pick=(anchor,label)=>{
        byId(anchor).click();
        const item=all('.pop:popover-open .item').find(row=>row.querySelector('span>span').textContent===label);
        check(item,'menu '+label);
        item.click();
    };
    const lens=value=>all('.seg button',card()).find(node=>node.dataset.value===value);
    const pressed=value=>all('.seg button',card()).every(node=>node.getAttribute('aria-pressed')===String(node.dataset.value===value));

    async function result(){
        const boot=document.activeElement;
        check(boot===source && !shown(panel),'first screen');
        let url=await shoot(()=>press('4'));
        check(!jobs.length && /業務版 M365 Copilot/.test(panel.innerText) && /画像/.test(panel.innerText) && /送信/.test(panel.innerText) && /数値/.test(panel.innerText),'consent');
        check(named('送信して翻訳',panel) && named('範囲を選び直す',panel) && named('キャンセル',panel),'confirmation actions');
        design(panel);
        await inspectEnglish('confirm');
        await narrow('preview');
        click('キャンセル',panel);
        released(url);
        check(!jobs.length && !shown(panel) && document.activeElement===source,'cancel before sending');

        // 選び直しをやめても、前の画像は残る。選び直せたら、前の画像は手放す。
        url=await shoot(()=>byId('snapshot').click());
        for(failure of ['cancelled','capture_failed','selection_too_small']){
            const before=captures;
            click('範囲を選び直す',panel);
            await wait(()=>captures===before+1 && !busy,'reselect '+failure);
            check(shown(panel) && image.src===url && !revoked.has(url) && shown(status) && ['warn','bad'].includes(status.dataset.kind),'lost image '+failure);
        }
        failure=undefined;
        const next=await shoot(()=>click('範囲を選び直す',panel));
        check(next!==url,'reselected');
        released(url);
        url=next;
        newChat();
        released(url);
        check(!shown(panel) && !jobs.length,'new chat');

        // 位置が返ったかどうかは環境しだい。どちらでも読める結果になる。
        pick('dstLang','英語');
        pick('srcLang','日本語');
        setPref('unitMode','bn');
        await pendingSettings;
        locals.plainStyle='brief';
        url=await shoot(()=>press('4'));
        click('送信して翻訳',panel);
        await wait(()=>jobs.length===1 && !busy,'result');
        check(jobs[0].image===lastImage && jobs[0].direction==='ja_to_en' && jobs[0].style==='brief' && jobs[0].unitMode==='bn','job payload '+[jobs[0].direction,jobs[0].style,jobs[0].unitMode]);
        check(!shown(panel) && !card().classList.contains('failed') && !revoked.has(url),'result card '+card().innerText.slice(0,60));
        const native=Boolean(lens('overlay')),warning=card().querySelector('.ocr-warning');
        check(shown(warning) && /数値/.test(warning.innerText) && /照合/.test(warning.innerText),'warning');
        check(pressed(native?'overlay':'text') && Boolean(named('重ね画像を保存',card()))===native,'first view');
        lens('text').click();
        const both=all('.both p',card());
        check(pressed('text') && both[0].innerText.includes('OCRINPUT') && both[1].innerText.includes('OCROUTPUT') && !both[1].innerText.includes('OCRINPUT'),'text view');
        lens('image').click();
        check(pressed('image') && card().querySelector('.stage img').src===url && !card().querySelector('.both'),'image view');

        // 重ね表示。画像の大きさ・描いた場所・保存される絵を確かめる。
        overlay=[{x:12,y:14,w:420,h:30,source:'売上 Sales -12.5% 目標に達しなかった OCRINPUT',translation:'Sales 13% met the target OCROUTPUT'}];
        url=await shoot(()=>press('4'));
        click('送信して翻訳',panel);
        await wait(()=>jobs.length===2 && !busy,'overlay result');
        const drawn=card().querySelector('.stage canvas');
        check(pressed('overlay') && shown(drawn) && drawn.width===1440 && drawn.height===128 && drawn.getAttribute('aria-label'),'overlay canvas');
        const plain=document.createElement('canvas'),brush=plain.getContext('2d');
        plain.width=1440;
        plain.height=128;
        lens('image').click();
        const original=card().querySelector('.stage img');
        await original.decode();
        brush.drawImage(original,0,0,1440,128);
        const before=brush.getImageData(0,0,1440,128).data,after=drawn.getContext('2d').getImageData(0,0,1440,128).data;
        let inside=0,left=0;
        for(let i=0;i<before.length;i+=4){
            if(Math.abs(before[i]-after[i])+Math.abs(before[i+1]-after[i+1])+Math.abs(before[i+2]-after[i+2])<=60)continue;
            if(i/4%1440<20)left++;
            else inside++;
        }
        check(inside>200 && !left,'overlay pixels '+inside+' '+left);
        lens('overlay').click();
        design(card());
        await inspectEnglish('card');
        await narrow('overlay');
        click('重ね画像を保存',card());
        await wait(()=>downloads.length===1,'saved image');
        check(/^画面の訳_\d{8}_\d{6}\.png$/.test(downloads[0].name) && downloads[0].blob.type==='image/png','saved name '+downloads[0].name);
        // 寸法は PNG の先頭から読む。別スレッドの復号を待つと、仮想時間だけが先に尽きる。
        const saved=new DataView(await downloads[0].blob.arrayBuffer());
        check(saved.getUint32(0)===0x89504E47 && saved.getUint32(16)===1440 && saved.getUint32(20)===128,'saved size');
        for(const value of ['image','text','overlay']){
            const node=lens(value);
            node.focus();
            check(document.activeElement===node && node.tabIndex>=0,'keyboard');
        }
        lens('text').click();
        design(card());
        await narrow('text');
        check(named('コピー',card())?.title==='訳文をコピー','copy title');
        click('コピー',card());
        await wait(()=>copied==='Sales 13% met the target OCROUTPUT','clipboard');
        check(shown(card().querySelector('.ocr-warning')),'warning after copy');
        click('調整',card());
        check(shown(byId('quote')) && document.activeElement===source,'refine');
        byId('quoteCancel').click();

        // 結果の画像は会話と一緒に消える。
        const kept=chat;
        newChat();
        check(chat!==kept && !revoked.has(url) && !source.value,'history keeps the image');
        const removing=removeChat(kept);
        await answerDialog('accept');
        await removing;
        released(url);
        url=await shoot(()=>press('4'));
        window.dispatchEvent(new Event('pagehide'));
        released(url);
        check(jobs.length===2,'unexpected resubmit');
    }
    async function quietly(){
        // 確認を省く設定。設定画面から切り替える。
        openSettings('shot');
        const confirm=byId('ocrConfirm');
        check(shown(confirm),'confirmation setting');
        check(confirm.checked,'default confirmation');
        confirm.click();
        await pendingSettings;
        settings.close();
        check(prefs.ocrConfirm==='off' && (await api('settings')).ocrConfirm==='off','confirmation off');
    }
    async function cancel(){
        await quietly();
        press('4');
        await wait(()=>jobs.length===1 && shown(byId('cancel')) && !byId('cancel').disabled,'immediate submit');
        check(!shown(panel),'confirmation still shown');
        const url=chat.turns.at(-1).node.querySelector('.bubble img').src;
        byId('cancel').click();
        await wait(()=>cancels.length===1 && !busy,'job cancel');
        check(card().classList.contains('failed') && named('もう一度',card()) && !revoked.has(url),'cancelled card');
        const removing=removeChat(chat);
        await answerDialog('accept');
        await removing;
        released(url);
    }
    async function errors(){
        await quietly();
        const messages=new Set();
        for(failure of ['selection_too_small','cancelled','capture_failed','model_limit','signin_required','truncated','invalid_ocr_output','timeout']){
            const before=captures,early=['selection_too_small','cancelled','capture_failed'].includes(failure);
            byId('snapshot').click();
            await wait(()=>captures>before && !busy,'error '+failure);
            const place=early?status:card().querySelector('[role=alert]');
            check(shown(place) && /[ぁ-ん一-龯].*。.+。/s.test(place.innerText),'recovery '+failure+' '+place?.innerText);
            if(!early)check(card().classList.contains('failed') && named('もう一度',card()),'retry '+failure);
            messages.add(place.innerText);
            await inspectEnglish('error '+failure);
        }
        check(messages.size===8,'indistinct failures '+messages.size);
        // 「もう一度」は同じ画像で送り直す。
        const count=jobs.length,sent=jobs.at(-1).image;
        failure=undefined;
        click('もう一度',card());
        await wait(()=>jobs.length===count+1 && !busy,'retry');
        check(jobs.at(-1).image===sent && !card().classList.contains('failed') && card().querySelector('.lens'),'retried');
        await inspectGround();
    }
    try{
        await wait(()=>!document.body.inert,'startup');
        ocrBoot.active=false;
        await ocrBoot.done;
        if(byId('onboarding').open){
            byId('dismissIntro').click();
            await pendingSettings;
        }
        await ({result,cancel,errors})[ocrScenario]();
        check(!localStorage.length && !sessionStorage.length,'browser storage');
        check(!all('[style]').length,'style attributes');
        check(!violations.length,'CSP '+violations.join(','));
        page.dataset.ocrObserved='PASS '+ocrScenario;
    }catch(error){page.dataset.ocrObserved='FAIL '+error.message.replaceAll('"',"'");}
    // 残りの仮想時間を、描画も通信もなしで終わらせる。
    leaving=true;
    document.body.hidden=true;
});
