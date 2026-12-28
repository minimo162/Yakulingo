import {backdrop,clearRun,fitText,rgb} from './pdf-ui.js';

const panel=byId('ocrPanel'),image=byId('ocrImage'),sendShot=byId('ocrSend'),reselect=byId('ocrReselect'),cancelShot=byId('ocrCancel');
let waiting=null;
handlers.capture=capture;
handlers.image={send:sendFile};
for(const [code,message] of [
    ['selection_too_small','選択範囲が小さすぎます。縦横とも8ピクセル以上の範囲を選んでください。'],
    ['capture_failed','画面を取得できませんでした。対象の画面を表示して範囲を選び直してください。'],
    ['capture_timeout','範囲選択の時間が切れました。もう一度範囲を選んでください。'],
    ['invalid_image','画像を読み取れませんでした。別の画像を選んでください。']
])failureGuide.set(code,message);
function showCaptureFailure(error){
    if(error.message==='cancelled')report('範囲の選択をやめました。もう一度選ぶには「スナップショット」を押してください。','warn');
    else if(error.message==='selection_too_small')report(failureGuide.get(error.message),'warn');
    else showFailure(error);
}

/* ---- 範囲の選択と、送信前の確認 */
function makeShot(data,name=''){
    return {image:data.image,width:data.width,height:data.height,boxes:data.boxes||[],name,url:URL.createObjectURL(new Blob([bytesOf(data.image)],{type:'image/png'}))};
}
function putAway(){
    const shot=waiting;
    waiting=null;
    panel.hidden=true;
    image.removeAttribute('src');
    return shot;
}
function discard(){
    const shot=putAway();
    if(shot)URL.revokeObjectURL(shot.url);
}
window.addEventListener('newchat',discard);
window.addEventListener('pagehide',discard);
function receive(data){
    if(view!=='chat')showView('chat');
    drawer(false);
    discard();
    const shot=makeShot(data);
    if(prefs.ocrConfirm==='off')return translate(shot);
    waiting=shot;
    image.src=shot.url;
    panel.hidden=false;
    sendShot.focus();
}
async function capture(){
    if(busy || modalOpen())return;
    report('');
    startWork('画面上で範囲を選んでください');
    byId('cancel').hidden=true;
    let data;
    try{data=await api('ocr/capture',{});}
    catch(error){if(!leaving)showCaptureFailure(error);}
    finally{endWork();}
    if(leaving)return;
    if(data)return receive(data);
    if(waiting)sendShot.focus();
    else byId('source').focus();
}
reselect.onclick=capture;
sendShot.onclick=()=>{if(waiting && !busy)translate(putAway());};
cancelShot.onclick=()=>{discard();report('');byId('source').focus();};
window.addEventListener('busychange',()=>{sendShot.disabled=reselect.disabled=busy;byId('snapshot').disabled=busy;});

async function sendFile(item){
    setAttachment(null);
    try{
        const picture=await createImageBitmap(item.file),surface=document.createElement('canvas');
        // 送る画像は長い辺を 4000 ピクセルまでに抑える。
        const scale=Math.min(1,4000/Math.max(picture.width,picture.height));
        surface.width=Math.max(1,Math.round(picture.width*scale));
        surface.height=Math.max(1,Math.round(picture.height*scale));
        surface.getContext('2d').drawImage(picture,0,0,surface.width,surface.height);
        const data=surface.toDataURL('image/png');
        return translate(makeShot({image:data.slice(data.indexOf(',')+1),width:surface.width,height:surface.height},item.name));
    }catch{reportFile(failureGuide.get('invalid_image'));}
}

/* ---- 翻訳と結果 */
function translate(shot){
    let direction=requestedDirection();
    if(direction==='auto')direction=guessDirection(shot.boxes.map(box=>box.text||'').join(' '));
    const body={direction,style:locals.plainStyle,unitMode:prefs.unitMode,image:shot.image};
    if(chat.mode!=='translate')setMode('translate');
    const title=shot.name||t('画面範囲の翻訳');
    const turn=addTurn(title,h('img',{src:shot.url,alt:shot.name||t('選択した画面範囲')}));
    turn.release=()=>URL.revokeObjectURL(shot.url);
    return perform(turn,'画像の文字を読み取っています',async tick=>{
        const data=await runJob('ocr',body,answer=>tick(answer.step?{label:t('画像の文字を読み取って翻訳しています')}:answer));
        const picture=new Image();
        picture.src=shot.url;
        await picture.decode();
        if(!shot.name && turn.chat.title===title)turn.chat.title=clip(data.translation,40)||turn.chat.title;
        return lensCard(turn,data,picture,body);
    });
}
// 文字を消したあとの背景。四辺をひと回り見て区間ごとの色を取り、内側を補う。罫線や網掛けの作り直しはしない。
const apart=(a,b)=>Math.abs(a[0]-b[0])+Math.abs(a[1]-b[1])+Math.abs(a[2]-b[2]);
const middle=list=>list.sort((a,b)=>a-b)[list.length>>1];
const middleColor=colors=>[0,1,2].map(at=>middle(colors.map(color=>color[at])));
function edgeColors({data,width,height},from,length,step,look){
    // 区間の中央値から離れた画素は、文字の線か罫線とみなして平均に入れない。
    const count=Math.max(1,Math.min(48,Math.round(length/step))),colors=[];
    for(let i=0;i<count;i++){
        const seen=[],begin=from+length*i/count,end=from+length*(i+1)/count,gap=Math.max(1,(end-begin)/16);
        for(let along=begin;along<end;along+=gap)for(let deep=-2;deep<4;deep++){
            const [x,y]=look(Math.round(along),deep),at=(Math.max(0,Math.min(height-1,y))*width+Math.max(0,Math.min(width-1,x)))*4;
            seen.push([data[at],data[at+1],data[at+2]]);
        }
        const base=middleColor(seen),near=seen.filter(color=>apart(color,base)<45);
        colors.push([0,1,2].map(at=>near.reduce((sum,color)=>sum+color[at],0)/near.length));
    }
    // 前後の区間からひとつだけ外れた色も、文字に当たったとみなす。
    return colors.map((color,i)=>{
        const around=middleColor(colors.slice(Math.max(0,Math.min(i-2,count-5)),Math.max(5,i+3)));
        return apart(color,around)>70?around:color;
    });
}
function along(colors,at){
    if(colors.length===1)return colors[0];
    const spot=at*colors.length-.5,i=Math.max(0,Math.min(colors.length-2,Math.floor(spot))),part=spot-i;
    return [0,1,2].map(c=>colors[i][c]+(colors[i+1][c]-colors[i][c])*part);
}
function groundOf(pixels,box){
    const back=backdrop(pixels,box),x=Math.floor(box.x-2),y=Math.floor(box.y-2),w=Math.ceil(box.w+4),h=Math.ceil(box.h+4);
    const step=Math.max(8,Math.min(w,h)*.6);
    const top=edgeColors(pixels,x,w,step,(at,deep)=>[at,y+deep]),bottom=edgeColors(pixels,x,w,step,(at,deep)=>[at,y+h-1-deep]);
    const left=edgeColors(pixels,y,h,step,(at,deep)=>[x+deep,at]),right=edgeColors(pixels,y,h,step,(at,deep)=>[x+w-1-deep,at]);
    const flat=[top,bottom,left,right].every(side=>side.every(color=>apart(color,back)<24));
    const pair=(a,b)=>[0,1,2].map(c=>(a[c]+b[c])/2);
    const corners=[pair(along(top,0),along(left,0)),pair(along(top,1),along(right,0)),pair(along(bottom,0),along(left,1)),pair(along(bottom,1),along(right,1))];
    const rows=flat?[]:Array.from({length:h},(_,i)=>[along(left,(i+.5)/h),along(right,(i+.5)/h)]);
    const columns=flat?[]:Array.from({length:w},(_,i)=>[along(top,(i+.5)/w),along(bottom,(i+.5)/w)]);
    // 上下と左右の補間を足し、重なった四隅の分を引く。どちら向きのグラデーションもそのまま再現できる。
    const color=(px,py)=>{
        if(flat)return back;
        const i=Math.max(0,Math.min(w-1,px-x)),j=Math.max(0,Math.min(h-1,py-y)),u=(i+.5)/w,v=(j+.5)/h;
        return [0,1,2].map(c=>Math.max(0,Math.min(255,columns[i][0][c]*(1-v)+columns[i][1][c]*v+rows[j][0][c]*(1-u)+rows[j][1][c]*u
            -(corners[0][c]*(1-u)+corners[1][c]*u)*(1-v)-(corners[2][c]*(1-u)+corners[3][c]*u)*v)));
    };
    return {x,y,w,h,back,flat,color,right:flat?back:along(right,.5),below:flat?back:along(bottom,.5)};
}
function layGround(target,{x,y,w,h,color}){
    const {data,width,height}=target;
    for(let j=Math.max(0,-y);j<h && y+j<height;j++)for(let i=Math.max(0,-x);i<w && x+i<width;i++){
        // 外側の 2 ピクセルは元の画像と混ぜ、境目を目立たせない。
        const part=Math.min(1,(Math.min(i,j,w-1-i,h-1-j)+1)/3),at=((y+j)*width+x+i)*4,fill=color(x+i,y+j);
        for(let c=0;c<3;c++)data[at+c]=Math.round(data[at+c]+(fill[c]-data[at+c])*part);
    }
}
const light=color=>{
    const [r,g,b]=color.map(value=>value/255<=.04045?value/255/12.92:((value/255+.055)/1.055)**2.4);
    return .2126*r+.7152*g+.0722*b;
};
// 元の文字の色。枠の中で背景から最も離れた色を使う。
function inkOf({data,width,height},box,ground){
    const step=Math.max(1,Math.floor(Math.sqrt(box.w*box.h/9000)));
    let best=90,ink=null;
    for(let y=Math.max(0,Math.floor(box.y));y<Math.min(height,box.y+box.h);y+=step)for(let x=Math.max(0,Math.floor(box.x));x<Math.min(width,box.x+box.w);x+=step){
        const at=(y*width+x)*4,color=[data[at],data[at+1],data[at+2]],distance=apart(color,ground.color(x,y));
        if(distance>best){best=distance;ink=color;}
    }
    return ink;
}
// 訳文の行が載る範囲の明るさに対して読める色。元の色で足りなければ黒か白にし、それでも足りない濃淡の上では縁を付ける。
function readableInk(own,ground,x,y,w,h){
    const lights=[];
    for(let i=0;i<=12;i++)for(let j=0;j<=2;j++)lights.push(light(ground.color(Math.round(x+w*i/12),Math.round(y+h*j/2))));
    const contrast=color=>Math.min(...[Math.min(...lights),Math.max(...lights)].map(value=>(Math.max(value,light(color))+.05)/(Math.min(value,light(color))+.05)));
    if(own && contrast(own)>=4.5)return {ink:own};
    const black=[20,20,20],white=[255,255,255],ink=contrast(black)>=contrast(white)?black:white;
    return {ink,edge:contrast(ink)<4.5 && (ink===black?white:black)};
}
function drawOverlays(surface,picture,overlays,japanese){
    // 小さな画像でも訳文がくっきり出るよう、拡大した面に描く。
    const scale=picture.naturalWidth<1400?2:1,context=surface.getContext('2d',{willReadFrequently:true});
    surface.width=picture.naturalWidth*scale;
    surface.height=picture.naturalHeight*scale;
    context.drawImage(picture,0,0,surface.width,surface.height);
    const pixels=context.getImageData(0,0,surface.width,surface.height),cleared=context.getImageData(0,0,surface.width,surface.height);
    const family=japanese?'"Yu Gothic UI","Meiryo UI",sans-serif':'"Segoe UI","Yu Gothic UI",sans-serif';
    const plans=overlays.filter(item=>item.translation?.trim() && item.w>0 && item.h>0).map(item=>{
        const box={x:item.x*scale,y:item.y*scale,w:item.w*scale,h:item.h*scale},ground=groundOf(pixels,box);
        return {box,ground,own:inkOf(pixels,box,ground),text:item.translation,rows:Math.max(1,(item.source||'').split('\n').length)};
    });
    for(const {ground} of plans)layGround(cleared,ground);
    context.putImageData(cleared,0,0);
    for(const {box,ground,own,text,rows} of plans){
        const right=clearRun(pixels,ground.right,box.x+box.w+3,surface.width-4,box.y+box.h*.2,box.y+box.h*.8,false);
        const below=clearRun(pixels,ground.below,box.y+box.h+3,surface.height-2,box.x,box.x+box.w,true);
        const width=Math.max(box.w,right-box.x-6*scale),height=Math.max(box.h,Math.min(below-box.y-2,box.h*2.2));
        const {lines,size}=fitText(text,Math.min(box.h/rows*.82,44*scale),8*scale,{family},width,height,1.2);
        context.font=size+'px '+family;
        context.textBaseline='alphabetic';
        const lift=lines.length===1?Math.max(0,(box.h-size*1.15)/2):0;
        lines.forEach((line,i)=>{
            const base=box.y+lift+size*.95+size*1.2*i,{ink,edge}=readableInk(own,ground,box.x,base-size*.8,context.measureText(line).width,size);
            if(edge){
                context.strokeStyle=rgb(edge);
                context.lineWidth=Math.max(2,size/8);
                context.lineJoin='round';
                context.strokeText(line,box.x,base);
            }
            context.fillStyle=rgb(ink);
            context.fillText(line,box.x,base);
        });
    }
}
const warningNames={numbers:'数値'};
function lensCard(turn,data,picture,body){
    const card=h('div',{className:'card'},directionTab(body.direction,t('画像の訳')));
    const stage=h('div',{className:'stage'}),target=body.direction==='en_to_ja'?'ja':'en';
    const overlays=data.overlays||[],surface=h('canvas',{role:'img','aria-label':t('訳文を重ねた画像')});
    if(overlays.length)drawOverlays(surface,picture,overlays,target==='ja');
    const fit=node=>{place(node,{width:Math.round(picture.naturalWidth/Math.max(1,devicePixelRatio))+'px'});return node;};
    const original=h('img',{src:picture.src,alt:t('原文の画像')});
    const compare=h('div',{className:'both'},h('div',{},h('h3',{textContent:t('原文')}),h('p',{textContent:data.source})),h('div',{},h('h3',{textContent:t('訳文')}),h('p',{textContent:data.translation,lang:target})));
    const choices=[['overlay','画像に重ねて表示'],['image','原文画像'],['text','テキスト比較']].filter(([value])=>value!=='overlay' || overlays.length);
    const buttons=choices.map(([value,label])=>h('button',{type:'button','data-value':value,textContent:t(label),onclick:()=>show(value)}));
    const save=button('重ね画像を保存','download-simple','ghost',()=>surface.toBlob(blob=>saveBlob(blob,t('画面の訳')+'_'+stamp()+'.png'),'image/png'));
    save.hidden=!overlays.length;
    const show=value=>{
        for(const choice of buttons)choice.setAttribute('aria-pressed',String(choice.dataset.value===value));
        stage.classList.toggle('plain',value==='text');
        stage.replaceChildren(value==='overlay'?fit(surface):value==='image'?fit(original):compare);
    };
    show(overlays.length?'overlay':'text');
    card.append(h('div',{className:'lens'},h('div',{className:'seg',role:'group','aria-label':t('表示')},buttons),stage));
    if(data.warnings.length){
        const names=[...new Set(data.warnings.map(code=>warningNames[code]||'否定・条件'))].map(name=>t(name));
        card.append(alertBox('','warning',h('p',{className:'ocr-warning',textContent:t('{0}を原文と照合してください。',new Listed('と',names))})));
    }
    const run={text:data.source,translation:data.translation,direction:body.direction,style:body.style==='brief'?'brief':prefs.writingStyle,unitMode:body.unitMode};
    const copy=copyButton('ghost',()=>copyText(copy,data.translation));
    say(copy,t('訳文をコピー'),'title');
    const listen=button('読み上げ','speaker-high','ghost',()=>speak(listen,data.translation,target));
    card.append(h('div',{className:'card-ops'},copy,save,listen,
        button('調整','pencil-simple-line','ghost',()=>setQuote({kind:'refine',run})),button('質問','question','ghost',()=>setQuote({kind:'ask',run}))));
    return card;
}
function stamp(){
    const now=new Date(),two=value=>String(value).padStart(2,'0');
    return now.getFullYear()+two(now.getMonth()+1)+two(now.getDate())+'_'+two(now.getHours())+two(now.getMinutes())+two(now.getSeconds());
}

/* ---- ほかのアプリの上で Ctrl+Alt+T が押されたときの受け取り */
let polling=false;
setInterval(async()=>{
    if(polling || leaving || busy || !hotkeyReady || prefs.globalHotkey!=='on' || modalOpen())return;
    polling=true;
    try{
        const data=await api('hotkey/poll');
        if(data.triggered && !leaving)await receive(data);
    }catch{}
    finally{polling=false;}
},1500);
