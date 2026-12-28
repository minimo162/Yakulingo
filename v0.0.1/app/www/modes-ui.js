'use strict';
/* ---- チャット */
function chatHistory(){
    // サーバーは会話を保存しない。新しい 6 件だけを毎回送る。
    return chat.turns.flatMap(turn=>turn.exchange?[
        {role:'user',text:turn.exchange.user.slice(0,1500)},{role:'assistant',text:turn.exchange.reply.slice(0,1500)}]:[]).slice(-6);
}
function runChat(message,shown=message,...head){
    const history=chatHistory();
    const turn=addTurn(shown,...head,shown);
    return perform(turn,'Copilot に接続しています',async tick=>{
        const data=await runJob('chat',{message,detailLevel:locals.detailLevel,unitMode:prefs.unitMode,history},tick);
        turn.exchange={user:message,reply:data.reply};
        return sectionCard(data.sections,data.reply);
    });
}

/* ---- 学習 */
function runLearn(text){
    const kind=locals.learnKind;
    if(kind==='quiz')return runQuiz(text.trim());
    const turn=addTurn(text,h('span',{className:'kind',textContent:learnKinds[kind]}),text);
    const body={submode:kind,text,level:locals.level,detailLevel:locals.detailLevel};
    return perform(turn,'Copilot に接続しています',async tick=>{
        const data=await runJob('learn',body,tick);
        turn.lesson=data;
        return kind==='correction'?correctionCard(turn,data):explainCard(data);
    });
}
function diffLine(parts){
    return h('p',{className:'diff'},parts.map(part=>part.op==='equal'?part.text:h(part.op==='delete'?'del':'ins',{textContent:part.text})));
}
function scoreGrid(scores){
    const known=(scores||[]).filter(item=>item.score!==null);
    return known.length>0 && h('div',{className:'scores'},known.map(item=>h('div',{},h('span',{textContent:t(item.label)}),h('b',{textContent:item.score+' / 4'}),meter(item.score,4,t('{0} 4点中{1}点',t(item.label),item.score)))));
}
const marks={good:'check-circle',warn:'warning',bad:'pencil-simple-line'};
function remarkList(feedback){
    return feedback?.length>0 && h('ul',{className:'remarks'},feedback.map(item=>h('li',{className:item.mark},icon(marks[item.mark]||'info'),h('b',{textContent:item.phrase}),h('span',{textContent:item.text}))));
}
function phraseList(phrases){
    return phrases?.length>0 && h('div',{className:'phrases'},phrases.map(item=>{
        const rows=[['語源・成り立ち',item.origin],['使い方',item.usage]].filter(row=>row[1]);
        const example=item.example && h('dd',{},h('span',{className:'sample',lang:'en',textContent:item.example}),h('br'),item.exampleJa);
        return h('section',{className:'phrase'},h('h4',{textContent:item.phrase}),h('span',{textContent:item.meaning}),
            (rows.length>0 || example) && h('dl',{},rows.map(([name,text])=>[h('dt',{textContent:t(name)}),h('dd',{textContent:text})]),example && [h('dt',{textContent:t('例文')}),example]));
    }));
}
function lessonQuote(turn,data){
    const lesson='元の文:\n'+data.original.slice(0,2600)+'\n\n添削した文:\n'+data.revision.slice(0,2600)+'\n\n';
    return kind=>setQuote({kind,text:data.revision,title:kind==='ask'?'この添削について、何を知りたいですか？':undefined,
        send:text=>runChat('英文の添削について'+(kind==='ask'?'質問です。':'お願いです。添削した文を、次の希望に合わせて直してください。')+'\n\n'+lesson+(kind==='ask'?'質問:':'希望:')+'\n'+text,
            text,h('span',{className:'kind',textContent:kind==='ask'?t('添削への質問'):t('添削の調整')}))});
}
function revisionView(data){
    // 差分と、直した後の文だけの表示を切り替える。
    const body=h('div',{});
    const choices=[['diff','差分を表示'],['clean','修正後のみ']].map(([value,label])=>h('button',{type:'button',textContent:t(label),onclick:()=>show(value)}));
    const show=value=>{
        choices.forEach((choice,i)=>choice.setAttribute('aria-pressed',String((i===0)===(value==='diff'))));
        body.replaceChildren(value==='diff'?diffLine(data.diff):h('p',{className:'diff',textContent:data.revision}));
    };
    show('diff');
    return {body,seg:h('div',{className:'seg',role:'group','aria-label':t('添削の表示')},choices)};
}
function correctionCard(turn,data){
    const card=h('div',{className:'card'},cardTab(icon('highlighter'),h('span',{textContent:t('添削')}),data.cefr && h('em',{textContent:'CEFR '+data.cefr})));
    if(data.unchanged)card.append(alertBox('good','check-circle',h('b',{textContent:t('直すところはありません')}),h('p',{textContent:data.verdict})),h('p',{className:'diff',textContent:data.revision}));
    else{
        const view=revisionView(data);
        card.append(h('div',{className:'card-head'},h('h3',{textContent:data.verdict}),view.seg),view.body);
    }
    const lang=data.language==='ja'?'ja':'en',quoteLesson=lessonQuote(turn,data);
    const good=(data.feedback||[]).filter(item=>item.mark==='good'),fix=(data.feedback||[]).filter(item=>item.mark!=='good');
    const add=(...nodes)=>card.append(...nodes.filter(Boolean));
    add(scoreGrid(data.scores));
    if(good.length)add(h('p',{className:'section-label',textContent:t('良い点')}),remarkList(good));
    if(fix.length)add(h('p',{className:'section-label',textContent:t('改善点')}),remarkList(fix));
    if(data.suggestion && data.suggestion!==data.revision){
        const copySuggestion=copyButton('ghost sm',()=>copyText(copySuggestion,data.suggestion));
        add(h('div',{className:'callout'},icon('lightbulb',true),h('b',{textContent:t('もっと自然な言い方')}),h('p',{textContent:data.suggestion,lang}),copySuggestion));
    }
    if(data.keyPhrases?.length)add(h('p',{className:'section-label',textContent:t('覚えておきたい表現')}),phraseList(data.keyPhrases));
    const copy=copyButton('ghost',()=>copyText(copy,data.revision));
    const listen=button('読み上げ','speaker-high','ghost',()=>speak(listen,data.revision,lang));
    add(h('div',{className:'card-ops'},copy,listen,button('調整','pencil-simple-line','ghost',()=>quoteLesson('refine')),button('質問','question','ghost',()=>quoteLesson('ask'))));
    return card;
}
function explainCard(data){
    const card=h('div',{className:'card'},cardTab(icon('book-bookmark'),h('span',{textContent:t('解説')})),h('div',{className:'prose',textContent:data.summary}));
    if(data.keyPhrases?.length)card.append(phraseList(data.keyPhrases));
    const plain=[data.summary,...(data.keyPhrases||[]).map(item=>[item.phrase+'：'+item.meaning,item.origin,item.usage,item.example,item.exampleJa].filter(Boolean).join('\n'))].join('\n\n');
    const copy=copyButton('ghost',()=>copyText(copy,plain));
    const english=(data.keyPhrases||[]).map(item=>item.example||item.phrase).filter(Boolean).join('\n');
    const listen=english && button('例文を読み上げ','speaker-high','ghost',()=>speak(listen,english,'en'));
    card.append(h('div',{className:'card-ops'},copy,...(listen?[listen]:[])));
    return card;
}
function runQuiz(topic){
    const level=locals.level,label=topic||t('おまかせ');
    const turn=addTurn(t('特訓 {0}',label),h('span',{className:'kind',textContent:t('特訓・{0}',levelNames[level])}),topic?t('{0} について出題',topic):t('1問出題'));
    const avoid=chat.turns.map(item=>item.quiz?.question).filter(Boolean).slice(-8);
    return perform(turn,'問題を考えています',async tick=>{
        const data=await runJob('learn',{submode:'quiz_generate',level,topic,avoid},tick);
        turn.quiz=data;
        return quizCard(turn,data,topic);
    });
}
function quizCard(turn,data,topic){
    const field=h('textarea',{className:'field',rows:2,maxLength:2000,placeholder:t('英訳を入力'),'aria-label':t('英訳の解答欄'),spellcheck:false});
    const answer=button('回答する','arrow-up','strong sm',()=>grade());
    answer.disabled=true;
    const hintText=h('div',{className:'callout',hidden:true},icon('lightbulb',true),h('b',{textContent:t('ヒント')}),h('p',{textContent:data.hint}));
    const hintButton=button('ヒント','lightbulb','ghost sm',()=>{
        hintText.hidden=!hintText.hidden;
        hintButton.setAttribute('aria-pressed',String(!hintText.hidden));
    });
    hintButton.hidden=!data.hint;
    const skip=button('別の問題','arrows-clockwise','ghost sm',()=>{if(!busy)runQuiz(topic);});
    const grade=()=>{
        if(busy || !field.value.trim())return;
        const text=field.value;
        field.readOnly=true;
        answer.hidden=skip.hidden=true;
        const next=addTurn(text,h('span',{className:'kind',textContent:t('解答')}),text);
        perform(next,'答え合わせをしています',async tick=>{
            const result=await runJob('learn',{submode:'quiz_grade',question:data.question,answer:text,level:data.level||locals.level,detailLevel:locals.detailLevel},tick);
            return gradeCard(result,topic);
        });
    };
    field.oninput=()=>{answer.disabled=!field.value.trim();};
    field.onkeydown=event=>{
        if(event.key==='Enter' && event.ctrlKey && !event.isComposing){event.preventDefault();grade();}
    };
    return h('div',{className:'card'},cardTab(icon('exam'),h('span',{textContent:t('次の文を英語にしてください')})),
        h('div',{className:'quiz'},data.scene && h('p',{className:'section-label quiz-scene',textContent:data.scene}),h('p',{className:'q',textContent:data.question}),
            hintText,field,h('div',{className:'row'},hintButton,skip,h('span',{className:'grow'}),answer)));
}
const grades={correct:['check-circle','correct'],close:['warning','close'],incorrect:['x-circle','incorrect']};
function gradeCard(data,topic){
    const [name,tone]=grades[data.result]||grades.close;
    const view=revisionView(data);
    const card=h('div',{className:'card'},cardTab(icon('exam'),h('span',{textContent:t('答え合わせ')})),h('p',{className:'verdict '+tone},icon(name,true),h('span',{textContent:t(data.resultLabel)})));
    const add=(...nodes)=>card.append(...nodes.filter(Boolean));
    add(h('div',{className:'prose',textContent:data.verdict}));
    if(data.revision && data.revision!==data.answer)add(h('div',{className:'card-head'},h('h3',{textContent:t('あなたの解答の添削')}),view.seg),view.body);
    if(data.modelAnswer)add(h('div',{className:'callout'},icon('graduation-cap',true),h('b',{textContent:t('模範解答')}),h('p',{textContent:data.modelAnswer,lang:'en'})));
    add(scoreGrid(data.scores),remarkList(data.feedback));
    if(data.keyPhrases?.length)add(h('p',{className:'section-label',textContent:t('覚えておきたい表現')}),phraseList(data.keyPhrases));
    const listen=button('模範解答を読み上げ','speaker-high','ghost',()=>speak(listen,data.modelAnswer,'en'));
    listen.hidden=!data.modelAnswer;
    add(h('div',{className:'card-ops'},listen,button('次の問題','arrow-up','strong sm push next-quiz',()=>{if(!busy)runQuiz(topic);})));
    card.querySelector('.next-quiz svg').replaceWith(icon('caret-right'));
    return card;
}

/* ---- Excel の一部を短く訳す */
const fitNames={tight:'さらに短く',compact:'ちょうど良い短め',standard:'標準'};
const rangeLimit=5000;
function rangeShape(text){
    // サーバーと同じ読み方で行と列を数える。引用符で囲んだセルの中の改行とタブは、区切りに数えない。
    const pattern=/("[^"]*(?:""[^"]*)*"(?=[\t\r\n]|$)|[^\t\r\n]*)(\t|\r\n|\r|\n|$)/y,rows=[];
    let count=1,open=true;
    while(pattern.lastIndex<text.length || open){
        open=pattern.exec(text)[2]==='\t';
        if(open)count++;
        else{rows.push(count);count=1;}
    }
    return {rows:rows.length,cols:rows.reduce((most,value)=>Math.max(most,value),0),total:rows.reduce((sum,value)=>sum+value,0),key:rows.join()};
}
function readRange(html){
    // コピーされた表から、セルの位置・結合・枠の幅を取り出す。書式は貼り戻しに使うので、元の文字列のまま持つ。
    const excel=html.includes('urn:schemas-microsoft-com:office:excel');
    const body=html.replace(/<!--(?:Start|End)Fragment-->/g,'').replace(/<!\[if supportMisalignedColumns\]>[\s\S]*?<!\[endif\]>/g,'');
    const table=/<table\b[\s\S]*?<\/table>/i.exec(body)?.[0];
    if(!table || (body.match(/<table\b/gi)||[]).length!==1 || !excel && !/<col\b|\s(?:col|row)span\s*=/i.test(table))return null;
    const number=(attributes,name)=>Number(new RegExp('(?:^|\\s)'+name+'\\s*=\\s*["\']?(\\d+(?:\\.\\d+)?)(?![\\d.%])','i').exec(attributes)?.[1]||0);
    const widths=[],slots=[],taken=[];
    let r=-1,c=0,cols=0,cell=null;
    for(const tag of table.matchAll(/<(\/?)(col|tr|td|th)\b((?:"[^"]*"|'[^']*'|[^'">])*)>/gi)){
        const name=tag[2].toLowerCase(),closing=Boolean(tag[1]);
        if(name==='col'){
            for(let i=Math.min(number(tag[3],'span')||1,rangeLimit);i>0;i--)widths.push(number(tag[3],'width'));
        }else if(name==='tr'){
            if(closing)continue;
            r++;
            c=0;
            taken[r]||=[];
        }else if(closing){
            if(cell)cell.end=tag.index;
            cell=null;
        }else{
            if(r<0)return null;
            while(taken[r][c])c++;
            const wide=number(tag[3],'colspan')||1,high=number(tag[3],'rowspan')||1;
            if(wide*high>rangeLimit || (r+1)*(c+wide)>rangeLimit)return null;
            // 隣の空きセルへはみ出して見えるだけの文字は、結合ではない。幅だけを使う。
            const spill=/mso-ignore:\s*colspan/i.test(tag[3]);
            cell={r,c,wide,high,spill,px:number(tag[3],'width'),start:tag.index+tag[0].length,end:null};
            slots.push(cell);
            for(let y=r;y<r+high;y++)for(let x=c;x<c+wide;x++)(taken[y]||=[])[x]=true;
            c+=wide;
            cols=Math.max(cols,c);
        }
    }
    const rows=r+1;
    if(!slots.length || slots.some(slot=>slot.end===null))return null;
    const cells=Array.from({length:rows},()=>Array.from({length:cols},()=>({colspan:1,rowspan:1})));
    let hasBoxWidths=false;
    for(const slot of slots){
        const {r:top,c:left,wide,spill}=slot,high=Math.min(slot.high,rows-top);
        const px=slot.px || widths.slice(left,left+wide).reduce((sum,value)=>sum+value,0);
        if(!spill){
            for(let y=top;y<top+high;y++)for(let x=left;x<left+wide;x++)if(y!==top || x!==left)cells[y][x]={skip:true};
            cells[top][left]={colspan:wide,rowspan:high};
        }
        if(px>0){
            // 7.5 は、游ゴシック 11pt の欧文が実際の Excel の枠で切れない 1 字あたりの px。
            cells[top][left].boxChars=Math.max(4,Math.floor((px-8)/7.5));
            hasBoxWidths=true;
        }
    }
    return {excel,rows,cols,slots,table,style:/<(style)\b[^>]*>[\s\S]*?<\/\1>/i.exec(body)?.[0]||'',hints:{hasBoxWidths,cells}};
}
function noteRange(text,html,whole){
    if(!text)return;
    const shape=rangeShape(text),range=html?readRange(html):null,same=range && range.rows===shape.rows && range.cols===shape.cols;
    chat.excel=whole && same && shape.total<=rangeLimit?{...range,key:shape.key}:null;
    if(shape.total<=rangeLimit && (text.includes('\t') || range && (range.excel || same)))chat.fit||='auto';
    else if(whole && chat.fit==='auto')chat.fit='';
}
function keepRange(){
    // 行やタブの形が変わったら、枠の幅と書式は位置が合わないので捨てる。
    if(chat.excel && (!source.value || rangeShape(source.value).key!==chat.excel.key))chat.excel=null;
    if(chat.fit==='auto' && !source.value)chat.fit='';
}
const sizeText=({rows,cols})=>t('{0}行×{1}列',rows,cols);
function rangeState(text){
    const shape=rangeShape(text),hints=chat.excel?.hints,table=text.includes('\t') || shape.cols>1 || Boolean(hints) && shape.rows>1;
    const size=sizeText(shape),lines=!table && shape.rows>1,split=lines && locals.lineByLine==='on';
    return {lines,single:!table && !split,
        label:hints?.hasBoxWidths?t('Excel範囲 {0}（枠幅取得済）',size):table?t('表の範囲 {0}',size):split?t('複数行（行ごとに翻訳）'):t('短め部分訳')};
}
function syncSnippet(ready){
    byId('fitToggle').hidden=Boolean(attachment);
    byId('fitToggle').setAttribute('aria-pressed',String(Boolean(chat.fit)));
    byId('excelBar').hidden=!ready || !chat.fit;
    if(byId('excelBar').hidden)return;
    const state=rangeState(source.value);
    say(byId('excelState'),state.label);
    byId('excelLines').hidden=!state.lines;
    byId('excelMax').hidden=!state.single;
}
const limitOf=()=>{
    const value=Math.round(Number(byId('excelLimit').value));
    return value?Math.max(4,Math.min(500,value)):0;
};
byId('excelLimit').onchange=()=>{byId('excelLimit').value=limitOf()||'';};
function startSnippet(){
    setSnippet(true);
    return pasteClipboard(true);
}
function setSnippet(on){
    cancelPaste();
    chat.fit=on?'on':'';
    if(!on)byId('excelLimit').value='';
    syncComposer();
    source.focus();
}
byId('fitToggle').onclick=()=>setSnippet(!chat.fit);
byId('excelClose').onclick=()=>setSnippet(false);
// 貼り付けで自動的に入ったときは、送ったら通常の翻訳へ戻る。自分で選んだときは続ける。
function leaveSnippet(){
    cancelPaste();
    if(chat.fit==='auto'){
        chat.fit='';
        byId('excelLimit').value='';
    }
    chat.excel=null;
}
function snippetRequest(text){
    return {range:chat.excel,body:{action:'snippet_fit',text,...textOptions(),fitLevel:locals.fitLevel,lineByLine:locals.lineByLine==='on',
        maxChars:rangeState(text).single?limitOf():0,cellHints:chat.excel?.hints||null}};
}
function runSnippet({body,range}){
    const turn=addTurn(body.text,h('span',{className:'kind',textContent:t('短め部分訳')}),body.text);
    const tab=directionTab(body.direction,fitLabel(body.fitLevel));
    return perform(turn,'Copilot に接続しています',async tick=>{
        turn.run=snippetResult(await runJob('text',body,tick),body,range,{});
        if(prefs.autoCopy==='on')autoCopy(turn.run);
        return translationCard(turn,turn.run);
    },tab);
}
const fitLabel=level=>t('短め部分訳（{0}）',t(fitNames[level]));
function snippetResult(data,body,range,variants){
    // 長さごとの結果を variants に残し、押し直したときは送らずに切り替える。
    const cell=data.grid[0][0];
    return variants[data.fitLevel]={fit:data,body,range,variants,label:fitLabel(data.fitLevel),
        text:data.isGrid?body.text:cell.source.trim(),translation:data.isGrid?data.displayText:cell.text.trim(),
        copy:data.isGrid?data.displayText:data.displayText.replace(/[\r\n]+$/,''),
        direction:data.resolvedDirection,style:body.style,unitMode:body.unitMode,manner:body.manner,notes:[],alternatives:[],warnings:data.warnings||[],logic:data.logicCheck?.issues||[],
        reviewId:data.reviewId,back:data.backCheck?.verdict || data.backCheck?.failed?data.backCheck:null,backOpen:true};
}
async function switchFit(turn,run,level){
    if(busy || run.fit.fitLevel===level)return;
    stopSpeech();
    if(run.variants[level]){
        turn.run=run.variants[level];
        redraw(turn,turn.run);
    }else await sideJob(turn,'長さを変えて訳しています',async tick=>{
        const body={...run.body,fitLevel:level};
        turn.run=snippetResult(await runJob('text',body,tick),body,run.range,run.variants);
    },'.fit-line');
    if(document.activeElement===document.body)turn.card.querySelector('.fit-line [aria-pressed=true]').focus();
}
const fitState=(box,over)=>t((box?'枠目安':'目安')+(over?'超過':'内'));
function fitLine(turn,run){
    const {metrics,isGrid,rows,cols,hasBoxWidths,fitLevel}=run.fit;
    const line=h('p',{className:'num'}),ratio=metrics.origRatioPercent;
    if(isGrid)say(line,t('{0}・{1}/{2}セル{3}（全体 原文比 {4}%）',sizeText({rows,cols}),metrics.fittedCells,metrics.totalCells,t(hasBoxWidths?'枠目安内':'目安内'),ratio));
    else{
        // 上限を指定したときの目標は枠の幅ではないので、枠目安とは書かない。
        const box=hasBoxWidths && !run.body.maxChars,over=metrics.overBudgetCells>0;
        line.append(wording(box?t('枠目安 {0}字に対し {1}字（原文比 {2}%・',metrics.targetWidth,metrics.resultWidth,ratio):t('原文幅 {0} / 訳文幅 {1}（原文比 {2}%・',metrics.sourceWidth,metrics.resultWidth,ratio)),
            h('span',{className:over?'over':'',textContent:fitState(box,over)}),wording(t('）')));
    }
    return h('div',{className:'fit-line'},line,h('div',{className:'seg',role:'group','aria-label':t('訳文の長さ')},Object.entries(fitNames).map(([level,label])=>
        h('button',{type:'button','aria-pressed':String(level===fitLevel),textContent:t(label),onclick:()=>void switchFit(turn,run,level)}))));
}
const isMerged=run=>Boolean(run.fit.clipboardHtml) || run.fit.grid.some(row=>row.some(cell=>cell.colspan>1 || cell.rowspan>1));
// 結合した 1 セルだけを選んで貼ると、Excel がその列幅で切り落とす。範囲の大きさを示して防ぐ。
const mergedGrid=run=>Boolean(run.fit?.isGrid) && (isMerged(run) || run.fit.grid.some(row=>row.some(cell=>cell.skip)));
const rangeSize=run=>sizeText(run.fit);
// サーバーの警告が触れている種類は、まとめの警告で繰り返さない。
const unsaidLogic=run=>run.logic.filter(code=>!run.warnings?.some(text=>text.includes('「'+issueLabels[code]+'」')));
function warningBox(run){
    const shown=run.warnings.filter(text=>run.back?.verdict!=='ok' || !text.startsWith('訳文で「'));
    return shown.length>0 && alertBox('','warning',shown.length>1?h('ul',{className:'flat'},shown.map(text=>h('li',{textContent:serverText(text)}))):h('p',{textContent:serverText(shown[0])}));
}
function snippetTable(turn,run,lang){
    const {fit}=run,mark=t(fit.hasBoxWidths?'枠目安':'目安');
    // 枠の幅がない表では、長さを変えると目安の幅も変わる。比べている幅を示す。
    const compare=cell=>fit.hasBoxWidths?t('枠目安 {0}字に対し {1}字',cell.targetWidth,cell.resultWidth):cell.targetWidth>0?t('目安幅 {0} に対し {1}',cell.targetWidth,cell.resultWidth):t('訳文幅 {0}',cell.resultWidth);
    const describe=cell=>cell.passthrough?t('原文：{0}',cell.source):t('原文：{0}\n{1}（原文比 {2}%・{3}）',cell.source,compare(cell),cell.origRatioPercent,fitState(fit.hasBoxWidths,cell.overBudget));
    const table=h('table',{lang},h('tbody',{},fit.grid.map(row=>h('tr',{},row.filter(cell=>!cell.skip).map(cell=>
        h('td',{colSpan:cell.colspan,rowSpan:cell.rowspan,className:cell.overBudget?'over':'',title:cell.empty?'':describe(cell),textContent:cell.text}))))));
    const card=h('div',{className:'card'},directionTab(run.direction,run.label),fitLine(turn,run),
        h('div',{className:'mini-table',role:'region',tabIndex:0,'aria-label':t('訳した表')},table));
    const add=text=>card.append(h('p',{className:'fit-note',textContent:text}));
    if(fit.metrics.overBudgetCells)add(t('色の付いたセルは{0}を超えています',mark));
    if(mergedGrid(run))add(t('貼り付け先も同じ範囲（{0}）を選択します',rangeSize(run)));
    const kept=run.logic.includes('untranslated')?fit.grid.flat().filter(cell=>!cell.passthrough && cell.text===cell.source).length:0;
    const lost=unsaidLogic(run).filter(code=>code!=='untranslated');
    if(run.warnings?.length)card.append(warningBox(run)||'');
    if(run.logic.includes('untranslated'))card.append(alertBox('','warning',h('p',{textContent:kept?t('{0}個のセルを訳せず、原文のまま残しました。',kept):t('訳せなかった語が残っているセルがあります。原文と見比べてください。')})));
    if(lost.length)card.append(alertBox('','warning',h('p',{textContent:t('原文の{0}にあたる表現が、訳文に見当たらないセルがあります。原文と見比べてください。',issueNames(lost))})));
    const copy=copyButton('ghost',()=>copyRun(copy,run));
    copy.dataset.act='copy';
    card.append(h('div',{className:'card-ops'},copy));
    return card;
}

/* ---- 訳文のコピー */
function rangeHtml(run){
    // 結合があるときだけ HTML も書く。コピー元の書式を残し、セルの文字だけを訳文に替える。
    if(!run.fit || !isMerged(run))return '';
    const {range,fit}=run;
    if(!range || range.slots.some(slot=>!fit.grid[slot.r]?.[slot.c] || fit.grid[slot.r][slot.c].skip))return fit.clipboardHtml;
    const escape=text=>text.replace(/[&<>"]/g,mark=>'&#'+mark.charCodeAt(0)+';').replace(/\r\n?|\n/g,'<br>');
    let html=range.style,at=0;
    for(const {r,c,start,end} of range.slots){
        const cell=fit.grid[r][c];
        // 先頭の = + - は数式と読まれるので、固定の空白を置く。
        html+=range.table.slice(at,start)+(!cell.passthrough && /^[=+\-]/.test(cell.text)?'&nbsp;':'')+escape(cell.text);
        at=end;
    }
    return html+range.table.slice(at);
}
function copyBoth(text,html){
    // コピーのイベントで書くと、style 要素が省かれずに Excel へ届く。
    let done=false;
    const allow=event=>event.preventDefault();
    const put=event=>{
        event.preventDefault();
        event.stopImmediatePropagation();
        event.clipboardData.setData('text/plain',text);
        event.clipboardData.setData('text/html',html);
        done=true;
    };
    document.addEventListener('beforecopy',allow,true);
    document.addEventListener('copy',put,true);
    try{return document.execCommand('copy') && done;}
    catch{return false;}
    finally{
        document.removeEventListener('beforecopy',allow,true);
        document.removeEventListener('copy',put,true);
    }
}
async function putClipboard(run){
    const text=run.fit?run.copy:run.translation,html=rangeHtml(run);
    if(html){
        if(copyBoth(text,html))return;
        try{
            await navigator.clipboard.write([new ClipboardItem({'text/plain':new Blob([text],{type:'text/plain'}),'text/html':new Blob([html],{type:'text/html'})})]);
            return;
        }catch{}
    }
    await navigator.clipboard.writeText(text);
}
async function copyRun(target,run){
    try{
        await putClipboard(run);
        copyFeedback(target,mergedGrid(run)?t('コピー済（{0}のまま貼付）',rangeSize(run)):undefined);
    }catch{report('コピーが許可されていません。文章を選んで Ctrl+C でコピーしてください。','warn');}
}

/* ---- 履歴の検索 */
const search=byId('search'),searchInput=byId('searchInput'),searchList=byId('searchList');
let searchRows=[],searchAt=0;
function openSearch(){
    if(modalOpen())return;
    closePop();
    drawer(false);
    searchInput.value='';
    drawSearch();
    search.showModal();
    searchInput.focus();
}
byId('find').onclick=openSearch;
// 本文だけを、区切りを入れて一行に並べる。操作ボタンの名前は探す対象にしない。
function searchText(item){
    const parts=[],walk=document.createTreeWalker(item.node,NodeFilter.SHOW_ELEMENT|NodeFilter.SHOW_TEXT,node=>
        node.nodeType===Node.TEXT_NODE?NodeFilter.FILTER_ACCEPT:node.matches('button,.tab,.kind,.divider')?NodeFilter.FILTER_REJECT:NodeFilter.FILTER_SKIP);
    while(walk.nextNode())parts.push(walk.currentNode.data);
    return parts.join(' ');
}
function drawSearch(){
    const words=searchInput.value.trim().toLowerCase();
    const found=chats.map(item=>({item,text:searchText(item)})).map(({item,text})=>({item,text,at:text.toLowerCase().indexOf(words)})).filter(({item,at})=>at>=0 || String(item.title).toLowerCase().includes(words)).sort((a,b)=>b.item.updated-a.item.updated);
    searchRows=found.map(({item,text,at})=>{
        const row=h('div',{className:'hit-row',role:'option',id:'hit-'+item.id},icon(modeIcons[item.turns.at(-1).mode]),
            h('span',{},h('b',{textContent:item.title}),words && at>=0 && h('small',{textContent:clip(text.slice(Math.max(0,at-12),at+70),80)})));
        row.onclick=()=>{search.close();showChat(item);};
        return row;
    });
    const starts=words?[]:Object.keys(modeNames).map(mode=>{
        const row=h('div',{className:'hit-row',role:'option',id:'hit-'+mode},icon(modeIcons[mode]),h('span',{},h('b',{textContent:newNames[mode]})));
        row.onclick=()=>{search.close();showChat(createChat(mode));source.focus();};
        return row;
    });
    searchList.replaceChildren();
    if(searchRows.length)searchList.append(h('h3',{textContent:words?t('見つかった履歴'):t('最近の履歴')}),...searchRows);
    else searchList.append(h('p',{className:'empty',textContent:words?t('一致する履歴がありません'):t('履歴はまだありません')}));
    if(starts.length)searchList.append(h('h3',{textContent:t('始める')}),...starts);
    searchRows.push(...starts);
    markSearch(0);
}
function markSearch(at){
    searchAt=searchRows.length?(at+searchRows.length)%searchRows.length:0;
    searchRows.forEach((row,i)=>row.setAttribute('aria-selected',String(i===searchAt)));
    const row=searchRows[searchAt];
    searchInput.setAttribute('aria-activedescendant',row?.id||'');
    row?.scrollIntoView({block:'nearest'});
}
searchInput.oninput=drawSearch;
searchInput.onkeydown=event=>{
    if(event.isComposing)return;
    if(event.key==='ArrowDown' || event.key==='ArrowUp'){event.preventDefault();markSearch(searchAt+(event.key==='ArrowDown'?1:-1));}
    if(event.key==='Enter'){event.preventDefault();searchRows[searchAt]?.click();}
};
search.onclick=event=>{if(outside(search,event))search.close();};
search.addEventListener('close',()=>{searchList.replaceChildren();});

/* ---- 設定 */
const settings=byId('settings'),settingsSearch=byId('settingsSearch'),settingsNav=byId('settingsNav');
const panes=[...settings.querySelectorAll('.pane')];
const paneTitles=new Map(panes.map(pane=>[pane.dataset.pane,t(pane.dataset.title)]));
for(const pane of panes){
    settingsNav.append(h('button',{type:'button','data-pane':pane.dataset.pane,onclick:()=>showPane(pane.dataset.pane)},icon(pane.dataset.icon),h('span',{textContent:paneTitles.get(pane.dataset.pane)}),icon('caret-right')));
}
function showPane(name){
    dropAsk(settings);
    settingsSearch.value='';
    filterSettings();
    for(const pane of panes)pane.classList.toggle('show',pane.dataset.pane===name);
    for(const item of settingsNav.children)item.setAttribute('aria-current',String(item.dataset.pane===name));
    say(byId('settingsTitle'),paneTitles.get(name));
    settings.classList.add('detail');
    settings.querySelector('.set-body').scrollTop=0;
    settings.dataset.at=name;
}
function filterSettings(){
    const words=settingsSearch.value.trim().toLowerCase();
    settings.classList.toggle('searching',Boolean(words));
    let hits=0;
    for(const pane of panes){
        const title=pane.dataset.title.toLowerCase().includes(words);
        let shown=0;
        for(const card of pane.querySelectorAll('.set-card')){
            const rows=[...card.children];
            let kept=0;
            for(const row of rows){
                const match=!words || title || row.textContent.toLowerCase().includes(words);
                row.classList.toggle('filtered',!match);
                if(match)kept++;
            }
            card.classList.toggle('filtered',Boolean(words) && !kept);
            shown+=kept;
        }
        const extra=pane.dataset.pane==='look' && [...presets.map(item=>t(item[1])),t('テーマ'),t('カスタムテーマ'),...customThemes.map(item=>item.name)].some(name=>String(name).toLowerCase().includes(words));
        const match=Boolean(words) && (title || shown>0 || extra);
        if(words)pane.classList.toggle('show',match);
        if(match)hits++;
    }
    byId('settingsEmpty').hidden=!words || hits>0;
    if(words)say(byId('settingsTitle'),t('検索結果'));
    return hits;
}
settingsSearch.oninput=()=>{if(settingsSearch.value.trim())filterSettings();else showPane(settings.dataset.at||'general');};
let settingsOpener;
function openSettings(name){
    if(modalOpen())return;
    closePop();
    settingsOpener=document.activeElement;
    drawer(false);
    notifyAt(byId('settingsStatus'),'','info');
    showPane(name||'general');
    if(!name && mobile.matches)settings.classList.remove('detail');
    syncControls(settings);
    drawHotkey();
    settings.showModal();
    settingsNav.querySelector('[aria-current=true]').focus();
    void loadTerms();
    void drawStyles();
    void drawThemes();
}
byId('settingsOpen').onclick=()=>openSettings();
byId('settingsClose').onclick=byId('settingsListClose').onclick=()=>settings.close();
byId('settingsBack').onclick=()=>{settings.classList.remove('detail');settingsNav.querySelector('[aria-current=true]').focus();};
settings.onclick=event=>{if(outside(settings,event))settings.close();};
settings.addEventListener('close',()=>{dropAsk(settings);closeThemeForm(false);stopSpeech();
    // 開いた場所へ戻す。狭い画面でサイドバーごと隠れたときは、サイドバーを開くボタンへ戻す。
    [settingsOpener,byId('settingsOpen'),toggle].find(node=>node && node!==document.body && node.checkVisibility({visibilityProperty:true}))?.focus();
});
async function drawHotkey(){
    try{hotkeyReady=(await api('ready')).hotkey===true;}catch{}
    say(byId('hotkeyState'),prefs.globalHotkey!=='on'?t('オンにすると、ほかのアプリを使っているときも画面範囲を翻訳できます'):
        hotkeyReady?t('ほかのアプリを使っているときも、このキーで画面範囲を翻訳できます'):t('今は使えません。ほかのアプリが同じキーを使っている可能性があります'));
}
window.addEventListener('prefs',()=>{void pendingSettings.then(()=>{if(settings.open)void drawHotkey();});});
byId('ttsJa').onclick=()=>speak(byId('ttsJa'),'こんにちは。読み上げの速さを確かめています。','ja');
byId('ttsEn').onclick=()=>speak(byId('ttsEn'),'Hello. This is how the reading speed sounds.','en');

/* ---- 文体 */
const styleForm=byId('styleForm'),styleFields={name:byId('styleName'),description:byId('styleDesc'),instruction:byId('styleInst')};
let editedStyle;
const styleErrors=new Map([
    ['invalid_style','名前と指示を入力してください。使えない記号が入っている場合は取り除いてください。'],
    ['style_conflict','同じ名前の文体があります。別の名前を付けてください。'],
    ['style_limit','カスタム文体は 50 件までです。使っていないものを削除してください。'],
    ['style_not_found','この文体は見つかりません。設定を開き直してください。'],
    ['style_locked','保存した文体を読み込めないため変更できません。保存先のファイルを確認してください。']
]);
function styleFailure(error){
    notifyAt(byId('styleStatus'),styleErrors.get(error.message)||'文体を保存できません。保存先の権限を確認してください。','bad');
}
function editStyle(item){
    editedStyle=item;
    styleForm.hidden=false;
    for(const [key,field] of Object.entries(styleFields))field.value=item?.[key]||'';
    notifyAt(byId('styleStatus'),'','info');
    styleFields.name.focus();
}
function closeStyleForm(){
    styleForm.hidden=true;
    editedStyle=null;
    byId('styleAdd').focus();
}
byId('styleAdd').onclick=()=>editStyle(null);
byId('styleCancel').onclick=closeStyleForm;
async function changeStyles(method,body){
    try{
        writingStyles=await api('styles',body,method);
        if(method==='DELETE' && prefs.writingStyle===body.id)prefs.writingStyle='business';
        notifyAt(byId('styleStatus'),'','info');
        syncLanguages();
        renderStyles();
        return true;
    }catch(error){styleFailure(error);return false;}
}
styleForm.onsubmit=async event=>{
    event.preventDefault();
    const body=Object.fromEntries(Object.entries(styleFields).map(([key,field])=>[key,field.value.replace(/[\r\t]/g,' ').trim()]));
    if(editedStyle)body.id=editedStyle.id;
    if(await changeStyles(editedStyle?'PUT':'POST',body))closeStyleForm();
};
const skeletonRows=className=>Array.from({length:3},()=>h('div',{className:className+' skel-row','aria-hidden':'true'},h('i')));
async function drawStyles(){
    const lists=[byId('customStyles'),byId('presetStyles')],first=!lists[1].hasChildNodes();
    if(first)for(const list of lists)list.replaceChildren(...skeletonRows('set-row'));
    try{
        await loadStyles();
        if(writingStyles.notice==='custom_styles_unreadable')styleFailure(new Error('style_locked'));
        renderStyles();
    }catch(error){
        if(first)for(const list of lists)list.replaceChildren();
        styleFailure(error);
    }
}
// 行の面を押すと編集、右端のボタンで削除。
function editRow(name,note,edit,remove){
    const row=h('div',{className:'set-row open'},h('button',{type:'button',className:'row-main','aria-label':t('{0}を編集',name),onclick:edit},h('b',{textContent:name}),h('small',{textContent:note}),icon('caret-right')),
        iconButton(t('{0}を削除',name),'trash','sm',()=>remove(row)));
    return row;
}
// お任せの説明はサーバーの文ではなく、事実だけの短い文を使う。
const styleNote=item=>t(item.id==='auto'?'原文の内容と文脈に合わせて文体を選びます。':item.description||'');
function renderStyles(){
    const custom=byId('customStyles');
    dropAsk(custom);
    custom.replaceChildren(...writingStyles.custom.map(item=>editRow(item.name,item.description||clip(item.instruction||'',90),()=>editStyle(item),async row=>{
        if(await askInline('この文体を削除しますか？','文体を削除',{host:row,danger:true}) && await changeStyles('DELETE',{id:item.id}))byId('styleAdd').focus();
    })));
    if(!writingStyles.custom.length)custom.append(h('p',{className:'empty',textContent:t('カスタム文体はありません')}));
    byId('presetStyles').replaceChildren(...[...writingStyles.presets,writingStyles.brief].map(item=>h('div',{className:'set-row'},h('div',{},h('b',{textContent:t(item.name)}),h('small',{textContent:styleNote(item)})))));
}

/* ---- カスタムテーマ。色は 2 つの色相と背景の染まり方から作り、規則としてシートに置く */
const themeForm=byId('themeForm'),themeList=byId('customThemes'),themeHues={hue:byId('themeHue'),accentHue:byId('themeAccent')};
const surfaces={neutral:['.004','.05'],tinted:['.018','.058'],vivid:['.034','.066']};
const themeLooks=new Map();
let editedTheme=null,draftSurface='tinted';
const themeErrors=new Map([
    ['invalid_theme','名前を入力してください。使えない記号が入っている場合は取り除いてください。'],
    ['theme_limit','カスタムテーマは 20 件までです。使っていないものを削除してください。'],
    ['theme_not_found','このテーマは見つかりません。設定を開き直してください。'],
    ['theme_locked','保存したテーマを読み込めないため変更できません。保存先のファイルを確認してください。']
]);
function themeFailure(error){
    notifyAt(byId('themeStatus'),themeErrors.get(error.message)||'テーマを保存できません。保存先の権限を確認してください。','bad');
}
function paintTheme(id,{hue,accentHue,surface}){
    let rule=themeLooks.get(id);
    if(!rule)themeLooks.set(id,rule=addLook('[data-preset="'+id+'"]'));
    const [tone,color]=surfaces[surface];
    rule.style.setProperty('--hue',String(hue));
    rule.style.setProperty('--accent-hue','calc('+accentHue+' + var(--mode-shift))');
    rule.style.setProperty('--t',tone);
    rule.style.setProperty('--c',color);
}
function useThemes(items){
    customThemes=items.filter(item=>/^custom:[a-f0-9]{12}$/.test(item.id) && surfaces[item.surface]);
    for(const [id,rule] of themeLooks)if(id!=='custom:draft' && !customThemes.some(item=>item.id===id)){
        dropLook(rule);
        themeLooks.delete(id);
    }
    for(const item of customThemes)paintTheme(item.id,item);
    dropAsk(themeList);
    themeList.hidden=!customThemes.length;
    // 見本を押すと選択、名前の行を押すと編集。
    themeList.replaceChildren(...customThemes.map(item=>{
        const node=h('div',{className:'theme'},h('label',{},h('input',{type:'radio',name:'preset',value:item.id,checked:prefs.preset===item.id,'aria-label':item.name}),swatch(item.id)),
            h('div',{className:'theme-name'},h('button',{type:'button',className:'row-main','aria-label':t('{0}を編集',item.name),onclick:()=>editTheme(item)},h('span',{textContent:item.name}),icon('caret-right')),
                iconButton(t('{0}を削除',item.name),'trash','sm',()=>removeTheme(item,node))));
        return node;
    }));
}
function pickTheme(id){
    closeThemeForm(false);
    return setPref('preset',id);
}
themeList.onchange=event=>pickTheme(event.target.value);
const themeValues=()=>({name:byId('themeName').value.trim(),hue:Number(themeHues.hue.value),accentHue:Number(themeHues.accentHue.value),surface:draftSurface});
function previewTheme(){
    const values=themeValues();
    byId('themeHueValue').textContent=values.hue+'°';
    byId('themeAccentValue').textContent=values.accentHue+'°';
    for(const choice of byId('themeSurface').children){
        const chosen=choice.dataset.value===draftSurface;
        choice.setAttribute('role','radio');
        choice.setAttribute('aria-checked',String(chosen));
        choice.tabIndex=chosen?0:-1;
    }
    paintTheme('custom:draft',values);
}
function editTheme(item){
    editedTheme=item;
    byId('themeName').value=item?.name||'';
    themeHues.hue.value=item?.hue??262;
    themeHues.accentHue.value=item?.accentHue??262;
    draftSurface=item?.surface||'tinted';
    notifyAt(byId('themeStatus'),'','info');
    previewTheme();
    themeDraft=true;
    root.dataset.fade='live';
    syncTheme();
    themeForm.hidden=false;
    themeForm.scrollIntoView({block:'nearest'});
    byId('themeName').focus();
}
function closeThemeForm(focus=true){
    if(themeForm.hidden)return;
    themeForm.hidden=true;
    themeDraft=false;
    delete root.dataset.fade;
    syncTheme();
    if(focus)byId('themeAdd').focus();
}
byId('themeAdd').onclick=()=>editTheme(null);
byId('themeCancel').onclick=closeThemeForm;
themeForm.oninput=previewTheme;
byId('themeSurface').onclick=event=>{
    const choice=event.target.closest('[data-value]');
    if(!choice)return;
    draftSurface=choice.dataset.value;
    previewTheme();
};
async function changeThemes(method,body){
    try{
        const data=await api('themes',body,method);
        useThemes(data.themes);
        notifyAt(byId('themeStatus'),'','info');
        return data.id||body.id;
    }catch(error){themeFailure(error);return '';}
}
themeForm.onsubmit=async event=>{
    event.preventDefault();
    const body=themeValues();
    if(editedTheme)body.id=editedTheme.id;
    const id=await changeThemes(editedTheme?'PUT':'POST',body);
    if(!id)return;
    closeThemeForm();
    await setPref('preset',id);
    applyPrefs();
};
// 確認は同じ段の終わりに出し、隣の見本を動かさない。
const rowEnd=node=>[...themeList.children].filter(item=>item.offsetTop===node.offsetTop).pop();
async function removeTheme(item,node){
    if(!await askInline(t('「{0}」を削除しますか？',item.name),'テーマを削除',{after:rowEnd(node),danger:true}))return;
    if(!await changeThemes('DELETE',{id:item.id}))return;
    if(editedTheme?.id===item.id)closeThemeForm();
    // 使っていたテーマを消したときは、サーバーと同じく標準の配色へ戻る。
    if(prefs.preset===item.id)prefs.preset='space';
    applyPrefs();
    byId('themeAdd').focus();
}
async function drawThemes(){
    try{useThemes((await api('themes')).themes);applyPrefs();}
    catch(error){themeFailure(error);}
}

/* ---- 用語集 */
const term=byId('term'),target=byId('target');
let glossaryTerms=[],termsReady=false;
function editTerm(item){
    term.value=item?item.Source:'';
    target.value=item?item.Target:'';
    term.readOnly=Boolean(item);
    say(byId('save'),item?t('用語を保存'):t('用語を追加'));
    byId('reset').hidden=!item;
    (item?target:term).focus();
}
byId('reset').onclick=()=>editTerm(null);
function renderTerms(){
    const words=byId('termFilter').value.trim().toLowerCase();
    const shown=glossaryTerms.filter(item=>(item.Source+'\n'+item.Target).toLowerCase().includes(words));
    say(byId('termCount'),t('登録用語 {0} 件',glossaryTerms.length));
    byId('termFilter').parentElement.hidden=!glossaryTerms.length;
    dropAsk(byId('terms'));
    byId('terms').replaceChildren(...shown.map(item=>editRow(item.Source,item.Target,()=>editTerm(item),async row=>{
        if(await askInline('この用語を削除しますか？','用語を削除',{host:row,danger:true}))await loadTerms({source:item.Source,target:item.Target},'DELETE');
    })));
    if(!shown.length)byId('terms').append(h('p',{className:'empty',textContent:glossaryTerms.length?t('一致する用語がありません'):t('登録用語はありません')}));
}
byId('termFilter').oninput=renderTerms;
async function loadTerms(body,method){
    if(!termsReady && !body)byId('terms').replaceChildren(...skeletonRows('set-row'));
    try{
        const data=await api('glossary',body,method);
        termsReady=true;
        glossaryTerms=data.terms;
        renderTerms();
        if(body)editTerm(null);
        notifyAt(byId('termStatus'),'','info');
    }catch(error){
        let message='用語集を更新できません。保存先の権限を確認してください。';
        if(!body || error.message==='invalid_glossary'){
            byId('terms').replaceChildren();
            message='用語集を読み込めません。ファイルの形式と権限を確認してください。';
        }else if(error.message==='invalid_term')message='入力に誤りがあります。空白や改行を除いて用語と訳語を入力してください。';
        else if(error.message==='term_conflict')message=method==='POST'?'すでに登録されています。一覧から編集してください。':'用語が見つかりません。設定を開き直してください。';
        notifyAt(byId('termStatus'),message,'bad');
    }
}
byId('termForm').onsubmit=event=>{
    event.preventDefault();
    void loadTerms({source:term.value,target:target.value},term.readOnly?'PUT':'POST');
};

/* ---- ショートカットの一覧 */
const keyTable=[
    ['全体',[['新しく始める','Ctrl','N'],['履歴を検索','Ctrl','K'],['サイドバーを開閉','Ctrl','B'],['設定','Ctrl',',']]],
    ['モード',[['翻訳','Ctrl','1'],['チャット','Ctrl','2'],['学習','Ctrl','3'],['画面範囲を翻訳','Ctrl','4']]],
    ['入力と編集',[['送信','Ctrl','Enter'],['改行','Shift','Enter'],['調整・質問をやめる','Esc'],['PDFの訳文を印刷','Ctrl','P']]],
    ['ほかのアプリの上で',[['画面範囲を翻訳','Ctrl','Alt','T']]]
];
byId('keys').append(...keyTable.flatMap(([title,rows])=>[h('h3',{textContent:t(title)}),
    h('div',{className:'set-card'},rows.map(([label,...keys])=>h('div',{className:'key-row'},h('span',{textContent:t(label)}),h('span',{},keys.map(key=>h('kbd',{textContent:key}))))))]));

/* ---- 初回の案内 */
const intro=byId('onboarding');
let introStep=0;
const introSteps=[
    ()=>[h('h2',{id:'obTitle',textContent:t('文章と資料の翻訳')}),h('p',{textContent:t('YakuLingo は、仕事の文章と資料を業務版 M365 Copilot で訳すアプリです。')}),
        h('div',{className:'ob-points'},
            h('div',{},h('b',{textContent:t('Excelの表・方眼紙をレイアウトを保って日英PDF化')}),h('p',{textContent:t('枠に収まるよう文字サイズと訳の長さを調整します。結果は編集画面で直せます。')})),
            h('div',{},h('b',{textContent:t('意味のずれを戻し訳で確認')}),h('p',{textContent:t('直せる点と誤りを分けて示します。')})),
            h('div',{},h('b',{textContent:t('文章の数値は伏せて送信')}),h('p',{textContent:t('訳文に戻すときに元の数値を入れます。')})))],
    ()=>{
        const themes=preset.cloneNode(true);
        themes.removeAttribute('id');
        for(const input of themes.querySelectorAll('input')){
            input.name='introPreset';
            input.checked=input.value===prefs.preset;
        }
        themes.onchange=event=>setPref('preset',event.target.value);
        return [h('h2',{id:'obTitle',textContent:t('見やすい色を選んでください')}),h('p',{textContent:t('あとから設定でいつでも変えられます。')}),
            seg('theme',[['system','システム'],['light','ライト'],['dark','ダーク']],'配色モード'),themes];
    },
    ()=>{
        const status=h('small',{className:'sign-status',role:'status'});
        const enter=signinButton(),done=h('span',{className:'badge good','data-signed':'yes',hidden:true},t('接続済み'));
        enter.dataset.signed='no';
        const connect=h('div',{className:'set-row'},h('div',{},h('b',{textContent:t('業務版 M365 Copilot')}),status),enter,done);
        const unit=h('div',{className:'set-row'},h('div',{},h('b',{textContent:t('金額の単位')}),h('small',{textContent:t('1,200億円の英語での書き方')})),seg('unitMode',unitChoices,'金額の単位'));
        queueMicrotask(()=>applyBridge({state:bridgeState||'preparing'}));
        return [h('h2',{id:'obTitle',textContent:t('仕事の設定を確かめます')}),h('p',{textContent:t('入力した文章とファイルは、業務版 M365 Copilot に送って翻訳します。')}),h('div',{className:'set-card'},connect,unit)];
    },
    ()=>[h('h2',{id:'obTitle',textContent:t('準備ができました')}),h('p',{textContent:t('文章を貼り付けるか、ファイルを画面にドロップしてください。')}),
        h('div',{className:'set-card'},[['ファイルを翻訳','画面のどこにでもドロップできます'],['画面の一部を翻訳','Ctrl + 4 で範囲を選びます'],['使い方の一覧','設定の「ショートカット」にあります']].map(([label,note])=>h('div',{className:'set-row'},h('div',{},h('b',{textContent:t(label)}),h('small',{textContent:t(note)})))))]
];
function drawIntro(){
    intro.querySelector('.ob-dots').replaceChildren(...introSteps.map((_,i)=>h('i',{className:i===introStep?'now':''})));
    byId('obStage').replaceChildren(...introSteps[introStep]());
    syncControls(intro);
    byId('obBack').hidden=introStep===0;
    byId('dismissIntro').hidden=introStep===introSteps.length-1;
    say(byId('obNext'),introStep===introSteps.length-1?t('はじめる'):t('次へ'));
    intro.scrollTop=0;
}
window.addEventListener('language',()=>{if(intro.open)drawIntro();});
function openOnboarding(){
    introStep=0;
    drawIntro();
    intro.showModal();
    byId('obNext').focus();
}
function finishOnboarding(){
    intro.close();
    byId('obStage').replaceChildren();
    prefs.onboarding='done';
    source.focus();
    return saveSettings({onboarding:'done'});
}
intro.oncancel=event=>{event.preventDefault();void finishOnboarding();};
byId('dismissIntro').onclick=finishOnboarding;
byId('obBack').onclick=()=>{introStep--;drawIntro();byId('obNext').focus();};
byId('obNext').onclick=()=>{
    if(introStep===introSteps.length-1){void finishOnboarding();return;}
    introStep++;
    drawIntro();
};
