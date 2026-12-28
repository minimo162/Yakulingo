function probePreset(value){
    const radio=document.querySelector('input[type=radio][value="'+value+'"]');
    if(!radio)throw Error('missing preset '+value);
    radio.checked=true;
}
async function answerDialog(action){
    const dialog=document.querySelector('dialog#ask:modal');
    if(document.querySelectorAll('dialog:modal').length!==1 || document.querySelector('.inline-ask'))throw Error('overlapping confirmation');
    if(!dialog)throw Error('confirmation missing for '+action);
    if(action==='escape')dialog.requestClose();
    else if(action==='backdrop')dialog.dispatchEvent(new MouseEvent('click',{bubbles:true,clientX:1,clientY:1}));
    else{
        const choices=[...dialog.querySelectorAll('button:enabled')].filter(b=>b.checkVisibility() &&
            (b.innerText.trim()==='キャンセル')===(action==='cancel'));
        if(choices.length!==1)throw Error('confirmation choices '+action);
        choices[0].click();
    }
    await new Promise(resolve=>setTimeout(resolve,0));
    if(dialog.open)throw Error('confirmation still open '+action);
}

async function answerInline(scope,label,action){
    const bars=document.querySelectorAll('.inline-ask'),bar=bars[0];
    const modals=document.querySelectorAll('dialog:modal');
    if(bars.length!==1 || !scope.contains(bar) || !bar.checkVisibility() ||
        modals.length!==(scope.matches('dialog:modal')?1:0) || document.querySelector('#ask[open]'))
        throw Error('expected inline confirmation only: '+label);
    const cancel=bar.querySelector('.inline-ask-cancel'),ok=bar.querySelector('.inline-ask-ok');
    if(!cancel?.checkVisibility() || !ok?.checkVisibility() || cancel.disabled || ok.disabled ||
        cancel.innerText.trim()!==(label==='変更を破棄'?'編集を続ける':'キャンセル') || ok.innerText.trim()!==label || document.activeElement!==cancel)
        throw Error('inline choices or focus: '+label);
    if(action==='escape')cancel.dispatchEvent(new KeyboardEvent('keydown',{key:'Escape',bubbles:true,cancelable:true}));
    else (action==='accept'?ok:cancel).click();
    await new Promise(resolve=>setTimeout(resolve,0));
    if(document.querySelector('.inline-ask') || document.querySelector('#ask[open]'))throw Error('confirmation still open: '+label);
}
