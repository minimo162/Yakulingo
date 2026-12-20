function probePreset(value){
    const radio=document.querySelector('input[type=radio][value="'+value+'"]');
    if(!radio)throw Error('missing preset '+value);
    radio.checked=true;
}
async function answerDialog(action){
    const dialog=document.querySelector('dialog#ask:modal');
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
