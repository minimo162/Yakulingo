import {getDocument,GlobalWorkerOptions,OPS} from '/vendor/pdfjs/build/pdf.min.mjs';
import {reconstructTextContentDetailed} from '/pdf-text-reconstruct.mjs';

GlobalWorkerOptions.workerSrc='/vendor/pdfjs/build/pdf.worker.compat.mjs';
const imageOps=new Set([OPS.paintImageXObject,OPS.paintInlineImageXObject,OPS.paintImageMaskXObject,OPS.paintImageXObjectRepeat,OPS.paintImageMaskXObjectRepeat,OPS.paintInlineImageXObjectGroup,OPS.paintImageMaskXObjectGroup]);

export function openDocument(data){
    return getDocument({data,cMapUrl:'/vendor/pdfjs/cmaps/',cMapPacked:true,wasmUrl:'/vendor/pdfjs/wasm/',isEvalSupported:false,useSystemFonts:true});
}

// Isolated glyphs such as "?" cannot supply a paragraph. Preserve short readable headings.
export function needsImage(text){
    const chars=Array.from(text.replace(/[ \r\n\t]/g,''));
    const bad=chars.filter(c=>/[\u0000-\u001f\u007f-\u009f\uFFFD\p{Co}]/u.test(c)).length;
    return chars.filter(c=>/[\p{L}\p{N}]/u.test(c)).length<2 || bad>=chars.length*.2;
}
export async function extractPage(page){
    const content=await page.getTextContent();
    const text=content.items.map(item=>item.str).join('');
    const viewport=page.getViewport({scale:1});
    const n=page.pageNumber;
    if(!text.trim()){
        const ops=await page.getOperatorList();
        if(!ops.fnArray.some(op=>imageOps.has(op)))return {page:n,mode:'blank',paragraphs:[]};
    }
    if(needsImage(text))return {page:n,mode:'image',paragraphs:[]};
    const layout=reconstructTextContentDetailed(content,{pageWidth:viewport.width,pageHeight:viewport.height});
    const paragraphs=layout.blocks.filter(block=>block.text.trim()).map((block,i)=>({
        id:'p'+n+'-'+(i+1),text:block.text,role:block.role,bbox:block.bbox,itemCount:block.sourceItemIds.length,
        uncertain:block.role==='order-uncertain'||block.writingMode==='vertical'
    }));
    return {page:n,mode:paragraphs.length?'text':'image',paragraphs};
}
export function renderPage(page,canvas,longEdge){
    const size=page.getViewport({scale:1});
    const viewport=page.getViewport({scale:longEdge/Math.max(size.width,size.height)});
    canvas.width=Math.max(1,Math.ceil(viewport.width));
    canvas.height=Math.max(1,Math.ceil(viewport.height));
    return page.render({canvasContext:canvas.getContext('2d'),viewport});
}
export async function imageData(page){
    const canvas=document.createElement('canvas');
    try{
        await renderPage(page,canvas,1800).promise;
        return canvas.toDataURL('image/png').split(',')[1];
    }finally{canvas.width=canvas.height=0}
}
export function exportText(pages,compare,markdown){
    const format=text=>markdown?text.replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/^(\s*)([#>+*\x60-]|\d+\.)/gm,'$1\\$2'):text;
    return pages.map(page=>{
        const lines=[(markdown?'## ':'')+'ページ '+page.page];
        for(const part of page.paragraphs){
            if(compare)lines.push(format(part.source));
            lines.push(format(part.translation));
        }
        return lines.join('\r\n\r\n');
    }).join('\r\n\r\n');
}
