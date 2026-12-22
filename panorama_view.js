// All zooming and rasterization stay inside this browser. Only the selected subtree is rendered.
export default function ({data, parentElement}) {
    const panel = parentElement.querySelector(".pano");
    if (!data || !panel || panel.dataset.revision === data.revision) return;
    panel.dataset.revision = data.revision;
    panel.innerHTML = `
      <style>
        .pano{background:#fff;color:#203c50;border:1px solid #d4e1e9;border-radius:9px;overflow:hidden;display:flex;flex-direction:column}
        .pano .controls{display:flex;align-items:center;gap:6px;flex-wrap:wrap;background:#f4f8fa;border-bottom:1px solid #d4e1e9;padding:7px 9px;font-size:14px}
        .pano button{border:1px solid #c9d7e2;background:white;cursor:pointer;border-radius:6px;height:32px;padding:0 11px;font:inherit;color:inherit}
        .pano button:hover{border-color:#16755d;color:#00654f}
        .pano .value{font-variant-numeric:tabular-nums;text-align:center;min-width:44px}
        .pano .caption{margin-right:auto;font-weight:600;padding:0 5px}
        .pano .image-area{overflow:auto;width:100%;aspect-ratio:16/9;position:relative;touch-action:pan-x pan-y;overscroll-behavior:contain}
        .pano img{display:block;max-width:none;user-select:none;margin:auto}
        .pano:fullscreen{width:100vw;height:100vh;border:none;border-radius:0}
        .pano:fullscreen .image-area{flex:1;min-height:0;aspect-ratio:auto}
        .pano .notice{font-size:13px;color:#883c15}
      </style>
      <div class="controls">
        <span class="caption"></span>
        <button data-id="out" title="缩小" aria-label="缩小">−</button>
        <span class="value" aria-live="polite">100%</span>
        <button data-id="in" title="放大" aria-label="放大">＋</button>
        <button data-id="fit">适合窗口</button>
        <button data-id="full">全屏</button>
        <button data-id="png">下载高清 PNG</button>
      </div>
      <div class="image-area" tabindex="0" aria-label="组织架构图，可放大后拖动查看">
        <img draggable="false" />
      </div>
      <div class="notice" role="alert"></div>`;
    const el = selector => panel.querySelector(selector);
    const area = el(".image-area"), img = el("img"), note = el(".notice");
    const button = key => el('[data-id="'+key+'"]');
    el(".caption").textContent = data.caption;
    img.alt = data.title;
    img.src = data.src;
    let zoom = 1, drag = null;
    function fit(next, px=area.clientWidth/2, py=area.clientHeight/2) {
        const posX=(area.scrollLeft+px)/zoom, posY=(area.scrollTop+py)/zoom;
        zoom=Math.max(1, Math.min(10, next));
        const fullscreen=panel.matches(":fullscreen");
        const width=fullscreen ? Math.min(area.clientWidth,area.clientHeight*16/9) : area.clientWidth;
        if(width) img.style.width=width*zoom+"px";
        img.style.height="auto";
        img.style.cursor=zoom===1?"zoom-in":"grab";
        area.scrollLeft=posX*zoom-px;
        area.scrollTop=posY*zoom-py;
        el(".value").textContent=Math.round(zoom*100)+"%";
        button("full").textContent=fullscreen?"退出全屏":"全屏";
    }
    button("in").onclick=()=>fit(zoom*1.4);
    button("out").onclick=()=>fit(zoom/1.4);
    button("fit").onclick=()=>fit(1);
    button("full").onclick=async()=>{
        try {
            if(panel.matches(":fullscreen")) await document.exitFullscreen();
            else await panel.requestFullscreen();
        } catch { note.textContent="当前环境不支持全屏，可用加号放大或下载高清图。"; }
    };
    panel.onfullscreenchange=()=>requestAnimationFrame(()=>fit(1));
    area.ondblclick=e=>{
        const rect=area.getBoundingClientRect();
        fit(zoom===1?2:1,e.clientX-rect.left,e.clientY-rect.top);
    };
    area.onpointerdown=e=>{
        if(e.pointerType==="touch" || e.button!==0 || zoom===1) return;
        drag=[area.scrollLeft+e.clientX,area.scrollTop+e.clientY];
        area.setPointerCapture(e.pointerId);
        img.style.cursor="grabbing";
    };
    area.onpointermove=e=>{
        if(!drag) return;
        area.scrollLeft=drag[0]-e.clientX;
        area.scrollTop=drag[1]-e.clientY;
    };
    area.onpointerup=area.onpointercancel=area.onlostpointercapture=()=>{
        drag=null;img.style.cursor=zoom===1?"zoom-in":"grab";
    };
    button("png").onclick=async()=>{
        const btn=button("png");
        btn.disabled=true; note.textContent="";
        try {
            await img.decode();
            const canvas=document.createElement("canvas");
            canvas.width=data.width;canvas.height=data.width*9/16;
            canvas.getContext("2d").drawImage(img,0,0,canvas.width,canvas.height);
            const blob=await new Promise(resolve=>canvas.toBlob(resolve,"image/png"));
            if(!blob) throw Error();
            const a=document.createElement("a");
            a.download=data.title+".png";a.href=URL.createObjectURL(blob);
            panel.appendChild(a);a.click();a.remove();
            setTimeout(()=>URL.revokeObjectURL(a.href),30000);
        } catch {note.textContent="无法生成高清图，请使用下方的矢量图下载。";}
        finally {btn.disabled=false;}
    };
    img.onload=()=>fit(1);
    const watcher=new ResizeObserver(()=>fit(zoom));
    watcher.observe(area);
    fit(1);
    return ()=>watcher.disconnect();
}
