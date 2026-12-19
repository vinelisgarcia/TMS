(function (root) {
  'use strict';
  const colors={paper:'#EDF2F8',navy:'#152B43',ink:'#172C43',muted:'#50687D',accent:'#006D76',white:'#FFFFFF',line:'#D8E2ED',light:'#BFD4E3'};
  const font='Arial, sans-serif';
  function dateLabel(value,options){
    const [d,m,y]=String(value).split('/').map(Number);
    const date=new Date(Date.UTC(y,m-1,d));
    return Number.isFinite(date.getTime()) ? new Intl.DateTimeFormat('es-DO',{...options,timeZone:'UTC'}).format(date) : String(value);
  }
  function render(snapshot){
    const days=snapshot.days;
    if(!days?.length||days.length>7)throw new Error('La semana seleccionada no está disponible.');
    const canvas=document.createElement('canvas'), ctx=canvas.getContext('2d');
    if(!ctx)throw new Error('El navegador no puede generar imágenes del calendario.');
    const width=1680, margin=48, gap=16, col=(width-2*margin-gap*(days.length-1))/days.length, top=260;
    const fontAt=(size,bold=false)=>`${bold?'bold ':''}${size}px ${font}`;
    function lines(value,max,size,bold=false){
      const input=String(value??'').replace(/\s+/g,' ').trim();
      if(!input)return [];
      ctx.font=fontAt(size,bold);
      const result=[];let line='';
      for(let word of input.split(' ')){
        if(line&&ctx.measureText(line+' '+word).width<=max){line+=' '+word;continue;}
        if(line){result.push(line);line='';}
        if(ctx.measureText(word).width<=max){line=word;continue;}
        let chunk='';
        for(const char of word){
          if(chunk&&ctx.measureText(chunk+char).width>max){result.push(chunk);chunk='';}
          chunk+=char;
        }
        line=chunk;
      }
      if(line)result.push(line);return result;
    }
    const layouts=days.map(day=>{
      const lanes=(day.lanes||[]).map(lane=>{
        const cards=lane.groups.map(group=>{
          const name=lines(group.name,col-68,23,true);
          const note=lines(group.route+(group.trips?' · '+group.trips:''),col-68,18);
          const label=group.status==='Entregado parcial'?'Entrega parcial':group.status||(group.partial?'Ruta parcial':(group.done?'Marcado completo':'Programado'));
          return {name,note,label,h:27+name.length*28+note.length*23+32};
        });
        return {truck:lane.truck,cards,h:50+cards.reduce((a,c)=>a+c.h+9,0)};
      });
      return {...day,lanes,h:84+lanes.reduce((a,l)=>a+l.h+10,0)};
    });
    const columnsH=Math.max(264,...layouts.map(day=>day.h+14));
    const height=top+columnsH+122;
    // Avoid exceeding mobile browser canvas limits; never truncate routes.
    if(height>8000||width*height>13000000)throw new Error('La semana es demasiado extensa para una sola imagen. Filtra por cliente o reduce el número de despachos visibles.');
    canvas.width=width;canvas.height=height;
    function rounded(x,y,w,h,r,fill,stroke){
      ctx.beginPath();ctx.moveTo(x+r,y);ctx.lineTo(x+w-r,y);ctx.quadraticCurveTo(x+w,y,x+w,y+r);
      ctx.lineTo(x+w,y+h-r);ctx.quadraticCurveTo(x+w,y+h,x+w-r,y+h);
      ctx.lineTo(x+r,y+h);ctx.quadraticCurveTo(x,y+h,x,y+h-r);
      ctx.lineTo(x,y+r);ctx.quadraticCurveTo(x,y,x+r,y);ctx.closePath();
      ctx.fillStyle=fill;ctx.fill();if(stroke){ctx.strokeStyle=stroke;ctx.lineWidth=1;ctx.stroke();}
    }
    function write(value,x,y,size,color=colors.ink,bold=false){
      ctx.font=fontAt(size,bold);ctx.textBaseline='top';ctx.fillStyle=color;ctx.fillText(value,x,y);
    }
    function label(value,x,y,bg,ink){
      ctx.font=fontAt(16,true);const w=Math.ceil(ctx.measureText(value).width)+20;
      rounded(x,y,w,25,7,bg);write(value,x+10,y+4,16,ink,true);
    }
    ctx.fillStyle=colors.paper;ctx.fillRect(0,0,width,height);
    ctx.fillStyle=colors.navy;ctx.fillRect(0,0,width,218);
    ctx.fillStyle='#24B0AC';ctx.fillRect(margin,39,44,5);
    write('ÁLVAREZ  /  OPERACIONES DE LOGÍSTICA',margin,60,20,colors.light,true);
    write(snapshot.market==='JM'?'Despachos de Jamaica':'Calendario de despachos',margin,98,52,colors.white,true);
    write(dateLabel(days[0].date,{day:'numeric',month:'long',year:'numeric'})+' – '+dateLabel(days.at(-1).date,{day:'numeric',month:'long',year:'numeric'}),margin,167,26,colors.light);
    const groups=layouts.flatMap(day=>day.lanes.flatMap(l=>l.cards));
    const active=layouts.filter(day=>day.lanes.length).length;
    const mx=width-margin-336;
    rounded(mx,58,336,116,17,'#213C55');
    write(String(groups.length),mx+20,76,39,colors.white,true);
    write('DESPACHOS',mx+20,131,17,colors.light,true);
    write(String(active),mx+187,76,39,colors.white,true);
    write('DÍAS CON CARGA',mx+187,131,17,colors.light,true);
    if(snapshot.filtered)label('FILTRO DE CLIENTE APLICADO',margin,227,'#D4E9EB','#14555A');
    layouts.forEach((day,i)=>{
      const x=margin+i*(col+gap);
      rounded(x,top,col,columnsH,17,colors.white,colors.line);
      const weekday=dateLabel(day.date,{weekday:'long'});
      write(weekday.charAt(0).toUpperCase()+weekday.slice(1),x+16,top+16,24,colors.ink,true);
      write(day.date,x+16,top+51,18,colors.muted);
      let y=top+82;
      if(!day.lanes.length){write(day.holiday?'Feriado RD':'Sin despachos',x+16,y+4,19,colors.muted);return;}
      day.lanes.forEach(lane=>{
        rounded(x+14,y,col-28,38,8,'#E2EBF4');
        write(lane.truck,x+23,y+9,19,colors.navy,true);
        y+=47;
        lane.cards.forEach(card=>{
          rounded(x+14,y,col-28,card.h,10,'#F6F9FC',colors.line);
          let ty=y+11;
          for(const v of card.name){write(v,x+26,ty,23,colors.ink,true);ty+=28;}
          for(const v of card.note){write(v,x+26,ty,18,colors.muted);ty+=23;}
          const done=['Entregado','Marcado completo'].includes(card.label);
          const flagged=['Entrega parcial','Ruta parcial','Por verificar'].includes(card.label);
          label(card.label,x+26,ty+3,done?'#D9EEE3':flagged?'#F7E9CC':'#E5EDF5',done?'#255A46':flagged?'#74490E':'#3B5670');
          y+=card.h+9;
        });
        y+=13;
      });
    });
    ctx.fillStyle=colors.line;ctx.fillRect(margin,top+columnsH+26,width-2*margin,1);
    write('Logística Álvarez',margin,top+columnsH+43,19,colors.ink,true);
    write('Vista semanal · Sin importes, notas internas ni fotos adjuntas',margin,top+columnsH+72,18,colors.muted);
    return canvas;
  }

  function download(snapshot){
    return new Promise((resolve,reject)=>{
      try{
        render(snapshot).toBlob(blob=>{
          if(!blob){reject(new Error('No se pudo crear el archivo PNG.'));return;}
          const url=URL.createObjectURL(blob), link=document.createElement('a');
          link.download='TMS-despachos-'+(snapshot.market==='JM'?'jamaica-':'')+'semana-'+snapshot.days[0].date.split('/').reverse().join('-')+'.png';
          link.href=url;document.body.appendChild(link);link.click();link.remove();
          setTimeout(()=>URL.revokeObjectURL(url),30000);resolve();
        },'image/png');
      }catch(error){reject(error);}
    });
  }
  root.CalendarWeekImage={render,download};
})(window);
