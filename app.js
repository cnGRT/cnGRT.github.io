document.addEventListener('click', async function(e){
  const a = e.target.closest('.tree a');
  if(!a) return;
  e.preventDefault();
  const repo = a.dataset.repo, file = a.dataset.file;
  const url = 'files/' + repo + '/' + file;
  const box = document.getElementById('viewer');
  try{
    const r = await fetch(url);
    const text = await r.text();
    const lines = text.split('\n').map((l,i)=>String(i+1).padStart(4,' ')+'  '+l).join('\n');
    document.getElementById('vcode').textContent = lines;
    document.getElementById('vtitle').textContent = repo + '/' + file;
    box.hidden = false;
    box.scrollIntoView({behavior:'smooth',block:'start'});
  }catch(err){
    document.getElementById('vcode').textContent = '无法加载：' + err;
    box.hidden = false;
  }
});
document.addEventListener('click', function(e){
  if(e.target.id === 'vclose') document.getElementById('viewer').hidden = true;
});
