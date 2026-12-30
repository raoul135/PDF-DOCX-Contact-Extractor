'use strict';
window.adapter = (() => {
  async function send(path, data) {
    const response = await fetch('/api/' + path, {
      method:'POST', headers:{'Content-Type':'application/json','X-Desk':document.querySelector('meta[name=desk]').content},
      body: JSON.stringify(data)
    });
    if (!response.ok) throw new Error((await response.json()).error || 'Please reload the app.');
    return response;
  }
  function encode(file) {
    return new Promise((resolve,reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve({name:file.name,data:reader.result.split(',')[1]});
      reader.onerror = () => reject(new Error('Cannot read ' + file.name));
      reader.readAsDataURL(file);
    });
  }
  return {
    async read(files) {
      if (!files) return (await send('sample',{})).json();
      if (files.length > 20 || files.reduce((total,x) => total + x.size,0) > 20*1024*1024)
        throw new Error('Choose at most 20 files totalling up to 20 MB.');
      if (files.some(x => !/\.(pdf|docx)$/i.test(x.name))) throw new Error('Choose only PDF and DOCX documents.');
      return (await send('read',{files:await Promise.all(files.map(encode))})).json();
    },
    async download({batch},decisions,format) {
      return (await send('export',{batch,decisions,format})).blob();
    },
    async clear({batch}) {await send('clear',{batch});}
  };
})();
