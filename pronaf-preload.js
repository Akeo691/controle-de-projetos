const { contextBridge, ipcRenderer } = require('electron');
const chamar = (nome) => (o) => ipcRenderer.invoke('pronaf:' + nome, o);
contextBridge.exposeInMainWorld('pronaf', {
  getKey: chamar('getKey'),
  setKey: chamar('setKey'),
  uso: chamar('uso'),
  projetista: chamar('projetista'),
  pasta: chamar('pasta'),
  escolherPasta: chamar('escolherPasta'),
  abrirCliente: chamar('abrirCliente'),
  salvarFicha: chamar('salvarFicha'),
  salvarComo: chamar('salvarComo'),
  preencher: chamar('preencher'),
  pastagem: chamar('pastagem')
});
