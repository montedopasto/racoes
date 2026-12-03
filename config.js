// config.js do site racoes.montedopasto.pt
// É o mesmo repositório SalesVision do site encomendas.montedopasto.pt; mudam só estes valores.
window.ENCOMENDAS_CONFIG = {
  clientId: '9d1ce466-7e62-44f8-a46d-ad22694edb66',
  tenantId: 'ee417351-ea90-41e0-9147-5ea6ab38ea49',
  redirectUri: 'https://racoes.montedopasto.pt/',
  domain: 'montedopasto.pt',
  // Pasta SharePoint: Documentos Partilhados › Racoes › dados
  dataDriveId: 'b!tDspHS-8_06fSneRoEVGiIzQ_wwWK5dJhqGpmrL0k_yVQ7fm29iyQ7jbVXGCuMch',
  dataFolderId: '01NEJB4KCZBGQ2UV5UGNBLIPT2BRE5ZTZE',
  // A app (index.html e platform.js) é lida da pasta "app", ao lado de "dados": Racoes › app
  appFolder: 'app',
  // Quem pode alterar as Definições da app (emails em minúsculas)
  admins: ['pedro.horta@montedopasto.pt', 'pedro.sa@montedopasto.pt', 'jose.almanso@montedopasto.pt']
};
