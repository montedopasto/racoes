# racoes.montedopasto.pt — Encomendas de rações (Monte do Pasto)

Funciona exatamente como o site encomendas.montedopasto.pt (repositório SalesVision):
a entrada é feita com a conta Microsoft @montedopasto.pt, e a app e os dados são lidos de uma pasta do SharePoint.
Assim, as alterações à app fazem-se na pasta, sem passar pela informática.

## Pasta SharePoint (já criada)
Documentos Partilhados › **Racoes**
- `app/`: `index.html` (a app) e `platform.js` (o mesmo da app Encomendas).
- `dados/`: encomendas, clientes, produtos e definições (ficheiros JSON criados pela app).

Só entra quem tem acesso à pasta **Racoes**.

## O que o TI tem de fazer
Os ficheiros para o site estão na pasta **Racoes › site-TI** (esta pasta).

1. Publicar o repositório SalesVision (o mesmo do encomendas.montedopasto.pt) em **https://racoes.montedopasto.pt/**.
2. Substituir o `config.js` pelo `config.racoes.js` deste pacote, com o `clientId` e o `tenantId` preenchidos.
3. No registo da app no Microsoft Entra ID, acrescentar o URI de redirecionamento `https://racoes.montedopasto.pt/`
   (tipo SPA), ou criar um registo novo com as mesmas permissões: User.Read, Mail.ReadWrite, Mail.Send e Files.ReadWrite.All.
4. Na raiz do site, trocar o `icon.png` e o `manifest.webmanifest` pelos desta pasta e juntar `icon-512.png`
   e `icon-maskable-512.png` (ícone e nome "Rações" no ecrã principal do telemóvel).
5. Servir o `manifest.webmanifest` com `Content-Type: application/manifest+json`.

## Instalar no telemóvel
- **iPhone (Safari):** abrir o endereço → Partilhar → **Adicionar ao ecrã principal**.
- **Android (Chrome):** abrir o endereço → menu ⋮ → **Instalar app**.
