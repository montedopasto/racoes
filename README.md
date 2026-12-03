# Rações · Monte do Pasto

Aplicação independente baseada no arranque de montedopasto/encomendas. Este repositório não contém dados comerciais nem credenciais.

## Publicação
GitHub Pages: ramo `main`, pasta `/` (os ficheiros de `public/` locais são publicados na raiz). Domínio: `racoes.montedopasto.pt`. HTTPS obrigatório.

## Configuração
`config.js` deriva de Racoes/site-TI/config.racoes.js. Tenant e cliente são os mesmos da instalação Encomendas; dados e aplicação são exclusivos de Racoes. É necessário acrescentar `https://racoes.montedopasto.pt/` aos redirect URIs **SPA** do registo existente, preservando todos os URIs atuais.

Permissões delegadas utilizadas pela plataforma: User.Read, Mail.ReadWrite, Mail.Send, Files.ReadWrite.All. Não usa client secret.

## Aplicação
`index.html` carrega a versão atual de Racoes/app no SharePoint após autenticação. `app.html` e `platform.js` são a cópia de arranque fornecida em 30/11/2026, exclusiva de rações. Manifest e ícones são os originais de Racoes/site-TI.

## Permissões SharePoint
A auditoria de 03/12/2026 revelou permissões de escrita para Visitantes e diversas contas em Racoes/app. Restringir a escrita do código aos responsáveis autorizados; os utilizadores da aplicação precisam apenas de leitura nessa pasta. A lista admins em config.js não substitui as permissões SharePoint.

## Validação pendente de infraestrutura
Criar CNAME DNS `racoes` para `montedopasto.github.io`, ativar Pages e verificar certificado, HTTPS e Content-Type application/manifest+json. Validar entrada Microsoft e acesso aos dados com uma conta autorizada; não criar encomendas reais para testes.
