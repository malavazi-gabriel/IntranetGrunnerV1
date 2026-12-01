# Arquitetura

## Visão geral

A Intranet Grunner é uma solução cliente construída com SharePoint Framework. Ela é executada no navegador dentro do SharePoint Online e utiliza a identidade Microsoft 365 do usuário. O repositório analisado não contém backend próprio.

```mermaid
flowchart LR
    U[Colaborador no navegador] --> SPFX[Web parts SPFx]
    SPFX --> SPO[SharePoint Online]
    SPFX --> GRAPH[Microsoft Graph e Entra ID]
    SPFX --> ADMIN[admin.grunnertec.com.br]
    ADMIN --> CLICKUP[ClickUp]
    SPFX --> FORMS[Forms e formulários SharePoint]
    SPFX --> TEMPLATES[Templates Word no SharePoint]
    SPO --> LISTS[Listas e bibliotecas]
    LISTS --> PA[5 fluxos Power Automate]
    PA --> MAIL[Outlook compartilhado]
    PA --> APPROVALS[Approvals]
```

## Componentes implantáveis

| Web part | Identificador | Responsabilidade |
|---|---|---|
| `HomeGrunnerWebPart` | `6a418d3b-a153-479f-ada1-c113ff679dfe` | Home, notícias, engajamento, celebrações, eventos e chamados |
| `PoliticasGrunnerWebPart` | `076d85df-9a04-4af6-97cc-35cf923c58d2` | Políticas, SGQ, revisão, aprovação e documentos |
| `HistoriaGrunnerWebPart` | `c138e08d-5b9f-42de-a59d-f283c5ef84b4` | História institucional |
| `CentralAtalhosGrunnerWebPart` | `ea7d911e-2241-4676-a37f-e4f14c58d75e` | Links úteis e solicitações |
| `PainelAtivosGrunnerWebPart` | `008ad6e2-11b0-4604-9327-097db2c16440` | Inventário, transferências, termos e acessos de ativos |

Todos declaram suporte a SharePoint Web Part, Teams Personal App, Teams Tab e SharePoint Full Page. O uso efetivo em cada host precisa ser confirmado pelo responsável do ambiente.

## Camadas

### Apresentação

- React 17
- Fluent UI 8
- Sass
- Componentes de página concentrados em `src/webparts/*/components`

### Acesso a dados

- `SPHttpClient` para REST do SharePoint
- PnPjs no módulo de ativos
- `MSGraphClientV3` para Microsoft Graph
- `fetch` para o serviço administrativo de chamados

O módulo de ativos possui um serviço separado em `SharePointService.ts`. O tema sazonal da Home isola a consulta opcional em `SeasonalThemeService.ts`; as demais consultas da Home continuam nos componentes React. Essa diferença deve orientar a refatoração futura.

### Dados e documentos

- Listas SharePoint para conteúdo, acessos, interação e ativos
- Bibliotecas SharePoint para políticas, rascunhos e templates
- Cinco automações Power Automate para notícias, resumo, vencimentos, rascunhos e aprovação documental
- Histórico de versões do SharePoint para políticas e ativos
- Word gerado no navegador com Docxtemplater e PizZip
- Excel gerado no navegador com SheetJS

## Fluxos principais

### Home

O cabeçalho de boas-vindas é renderizado por `SeasonalHeader.tsx`, preservando os filhos e estilos originais de `HomeGrunner.tsx`. O componente mantém estado e revalidação próprios para o tema Natal, sem acoplar o carregamento à Home. `SeasonalThemeService.ts` lê `ConfiguracoesIntranet` via `SPHttpClient`, valida `TemaAtivo` e o intervalo inclusivo de dias em Brasília e retorna ao original diante de ausência, duplicação ou falha. A consulta ocorre na montagem, por foco/visibilidade e a cada cinco minutos, antecipada para a virada do dia. Animações CSS decorativas ficam em uma camada absoluta recortada, sem limitar o painel de notificações. Uma prévia de homologação exige simultaneamente `DEBUG` e bundles servidos do localhost. A lista é proposta e não foi provisionada por código; esquema, permissões, operação e testes estão em [SEASONAL-THEMES.md](SEASONAL-THEMES.md).

1. Identifica o usuário logado.
2. Verifica acesso de Marketing e Qualidade.
3. Consulta notícias e eventos no SharePoint.
4. Consulta celebrações no Microsoft Graph.
5. Consulta chamados no serviço externo.
6. Carrega curtidas e comentários.

Links de notícias enviados por e-mail usam `?env=Embedded&noticiaId=<ID>` (o direcionamento também funciona sem `env`). A Home lê um único ID inteiro positivo válido na montagem, aguarda a identificação de Marketing e a consulta de notícias, e procura o item inicialmente carregado. Se necessário, consulta somente esse ID pela REST do SharePoint, com os mesmos campos/anexos e o mesmo filtro de visibilidade: colaboradores recebem `Publicado` ou status nulo; Marketing mantém a regra existente. O contexto autenticado do `SPHttpClient` continua sujeito às permissões reais do SharePoint. IDs inválidos, respostas vazias, recusas de acesso e falhas da consulta individual encerram o direcionamento sem interromper a Home. Sem `noticiaId`, não há consulta individual nem navegação automática.

A notícia direcionada é mantida separada da lista paginada, sem ocupar o lugar do destaque nem interferir no contador de Carregar mais notícias. Quando está fora da página carregada, entra apenas na grade, conforme `Created`, preservando a ordem dos demais itens. A exibição elimina duplicações por ID. Novas consultas paginadas usam o item da resposta corrente ou revalidam o item individual quando ele continua fora da página; itens que deixam de estar disponíveis são removidos. Respostas paginadas antigas não sobrescrevem consultas mais recentes.

Após a atualização do DOM, referências no contêiner da Home e atributos `data-noticia-id` nos elementos existentes permitem alinhar o canvas do SharePoint e sua área interna de rolagem. Conteúdo editorial, inclusive só imagens, e YouTube expandem conforme as regras já existentes; texto com MP4 mantém a capa estática e o Play. MP4 sem conteúdo editorial abre o mesmo modal, em 00:00, depois de posicionar a publicação. O botão real da publicação é usado como origem de foco e restauração de rolagem, sem simular clique. O bloqueio de autoplay mantém os controles nativos disponíveis. Notícias sem conteúdo expansível recebem apenas rolagem, sem abrir automaticamente links externos.

O direcionamento passa por estados pendente/em processamento/concluído e acontece uma vez por montagem da Home, independentemente de curtidas, comentários, paginação ou fechamento do modal. Agendamentos de animação são cancelados e respostas tardias são ignoradas após a desmontagem. A navegação não depende do término das consultas de celebrações ou chamados. Não há alteração no Power Automate, estilos, versão do pacote ou comportamento de reprodução homologado.

Validação do direcionamento em 27/11/2026: TypeScript aprovado com `--noEmit --incremental false`; 20 grupos de testes com React/JSDOM, geometria, respostas SharePoint e mídia simuladas aprovados, incluindo `env=Embedded`, fallback por ID, filtros, paginação, concorrência, descarte e fechamento do modal na publicação. O ESLint de `HomeGrunner.tsx` manteve os mesmos 16 erros e 69 avisos anteriores; a comparação das ocorrências não encontrou novos erros. A reprodução, as permissões e a rolagem no canvas real do SharePoint ainda exigem homologação local com perfis reais, sem publicação nesta etapa.

As capas de notícias reconhecem MP4 pelo caminho da URL, inclusive com query string, e aceitam `VideoURL` como texto ou Hyperlink (`Url`) do SharePoint. O banner inicia a reprodução automática sem áudio e em loop somente quando visível, com a aba ativa, sem matéria expandida e sem preferência por movimento reduzido. Bloqueios de autoplay preservam a capa ou o frame estático disponível, sem rejeições de `play()` não tratadas.

No banner principal com MP4, os controles superiores permitem alternar o áudio sem reiniciar o vídeo e abrir um modal exclusivo com controles nativos. O modal usa fundo escuro e `object-fit: contain`, inicia sempre em `currentTime = 0` com tentativa de reprodução com áudio a cada abertura e pode fechar por X, ESC ou clique no fundo. A inicialização ocorre uma vez por abertura; entrar em tela cheia nativa mantém a reprodução atual. O player do modal é silenciado e pausado antes do fechamento; o banner mantém sua própria posição e retoma sem áudio apenas quando suas condições de reprodução permitem. Não há transferência de posição entre os players. O foco fica contido no diálogo e retorna ao botão de expansão. O gerenciamento de foco reutiliza `FocusTrapZone` da dependência Fluent UI já existente.

Enquanto o modal está aberto, os players de notícias ficam suspensos. Players MP4 preservam a posição sem retomar automaticamente; iframes do YouTube são temporariamente descarregados para interromper áudio sem introduzir uma API de controle externa e podem perder a posição. A tentativa de reprodução com áudio no modal trata bloqueios do navegador, mantendo o player disponível para acionamento manual. A reutilização do cache entre banner e modal depende do navegador e dos cabeçalhos do servidor.

Nos cards menores, uma capa existente evita a criação do vídeo e qualquer solicitação do MP4 até a abertura do modal ou da matéria. Sem capa, `IntersectionObserver` libera a prévia apenas na área visível: o vídeo solicita metadados, busca um frame próximo ao início e permanece pausado, com `preload="none"` após obter o frame. O botão Play abre o mesmo modal usado pelo banner principal, sempre em 00:00 com tentativa de reprodução com áudio, sem alterar o estado de expansão da matéria. O restante da capa continua abrindo o modal de imagem. O foco inicial e o retorno ao botão acionado usam `preventScroll`; a rolagem dos ancestrais do botão é preservada na abertura e restaurada no fechamento, com cancelamento da restauração pendente ao reabrir o modal ou desmontar a Home. Ler Matéria mantém a expansão e apresenta a capa ou, sem capa, uma prévia de vídeo silenciosa e pausada no cabeçalho, reutilizando `NewsVideoCover` e o carregamento sob demanda. Somente o modo de banner principal permite autoplay. Sem frame ou em caso de falha, permanece o fallback escuro existente. Sem `IntersectionObserver`, a prévia mantém esse fallback sem carregar antecipadamente.

A ação principal do destaque e dos cards usa a mesma regra: MP4 com conteúdo editorial relevante oferece Ler Matéria e expande somente o HTML original do Marketing, incluindo imagens, tabelas, links e mídias inseridas manualmente. O player automático de `VideoURL` não é montado para MP4 nessa área, nem seu contêiner com margem. MP4 sem conteúdo relevante oferece Assistir Vídeo e abre o modal existente sem expandir. A análise de conteúdo usa um template inerte e cache por item/HTML: ignora espaços, caracteres invisíveis, quebras e marcação vazia como `<p><br></p>`, mas reconhece imagens mesmo sem texto. A cópia analisada não altera o HTML original. O botão Abrir Link Original permanece nas matérias com conteúdo. Links externos sem vídeo mantêm sua ação atual, e YouTube conserva o player expandido. O direcionamento por `noticiaId` usa essa mesma identificação de conteúdo, sem expandir matérias vazias.

Durante a leitura do destaque, a imagem de capa fica visível ou, sem capa, uma prévia silenciosa do primeiro frame é carregada sob demanda. O vídeo original do banner permanece montado e pausado para preservar sua posição; a prévia estática reutiliza `NewsVideoCover` sem autoplay. Fechar a matéria retoma o comportamento do banner conforme suas condições de visibilidade. Cabeçalhos dos cards expandidos mantêm a mesma prioridade de capa/prévia estática.

Matérias expandidas com MP4, tanto no destaque quanto na grade, exibem Play centralizado no cabeçalho. A marcação, o SVG e a classe `newsPlayButton` são compartilhados com os cards menores; somente a camada do botão expandido usa `z-index: 3`, como filho direto do banner, acima da capa e do degradê. O clique chama o modal existente, iniciando em 00:00 e mantendo a matéria expandida e a rolagem ao fechar. O botão não aparece no destaque fechado nem em matérias com YouTube ou sem MP4. O conteúdo editorial continua sem player MP4 automático. Não houve alteração no SCSS ou no comportamento dos cards menores.

A transferência mínima depende do navegador, da organização do MP4 e do suporte do servidor a requisições parciais; `preload` é uma indicação e não garante um limite de bytes. Observers, listeners, temporizadores e fontes dos vídeos são liberados no descarte dos componentes. Links usuais do YouTube são convertidos para embed, sem autoplay. Restrições internas de um iframe externo nem sempre disparam `onError` e precisam ser verificadas no SharePoint. A impressão omite capas ausentes ou que falhem ao carregar.

Validação local em 26/11/2026: TypeScript 5.8.3 com `--noEmit --incremental false` aprovado; cenários de conteúdo, ações, preservação editorial e prévia pausada verificados com React/JSDOM e eventos de mídia simulados. O Node disponível é `24.22.3`, fora da faixa 22 exigida pelo projeto, e `npm` não está no PATH. A etapa `heft test --clean --production` do script de build foi chamada pelo executável local via Node: Sass e TypeScript concluíram, mas o build falhou com 60 erros de lint e 9 erros Webpack de módulos SCSS ausentes. Os erros de lint da Home apontam para linhas já existentes no código original; os demais estão em arquivos não alterados. As falhas de lint/Sass são da mesma natureza das descritas em [DEVELOPMENT.md](DEVELOPMENT.md). O empacotamento não foi executado após a falha. Não houve alteração de dependências, Node global, SCSS ou configuração de build. A reprodução real e a aparência final ainda precisam ser verificadas no SharePoint.

### Documento do SGQ

1. Usuário escolhe o tipo de documento.
2. Formulário baixa um template Word do SharePoint.
3. O navegador preenche o template.
4. O arquivo é enviado para `RascunhosSGQ`.
5. Metadados e aprovadores são gerenciados na tela da Qualidade.
6. O documento aprovado segue o processo operacional definido pela Qualidade.

O passo 6 não está totalmente comprovado no repositório e deve ser validado com a área de Qualidade.

### Ativos

1. Usuário é classificado como TI, visualizador ou colaborador.
2. Ativos são consultados na lista `Ativos de TI`.
3. TI pode cadastrar, editar e transferir itens.
4. O sistema gera códigos sequenciais por tipo.
5. Termos Word podem ser gerados no navegador.
6. O histórico usa o versionamento da lista.

## Decisões e riscos arquiteturais

- A plataforma Microsoft 365 reduz infraestrutura própria e centraliza identidade.
- O código depende de nomes e caminhos fixos do tenant.
- O backend dos chamados é um sistema separado e precisa de documentação própria.
- Componentes grandes aumentam custo de manutenção e teste.
- Alterar um nome interno de coluna SharePoint pode quebrar o sistema sem erro de compilação.
- O build de produção atual falha e deve ser corrigido antes de uma liberação.

## Evolução recomendada

1. Criar serviços separados para Home, políticas e chamados.
2. Remover endereços e e-mails individuais do código e centralizar configuração.
3. Versionar o provisionamento de listas, bibliotecas, colunas e grupos.
4. Adicionar testes de unidade e contrato.
5. Adicionar telemetria e correlação de erros.
6. Documentar e testar recuperação do ambiente.
