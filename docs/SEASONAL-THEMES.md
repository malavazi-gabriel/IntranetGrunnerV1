# Temas sazonais da Home

O tema Natal é opcional e decora o cabeçalho de boas-vindas da Home, incluindo o avatar do colaborador e a saudação abaixo da data. O menu lateral mantém sua logo original, sem gorro. O código não cria listas, itens nem permissões. A configuração abaixo deve ser preparada manualmente pela TI; sua existência no tenant não foi confirmada nesta implementação.

## Lista e colunas

Antes de criar a lista, confira em **Conteúdo do site** se `ConfiguracoesIntranet` já existe. Não foi encontrada outra estrutura reutilizável no repositório. Caso a lista exista, confirme seu contrato e suas permissões antes de reutilizá-la.

No mesmo site da Home (`/sites/IntranetGrunner`), use **Novo → Lista → Lista em branco**, com o nome exato `ConfiguracoesIntranet`. Não é necessário adicionar um link à navegação.

| Nome interno | Tipo | Configuração |
|---|---|---|
| `Title` | Uma linha de texto | Coluna padrão de título; obrigatória. Um único item por tema. Recomenda-se valores exclusivos. |
| `TemaAtivo` | Sim/Não | Padrão Não. |
| `DataInicio` | Data e hora | **Somente data**, obrigatória, sem valor padrão. |
| `DataFim` | Data e hora | **Somente data**, obrigatória, sem valor padrão. |

Crie as novas colunas inicialmente com os nomes ASCII acima, sem espaços ou acentos, para preservar os nomes internos consultados pela REST. Os títulos exibidos podem ser ajustados posteriormente. Não use colunas de texto para datas ou para Sim/Não.

Cadastre somente um item inicial:

| Title | TemaAtivo | DataInicio | DataFim |
|---|---|---|---|
| Natal | Sim | 01/12/2026 | 25/12/2026 |

As duas datas representam dias de calendário. O código preserva o dia das colunas **Somente data** e compara com o dia atual em `America/Sao_Paulo`, independentemente do fuso do dispositivo. O último dia está incluído: esse exemplo termina em **26/12/2026 às 00:00 de Brasília**. Confirme na homologação que as datas salvas e retornadas pelo site correspondem aos dias informados; não altere o fuso global do site para testar o tema.

## Permissões e operação pela TI

Em **Configurações da lista → Permissões desta lista**, revise a herança. Se os colaboradores herdarem edição, interrompa a herança **somente desta lista** e ajuste os grupos existentes: colaboradores com **Leitura**, TI com **Colaboração** para editar itens, proprietários com **Controle Total**. Remova concessões de edição mais amplas nessa lista e confira as permissões efetivas. Não altere as permissões do site ou de outras listas.

Para ativar, mantenha `Title = Natal`, marque `TemaAtivo = Sim` e informe um intervalo válido contendo o dia desejado. Para desativar, marque **Não**. Para mudar a temporada, edite as datas do mesmo item. A alteração não exige outro pacote ou publicação depois que esta funcionalidade estiver implantada pelo processo normal de homologação.

Lista ausente, acesso negado, item ausente ou duplicado, campos inválidos, datas invertidas, período encerrado ou falha de rede mantêm/restauram o cabeçalho original. Não há datas de produção fixadas como fallback. Um item `Natal` desativado também remove todos os elementos decorativos do DOM.

Referências de administração: [criação de listas](https://support.microsoft.com/en-us/sharepoint/lists/data-and-lists/create-a-list) e [permissões de listas](https://support.microsoft.com/en-us/sharepoint/lists/sharepoint-sharing-and-permissions/customize-permissions-for-a-sharepoint-list-or-library).

## Consulta e revalidação

`SeasonalThemeService.ts` faz somente uma leitura autenticada com `SPHttpClient` no site atual, selecionando os quatro campos e no máximo dois itens `Title eq 'Natal'` para detectar duplicação. Não lê usuários nem altera dados.

`SeasonalHeader.tsx` mantém estado próprio e consulta na montagem, ao receber foco, ao voltar a uma aba visível e a cada cinco minutos enquanto a aba estiver visível. O próximo agendamento é antecipado para a virada do dia em Brasília. Uma requisição em andamento não é duplicada; o limite de espera é dez segundos. Falha/timeout descarta a configuração anterior e retorna ao original. Consultas e agendamentos são cancelados na desmontagem. A consulta não bloqueia nem depende de notícias, chamados, Graph ou notificações.

Uma mudança manual normalmente aparece em até cinco minutos na aba visível, ou na próxima revalidação por foco. Abas suspensas pelo navegador são reavaliadas quando voltam a ficar visíveis. O cálculo depende do relógio do dispositivo estar correto.

## Prévia restrita ao desenvolvimento

Use o servidor local já previsto no projeto, com as dependências instaladas, sem executar o script `build` (que gera produção):

```powershell
npm start
```

Se o executável npm não estiver disponível no PATH, o mesmo comando de desenvolvimento pode ser iniciado diretamente:

```powershell
node node_modules/@rushstack/heft/bin/heft start --clean
```

No Workbench hospedado aberto pelo servidor local, acrescente o parâmetro:

```text
https://grunnerteccombr.sharepoint.com/sites/IntranetGrunner/_layouts/workbench.aspx?grunnerThemePreview=Natal
```

Adicione a web part Home Grunner ao Workbench, se necessário. Caso existam outros parâmetros, preserve-os e use `&grunnerThemePreview=Natal`. Na homologação em uma página SharePoint com manifests locais, preserve também `env=Embedded`, `debug=true`, `noredir=true` e o `debugManifestsFile` usado pelo servidor local; acrescente apenas o parâmetro de prévia. Não altere ou publique a página de produção para esse teste.

`grunnerThemePreview=Natal` força a prévia sem depender da lista, das datas ou da rede. `grunnerThemePreview=Original` força o original, permitindo comparação. Recarregue após trocar o parâmetro. Remova-o para testar a consulta real.

A prévia só funciona quando **ambas** as condições são verdadeiras: `DEBUG` definido pelo toolchain SPFx e `context.isServedFromLocalhost === true`. O parâmetro sozinho não ativa nem desativa o tema no pacote de produção. Nenhum controle administrativo foi adicionado à interface.

## Decoração e extensão futura

As luzes e a neve usam elementos React memorizados, com parâmetros determinísticos. O registro de renderizadores e o tipo de tema separam a decoração da consulta; apenas `Natal` está implementado. Outros temas exigirão uma implementação futura e a definição explícita de sua seleção/prioridade.

Há 18 luzes e 24 flocos no desktop, reduzidos visualmente a 12/16 no tablet e 10/12 no celular. A neve varia tamanho, transparência, deslocamento e duração (7 a 17,5 segundos); as luzes pulsam em 4 a 6,4 segundos. A neve e a pulsação usam animações CSS de `transform`/`opacity`; brilho e sombras permanecem estáticos. Nenhum timer JavaScript movimenta flocos.

### Varal curvo e interação

O componente interno `ChristmasLightString`, em `SeasonalHeader.tsx`, desenha o cordão em SVG e reutiliza as lâmpadas HTML, com as mesmas dimensões de 7 × 11 px, formato, quatro cores, brilho e pulsação. A curva de repouso tem extremidades na mesma altura e uma queda central de 5 px. As lâmpadas são posicionadas sobre a própria geometria do caminho; invólucros absolutos recebem translação e pequenas inclinações, limitadas a 7 graus.

A interação funciona somente com mouse, em telas acima de 850 px que indiquem ponteiro preciso e suporte a hover. Movimentos a menos de 38 px do cordão registram impulsos distribuídos suavemente em uma vizinhança horizontal de até 125 px. A região foi ampliada discretamente para facilitar passagens naturais do cursor. Cada deslocamento é registrado uma única vez; eventos na mesma posição não adicionam impulso nem iniciam outro ciclo. Não há força nova enquanto o cursor permanece parado.

Uma mola amortecida retorna cada ponto à posição de repouso. As duas extremidades permanecem fixas e os deslocamentos são limitados a **7 px**, com limites adicionais de força e velocidade. O caminho usa 48 segmentos curtos, com junções arredondadas e interpolação linear para posicionar as lâmpadas, evitando ultrapassar o limite entre pontos. O tempo integrado por frame é limitado e subdividido em passos pequenos para evitar saltos ou instabilidade quando o navegador atrasa um frame.

A calibração atual busca deslocamentos de **4 a 6 px em passagens horizontais usuais próximas ao cordão**. A amplitude varia naturalmente com a velocidade, a proximidade e a distância das extremidades fixas. O impulso é proporcional ao deslocamento real entre eventos: `(dy + 0,26 × dx) × 10`. O tempo entre eventos limita os picos (1350 × intervalo, com intervalo limitado a 80 ms); saltos após pausas superiores a 150 ms são descartados.

Cada ponto do cordão possui uma reserva limitada de impulso recebido, em um array fixo. O deslocamento de entrada é distribuído ao redor do ponto médio do percurso e essa reserva é transferida gradualmente à velocidade da mola, com decaimento exponencial de 45 ms, calculado nos pequenos passos da simulação. O limite da reserva é 120 por ponto. Isso conserva o impulso de movimentos equivalentes recebidos com frequências diferentes, sem reaplicar uma força constante a cada frame ou aumentar a reserva com o cursor parado. Afastar o cursor, rolar, ocultar a página ou alterar a preferência de movimento descarta a entrada pendente; a saída da região preserva apenas a inércia que já foi transferida ao cordão.

A força de retorno é 150, com amortecimento de 24 e teto de velocidade de 45 px/s. A contribuição da velocidade à inclinação é 0,12; o teto angular de 7 graus permanece independente do limite de translação de 7 px. As atualizações continuam fora do estado React, com arrays de tamanho fixo e sem medição de layout durante os frames. A reserva recebida também participa do critério de repouso e é zerada quando o ciclo termina.

Há somente um `requestAnimationFrame` pendente durante o movimento. Os cálculos usam arrays locais ao efeito; apenas o atributo `d` do SVG e as transformações dos invólucros das lâmpadas são atualizados. Não há atualização de estado React por frame. Ao atingir repouso, o ciclo termina e as coordenadas são normalizadas para a curva original. Ao afastar o cursor, apenas o movimento residual amortecido continua até parar.

`ResizeObserver` e eventos de redimensionamento recalculam a geometria sem mudar o tamanho do cabeçalho. As medidas ficam em cache, atualizadas também na entrada do ponteiro e na rolagem; não são consultadas durante os frames da simulação. Em rolagens, amostras anteriores do ponteiro são descartadas. Ocultar a página ou ativar movimento reduzido cancela o ciclo e restaura o repouso, sem reproduzir impulsos antigos quando a página volta. A desmontagem do tema cancela o frame, desconecta o observador e remove os listeners.

No celular/tablet, o varal permanece curvo e decorativo, sem interação por toque e sem interferir nos gestos. Os eventos de mouse são observados no cabeçalho com listeners passivos; não há captura de ponteiro, bloqueio de eventos ou interceptação de cliques. O SVG e as lâmpadas continuam dentro da camada com `pointer-events: none`.

Somente a camada absoluta das luzes/neve possui `overflow: hidden`, bordas arredondadas e `pointer-events: none`. O próprio cabeçalho conserva seu overflow livre para as notificações. O gorro é renderizado junto ao avatar, fora da camada recortada, e a mensagem dourada participa do bloco de saudação, logo abaixo da data. O painel de notificações permanece acima da decoração e pode ultrapassar o cabeçalho.

Com `prefers-reduced-motion: reduce`, a neve fica oculta e as luzes estáticas. Os elementos puramente decorativos estão ocultos das tecnologias assistivas; a saudação natalina permanece legível. Quando o tema está inativo, nenhum elemento decorativo é renderizado.

### Gorro do avatar e mensagem no bloco de saudação

O gorro é um SVG inline estático, com tecido vermelho, faixa branca e pompom branco, inclinado 12 graus para a esquerda. O desenho aprovado em 01/12/2026 foi reutilizado integralmente no componente `ChristmasAvatarHat`, sem mudar caminhos, gradientes ou cores. A largura nominal é 94% do quadro circular do avatar. Não há novo arquivo de imagem ou requisição para carregar o gorro.

A faixa usa um arco de raio 53,2 nas coordenadas do SVG, proporcional ao círculo do avatar. Seu centro e o pivô de rotação coincidem com o centro da foto. O `viewBox` é `0 -38 100 60`, com `top: -32.72%`, `left: 3%` e `transform-origin: 50% 146.67%`. O pivô fica abaixo da área desenhada, alinhado ao centro do avatar. Os gradientes e o filtro continuam locais ao SVG, com identificadores estáveis por instância. A foto é posicionada à frente da decoração (`z-index: 1` contra `0`), protegendo o rosto de qualquer recorte de foto.

`HomeGrunner.tsx` fornece dois destinos por referência para `SeasonalHeader.tsx`: `avatarDecorationTarget`, no quadro relativo da foto, e `greetingTarget`, após a data. O mesmo estado `theme` cria os dois conteúdos por `createPortal`. A logo lateral voltou a ser uma imagem direta, sem suporte ou destino de decoração. Não há estado adicional de tema na Home, nova consulta SharePoint, contexto global ou leitura separada dos parâmetros da URL.

Ativação manual, datas de Brasília, revalidação, falhas e prévias locais controlam luzes/neve, gorro e mensagem juntos. Os portais só existem com `theme === 'Natal'` e são removidos ao voltar ao original ou desmontar a Home. O destino vazio da mensagem usa `:empty { display: none; }`, evitando uma linha em branco fora do período. Destinos ausentes não interrompem o cabeçalho.

`HeaderProfileAvatar` usa a foto do usuário autenticado no endpoint SharePoint já existente, com o e-mail codificado na URL. Se a imagem falhar, um SVG local acessível substitui a foto sem alterar seu tamanho: 85 × 85 px, mais a borda original de 3 px (91 × 91 px externos). A falha é associada à URL para impedir repetição de carregamento e permitir outra foto quando o usuário/URL muda. O avatar genérico retornado normalmente pelo SharePoint também recebe o gorro. Esse tratamento de ausência de foto funciona o ano todo e não realiza consultas de perfil adicionais.

A mensagem segue a ordem Olá → boas-vindas → data → Feliz Natal e Boas Festas. Usa dourado discreto, fonte de 13 px (12 px no móvel), estrela SVG decorativa e espaçamento de 6 px abaixo da data. `dateStack` mantém o conjunto data/mensagem alinhado à esquerda; no móvel, o conjunto conserva a centralização anterior da data, com a mensagem alinhada à sua borda esquerda. O antigo texto centralizado no rodapé do cabeçalho foi removido.

Somente no Natal, 24 px de espaço superior no quadro do avatar acomodam o gorro abaixo das luzes. O padding inferior é compensado para 23 px no desktop e 16 px no móvel. O acréscimo medido na altura foi de 12 px no desktop e 39 px até 850 px de largura. Fora do tema, o espaço extra desaparece e o cabeçalho com foto válida mantém as medidas originais. O menu lateral conserva suas dimensões, alinhamentos e controles. O gorro permanece sem interação (`pointer-events: none`, `aria-hidden="true"`, `focusable="false"`), sem timers ou ciclos de animação adicionais.

## Validações locais e limites

Em 30/11/2026 foram validados:

- TypeScript do projeto com `--noEmit --incremental false` e compilação isolada do SCSS com o Sass já instalado, incluindo geração dos tipos de estilo ignorados pelo Git.
- ESLint dos dois novos módulos sem erros ou avisos; a Home mantém os 16 erros e 69 avisos preexistentes, sem novas ocorrências.
- Testes React/JSDOM com REST, relógio e timers simulados: datas e limites de Brasília, configuração válida/inválida, ausência/duplicação, 403/404, falha de rede, timeout, cancelamento, refresh, virada de dia, memoização e proteção da prévia.
- Comparação no Chrome headless entre o cabeçalho anterior do Git, o novo original e o tema ativo em larguras de 320, 390, 768, 850, 1024, 1280 e 1440 px: mesmas dimensões, posições do conteúdo, margens, padding e fundo. Mensagem sem colisão com data/logos; painel de notificações clicável fora do cabeçalho.
- Movimento real da neve no navegador, durações variadas, recorte, ausência de interceptação de cliques e preferência por movimento reduzido.
- Treze grupos de testes aprovados. Na amostra local de animação contínua, o navegador registrou zero recálculos de layout e menos de um milissegundo de execução de JavaScript; não há script periódico por floco.

Após a melhoria do varal, foram aprovados **25 grupos de testes**, incluindo a regressão acima e os seguintes cenários adicionais:

- Curva de repouso, extremidades fixas, influência localizada, lâmpadas acompanhando o caminho e inclinação limitada.
- Cursor parado sem aplicar novos impulsos ou reiniciar o ciclo. No cenário controlado de um impulso, a simulação encerrou em 27 frames e retornou exatamente ao repouso.
- Movimentos rápidos e intervalos de frame entre 4 e 250 ms: maior deslocamento observado de 2,782 px e maior variação entre frames de 0,635 px, abaixo do limite de 7 px. O código mantém o limite explícito independentemente desses valores observados.
- Afastamento do cursor, aba oculta, alteração de movimento reduzido, ponteiro de toque, resize, desmontagem e desativação pela configuração, sem frames residuais ou listeners de mídia pendentes.
- Mouse real no Chrome headless, retorno ao repouso e contagem de `requestAnimationFrame` estável após a parada; gestos de toque e movimento reduzido sem iniciar a interação.
- Aparência computada das lâmpadas: dimensões, bordas, cores, brilho e durações de pulsação preservados. Conferência visual desktop/mobile e posicionamento das lâmpadas na curva.
- Nova comparação nas sete larguras anteriores, mantendo dimensões, posições e conteúdo do cabeçalho, neve, saudação natalina e painel de notificações clicável. Sem erros ou rejeições não tratadas no navegador.
- TypeScript e SCSS aprovados; ESLint de `SeasonalHeader.tsx` sem erros ou avisos. Os demais arquivos de código não foram alterados nesta melhoria.

Para conferir manualmente, use a prévia local `grunnerThemePreview=Natal` já documentada: movimente o mouse perto do topo, faça passagens rápidas, pare o cursor e depois afaste-o. O movimento deve ser discreto e localizado, com as pontas fixas. Teste também redimensionar a janela, abrir as notificações, alternar abas e habilitar movimento reduzido no sistema/navegador. No celular, confira o varal estático em sua curva, a pulsação permitida e a rolagem normal por toque. A neve e a mensagem natalina mantêm seus comportamentos anteriores.

O SVG precisa redesenhar o caminho enquanto existe interação; o custo é restrito ao pequeno cordão e às transformações das lâmpadas. Em repouso, somente as animações CSS já existentes continuam, sem processamento JavaScript periódico do varal. A fluidez em dispositivos físicos e no canvas real do SharePoint permanece parte da homologação local.

Após a inclusão do gorro, foram aprovados **33 grupos de testes**, incluindo a regressão do tema e do varal, mais os cenários de portal e navegação lateral:

- Comparação com o código e SCSS anteriores à inclusão do gorro em 14 combinações: larguras de 320, 390, 768, 850, 1024, 1280 e 1440 px, com menu expandido e recolhido. Posições e dimensões da logo, título, botões, grupos, links e cabeçalho idênticas, com o tema ativo e inativo.
- Retângulo do SVG dentro dos limites do menu em todas as combinações, inclusive recolhido; conferência visual desktop e móvel com a logo original do repositório.
- Cliques reais de recolher/expandir, abrir/fechar no móvel e notificações funcionando, sem perder o portal ou interceptar os controles.
- Prévia `Natal` fora do período sem consultar a lista; prévia `Original` sem SVG. Consulta normal única para ativar simultaneamente cabeçalho e gorro, sem consultas por recolher/expandir o menu ou renderizar a decoração.
- Remoção do gorro por desativação manual, período futuro/encerrado, falha/ausência/duplicação da configuração e desmontagem. O primeiro instante fora do período em Brasília também remove o portal nos testes de relógio simulado.
- Nenhum ciclo de animação JavaScript adicional para o gorro; interação do varal, pulsação, neve e redução de movimento mantidas. Nenhum erro ou rejeição não tratada no navegador.
- TypeScript do projeto e compilação SCSS aprovados. ESLint de `SeasonalHeader.tsx` sem erros/avisos; `HomeGrunner.tsx` mantém os mesmos 16 erros e 69 avisos anteriores, sem novas ocorrências além da atualização da contagem de linhas do aviso já existente.

Para conferir o gorro manualmente, use a mesma prévia `grunnerThemePreview=Natal`: veja a logo no menu expandido, recolha/expanda pelo botão existente e, no celular, abra/feche o menu. O gorro deve permanecer proporcional e sem cortes. Compare com `grunnerThemePreview=Original`, recarregando entre prévias, e confirme também os controles, a neve, a mensagem e o varal. A mudança no controle SharePoint deve remover/restaurar as duas decorações na próxima revalidação já prevista.

Após o refinamento visual, foram aprovados **37 grupos de testes**, incluindo os cenários anteriores e a comparação de trajetórias idênticas antes/depois. Em cordão de 1020 px, eventos a 60 Hz e percurso horizontal entre 20% e 80% da largura, próximo ao fio, os picos foram:

| Velocidade do cursor | Antes | Após o refinamento |
|---|---|---|
| 300 px/s | 2,037 px | 4,487 px |
| 450 px/s | 2,711 px | 5,851 px |
| 600 px/s | 3,183 px | 5,741 px |

Os cenários retornaram exatamente à curva original e encerraram o ciclo em aproximadamente 0,68 a 0,72 segundo após o fim do movimento. Também foram verificadas taxas simuladas de 30 e 120 Hz, sentidos opostos e larguras de cordão de 645 e 1800 px; as inclinações permaneceram dentro de 7 graus e os deslocamentos dentro de 7 px. Eventos repetidos na mesma posição não geraram novos impulsos ou frames em repouso.

No Chrome, uma trajetória de eventos de ponteiro a 450 px/s, sincronizada com os frames reais do navegador, atingiu 5,880 px e terminou sem frames pendentes. Foram preservados os testes de mouse, toque, movimento reduzido, suspensão da aba, desmontagem e desativação pela configuração. O cenário de movimentos rápidos alternados com intervalos de frame entre 4 e 250 ms atingiu 2,682 px, com maior variação por frame de 0,500 px. A regressão também conferiu neve, mensagem, pulsação, cores, notificações e controle do tema, sem erros não tratados.

O gorro ampliado teve largura e altura 25% maiores, mantendo o mesmo SVG, cores e inclinação. A nova comparação nas 14 combinações de largura/estado do menu confirmou ausência de cortes e as mesmas posições e dimensões da logo, título, botões, links e cabeçalho. Conferência visual realizada nos menus expandido, recolhido e móvel. TypeScript, compilação SCSS e ESLint de `SeasonalHeader.tsx` aprovados; somente esse componente, o SCSS e este documento foram alterados nesta etapa.

Para homologar o refinamento, use a prévia local `grunnerThemePreview=Natal`, movimente o mouse horizontalmente perto do fio e confira o retorno ao afastar ou parar o cursor. Verifique também o gorro maior no menu recolhido e no celular. A percepção depende do percurso, da velocidade e do dispositivo; as medições acima documentam os cenários de calibração reproduzíveis.

### Normalização da entrada e volume do gorro

Na revisão seguinte, foram aprovados **38 grupos de testes**, incluindo a regressão das funcionalidades e uma matriz de eventos e frames agendados independentemente. A mesma trajetória percorreu de 20% a 80% de um cordão de 1020 px, a 450 px/s e próximo ao fio, com animação a 60 Hz:

| Eventos do mouse por segundo | Antes da normalização | Depois da normalização |
|---|---|---|
| 20 | 1,957 px | 5,765 px |
| 30 | 2,989 px | 5,756 px |
| 60 | 5,855 px | 5,747 px |
| 120 | 5,855 px | 5,745 px |

As frequências de entrada foram cruzadas com taxas **simuladas** de atualização de 30, 60, 120 e 144 Hz (16 combinações). Os picos ficaram entre 5,734 e 5,772 px: variação total de 0,038 px. Também foram validadas velocidades de 300 e 600 px/s, larguras de 645 e 1800 px, sentidos opostos, eventos estacionários e movimentos rápidos com intervalos de frame entre 4 e 250 ms. Os limites de 7 px e 7 graus foram preservados, assim como as pontas fixas e o retorno exato à curva original, sem frames pendentes.

No Chrome, os movimentos nativos de mouse enviados sem sincronização com os frames atingiram 4,348 px; a trajetória sincronizada a 450 px/s atingiu 5,759 px. Ambos os testes encerraram o ciclo em repouso. Na comparação a 60 Hz, o incremento máximo de rotação entre frames foi de 1,085 grau a 20 eventos/s; a matriz de atualização também conferiu a continuidade angular. As taxas de monitor foram exercitadas na simulação, sem alterar configurações de monitores físicos.

O gorro refinado manteve sua ocupação externa e a inclinação, com faixa branca mais curva e encorpada, pompom mais aparente e sombreamento suave. As 14 combinações de largura/estado do menu confirmaram ausência de cortes e as mesmas posições e dimensões da logo, título, botões, links e cabeçalho. Conferência visual realizada nas versões expandida, recolhida e móvel. Os testes também preservaram neve, mensagem, pulsação, cores, notificações, gestos de toque, movimento reduzido, suspensão da aba, configuração e prévias; não houve erros não tratados no navegador.

TypeScript do projeto, SCSS e ESLint de `SeasonalHeader.tsx` aprovados. Somente `SeasonalHeader.tsx`, `HomeGrunner.module.scss` e este documento foram alterados nesta etapa. A homologação deve incluir movimentos livres do mouse perto do fio, com passagens curtas/longas, mudanças de sentido, pausas e afastamento, além dos estados do menu e da preferência por movimento reduzido.

### Revisão estética do gorro — 01/12/2026

O redesenho foi conferido visualmente em tamanho real e em capturas ampliadas em 4×, com a mesma logo, viewport, densidade e enquadramento nas duas versões. Houve uma segunda passagem visual para suavizar o recorte do pompom e substituir um brilho em forma de traço por um reflexo difuso. A física, a animação das luzes, a neve e a lógica de configuração não foram modificadas.

As capturas usam `grunnerThemePreview=Natal` em uma prévia React local isolada, com JSX/SCSS reais e os assets originais do repositório. Não são capturas do Workbench: a sessão de inspeção do navegador existente expirou. A comparação local preserva o código anterior desta etapa, permitindo avaliar o redesenho sem depender de uma imagem antiga ou de recursos de produção.

- [Comparação visual completa](../artifacts/seasonal-hat-review-2026-12-01/comparacao.html)
- [Antes — expandido, 4×](../artifacts/seasonal-hat-review-2026-12-01/antes-expandido-4x.png) / [Redesenho — expandido, 4×](../artifacts/seasonal-hat-review-2026-12-01/depois-expandido-4x.png)
- [Antes — recolhido, 4×](../artifacts/seasonal-hat-review-2026-12-01/antes-recolhido-4x.png) / [Redesenho — recolhido, 4×](../artifacts/seasonal-hat-review-2026-12-01/depois-recolhido-4x.png)
- [Antes — contexto real](../artifacts/seasonal-hat-review-2026-12-01/antes-contexto.png) / [Redesenho — contexto real](../artifacts/seasonal-hat-review-2026-12-01/depois-contexto.png)

A geometria da logo, título, botões, links e cabeçalho foi comparada com a versão anterior nas 14 combinações de largura/estado do menu, sem alterações de posição ou dimensões. O SVG permaneceu dentro do menu, inclusive recolhido. Os 38 grupos de regressão, TypeScript, compilação SCSS e ESLint do componente passaram. A comparação das trajetórias confirmou os mesmos resultados de física antes/depois deste redesenho. Os testes técnicos e a inspeção estética têm papéis separados: o redesenho está preparado para avaliação visual do responsável, sem considerar a estética homologada apenas pelo sucesso dos testes.

### Gorro no avatar e saudação após a data — 01/12/2026

O gorro aprovado foi transferido da logo lateral para a foto do usuário autenticado. Os caminhos, gradientes e cores do SVG foram mantidos. O menu voltou à imagem direta original e não recebe mais decoração. A mensagem deixou o rodapé absoluto e passou a ocupar seu destino após a data, com estrela SVG discreta.

Foram aprovados **30 grupos de regressão**, incluindo as matrizes de física/frequência existentes e os casos atualizados de composição. A física apresentou os mesmos resultados antes/depois. Também passaram TypeScript do projeto, SCSS e ESLint de `SeasonalHeader.tsx`. A Home mantém os 16 erros e 69 avisos preexistentes do ESLint, sem novas ocorrências.

- Sete larguras de 320 a 1440 px: avatar com as mesmas dimensões, gorro sem cortes e abaixo das lâmpadas, texto na ordem solicitada e alinhado à esquerda da data.
- Tema desativado: geometria original do cabeçalho com foto válida preservada. Menu expandido/recolhido: 14 combinações sem alterações nas posições, dimensões ou navegação, sempre sem gorro na logo.
- Foto indisponível: placeholder acessível sem mudança de layout, sem repetição de requisições e com gorro preservado. Troca de usuário/URL recupera a foto normalmente; e-mail com `+` e `@` é codificado corretamente.
- Configuração: uma consulta controla todas as decorações, e desativação/erro/período removem os portais da foto e da saudação junto com o tema. Prévia local sem consultas ao SharePoint.
- Notificações clicáveis, menu móvel, gestos, preferência por movimento reduzido, neve, pulsação, retorno do varal ao repouso e ausência de erros não tratados conferidos no navegador.

| Largura | Altura anterior | Altura no Natal | Acréscimo |
|---|---|---|---|
| 1440 px | 188 px | 200 px | 12 px |
| 768 px | 330 px | 369 px | 39 px |
| 390 px | 351 px | 390 px | 39 px |

As capturas usam retrato ilustrativo e o avatar alternativo, sem acessar fotos reais de colaboradores:

- [Revisão visual completa](../artifacts/christmas-avatar-review-2026-12-01/revisao-visual.html)
- [Prévia local interativa](../artifacts/christmas-avatar-review-2026-12-01/previa.html): alterna desktop/tablet/celular, Natal/Original e foto indisponível. Usa os componentes reais com dados simulados e operações de negócio bloqueadas. Pode ser aberta como arquivo local ou pelo servidor de desenvolvimento em `https://localhost:4321/artifacts/christmas-avatar-review-2026-12-01/previa.html`.
- [Cabeçalho desktop](../artifacts/christmas-avatar-review-2026-12-01/cabecalho-desktop.png), [tablet](../artifacts/christmas-avatar-review-2026-12-01/cabecalho-tablet.png) e [mobile](../artifacts/christmas-avatar-review-2026-12-01/cabecalho-mobile.png).
- [Avatar desktop ampliado em 4×](../artifacts/christmas-avatar-review-2026-12-01/avatar-desktop-4x.png), [mobile ampliado](../artifacts/christmas-avatar-review-2026-12-01/avatar-mobile-4x.png) e [avatar sem foto ampliado](../artifacts/christmas-avatar-review-2026-12-01/avatar-sem-foto-4x.png).
- [Contexto com a logo lateral restaurada](../artifacts/christmas-avatar-review-2026-12-01/contexto-desktop.png) e [cabeçalho sem foto](../artifacts/christmas-avatar-review-2026-12-01/cabecalho-sem-foto.png).

A prévia interativa foi verificada no Chrome, incluindo troca de largura, tema e ausência de foto, sem requisições ao SharePoint ou exceções. O controle `semFoto` existe apenas nesse artefato de teste; não foi introduzido um parâmetro de produção. A avaliação estética deve conferir as capturas e depois a foto real no Workbench, antes de qualquer publicação autorizada.

Os testes de navegador usaram o JSX real do cabeçalho e do menu e o SCSS do projeto em uma página local isolada, logos do repositório, avatar de teste e serviços simulados. Não substituem a conferência final do canvas SharePoint, perfis/permissões reais, dispositivos físicos e respostas da lista no tenant. Não foram acessados nem criados recursos de produção.

O ambiente disponibiliza Node 24.22.3, enquanto `package.json` exige `>=22.14.0 <23.0.0`; nenhuma versão global foi alterada. A etapa isolada Sass também informou que a base Browserslist instalada está desatualizada; ela foi preservada. Não houve instalação, atualização de dependências, alteração de configuração de build, build de produção, commit, push ou publicação.
