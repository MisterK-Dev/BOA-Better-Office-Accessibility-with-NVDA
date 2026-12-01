# BOA: Better Office Accessibility

BOA é um conjunto poderoso de aprimoramentos de acessibilidade para o Microsoft Office, resultado de desenvolvimento assistido por IA; foi projetado para melhorar consideravelmente a experiência de uso do leitor de tela para usuários do NVDA. Toda a base de código foi gerada usando o Anti Gravity 2.0. O BOA corrige diretamente componentes inacessíveis da interface do usuário e introduz ferramentas de navegação rápida para Excel, Word e PowerPoint.

---

## ⌨️ Referência de atalhos
* O prefixo corresponde, por padrão, a NVDA mais E. Você pode alterá-lo em Gestos de entrada.

| Recurso | Combinação de teclas | Contexto / Observações |
| :--- | :--- | :--- |
| **Entrar no modo de comando** | `[Prefix]` (padrão: `NVDA+E`) | Ativa o modo de comando com prefixo (emite um bipe agudo) |
| **Cancelar o modo de comando** | `Escape` | Sai do modo de comando com prefixo |
| **APRIMORAMENTOS DO EXCEL** | | |
| **Analisar o layout da planilha** | `[Prefix]`, depois `L` | Execute no Excel antes de navegar pelos blocos de dados |
| **Ir para o bloco de dados mais próximo** | `[Prefix]`, depois `J` | Requer que a análise do layout seja feita primeiro |
| **Abrir o organizador de planilhas em lote** | `[Prefix]`, depois `X` | Abre a caixa de diálogo acessível para reordenar planilhas |
| **Anunciador de fórmulas brutas** | `[Prefix]`, depois `F2` | Uma única pressão para ouvir a cadeia de fórmula bruta |
| **Editor avançado de fórmulas** | `[Prefix]`, depois `F2` duas vezes | Duas pressões rápidas abrem o editor de fórmulas multilinha acessível |
| **Rastrear precedentes** | `[Prefix]`, depois `Shift+P` | Rastreia os precedentes de forma acessível. |
| **Rastrear dependentes** | `[Prefix]`, depois `Shift+D` | Rastreia os dependentes de forma acessível; pressionar Enter em uma célula leva você diretamente até ela. |
| **Detalhes da formatação condicional** | `[Prefix]`, depois `F` | Anuncia todos os detalhes de formatação da célula em foco |
| **Mover a planilha ativa para a esquerda** | `NVDA+Shift+LeftArrow` | Desloca a planilha ativa uma posição para a esquerda |
| **Mover a planilha ativa para a direita** | `NVDA+Shift+RightArrow` | Desloca a planilha ativa uma posição para a direita |
| **Mover a planilha para o início/fim** | `NVDA+Shift+Home` / `End` | Envia a planilha para os limites absolutos |
| **Ocultar / reexibir linha** | `Ctrl+9` / `Ctrl+Shift+9` | Atalho nativo; o BOA anuncia explicitamente a alteração de visibilidade |
| **Ocultar / reexibir coluna** | `Ctrl+0` / `Ctrl+Shift+0` | Atalho nativo; o BOA anuncia explicitamente a alteração de visibilidade |
| **Reexibir coluna (alternativa)** | `NVDA+Ctrl+Shift+0` | Contorna conflitos com atalhos de idioma de entrada do Windows |
| **Associar célula a um espaço de memória** | `[Prefix]`, depois `Shift+1` a `Shift+9` | Atribui a célula atual a um espaço de monitoramento em segundo plano |
| **Ler espaço de célula monitorada** | `[Prefix]`, depois `1` a `9` | Recupera e lê o valor do espaço atribuído |
| **Ir diretamente para um espaço** | `Alt` + `1` a `9` | Move instantaneamente o cursor para um espaço monitorado |
| **Voltar à célula anterior** | `[Prefix]`, depois `\` | Retorna instantaneamente à célula anterior após verificar um espaço |
| **Caixa de diálogo do gerenciador de espaços** | `[Prefix]`, depois `Alt+M` | Abre uma caixa de diálogo para visualizar e gerenciar todos os monitores ativos |
| **Alternar monitoramento em segundo plano** | `[Prefix]`, depois `M` | Ativa ou desativa manualmente o acompanhamento de cálculos em segundo plano |
| **Limpar todos os espaços de memória** | `[Prefix]`, depois `Backspace` | Remove todos os monitores de células salvos em segundo plano |
| **APRIMORAMENTOS DO POWERPOINT** | | |
| **Analisador do layout do slide** | `[Prefix]`, depois `L` | Analisa e anuncia o layout espacial do slide atual |
| **Analisador de documentos** | `[Prefix]`, depois `D` | Gera um sumário abrangente e um relatório de integridade |
| **Organizador de slides em lote** | `[Prefix]`, depois `X` | Abre a caixa de diálogo acessível para reordenar vários slides |
| **APRIMORAMENTOS DO WORD** | | |
| **Auditor de formatação** | `[Prefix]`, depois `F` | Verifica inconsistências de formatação no documento atual |
| **Analisador de documentos** | `[Prefix]`, depois `D` | Analisa o layout e a estrutura do documento atual do Word |
| **Dissecador de elementos do documento** | `[Prefix]`, depois `E` | Abre a caixa de diálogo do Dissecador de Elementos para inspecionar, navegar e editar 20 tipos de elementos de documentos do Word |
| **Ler nota de rodapé no cursor** | `[Prefix]`, depois `N` | Uma única pressão lê a nota de rodapé no cursor, incluindo sua formatação e os objetos incorporados |
| **Visualizador / editor de notas de rodapé** | `[Prefix]`, depois `N` duas vezes | Um toque duplo rápido abre o navegador de notas formatadas (para notas complexas) ou o editor de notas |
| **Ler nota de fim no cursor** | `[Prefix]`, depois `Shift+N` | Uma única pressão lê a nota de fim no cursor, incluindo sua formatação e os objetos incorporados |
| **Visualizador / editor de notas de fim** | `[Prefix]`, depois `Shift+N` duas vezes | Um toque duplo rápido abre o navegador de notas formatadas (para notas complexas) ou o editor de notas |
| **Ler comentário e respostas** | `[Prefix]`, depois `C` | Uma única pressão fala o comentário no cursor, o autor, o estado de resolução, a quantidade de respostas e a resposta mais recente |
| **Editor de comentários e respostas** | `[Prefix]`, depois `C` duas vezes | Um toque duplo rápido abre o editor de comentários e o visualizador de respostas da conversa |
| **Voltar do painel de notas** | `[Prefix]`, depois `\` | Restaura o cursor à posição salva no documento principal após a edição no painel de notas de rodapé ou de fim do Word |

*(Todos esses comandos também podem receber atalhos diretos e independentes na caixa de diálogo Gestos de Entrada do NVDA, na categoria `BOA (Better Office Accessibility)`.)*

---

## 🚀 Recursos

### Aprimoramentos do Excel

#### 1. Analisador do layout da planilha e armazenamento em cache
Examine instantaneamente qualquer planilha do Excel para compreender sua estrutura, seus elementos ocultos e seus blocos de dados.

* **Como funciona:** O BOA examina rapidamente a planilha e anuncia os blocos de dados ativos. Ele também alerta sobre **guias de planilhas ocultas**, **filtros** ativos, **modos protegidos** e **limites externos ocultos** (por exemplo, se colunas próximas à borda direita da planilha estiverem ocultas, evitando que você deixe de perceber dados fora da tela).
* **Navegação pelos dados:** Após a análise, você pode usar os atalhos de acesso aos blocos de dados para mover instantaneamente o cursor entre os blocos de dados encontrados, ignorando facilmente milhares de células vazias.

#### 2. Organizador de planilhas em lote
Reordene e organize instantaneamente várias planilhas de uma só vez usando uma caixa de diálogo totalmente acessível.

* **Como funciona:** Abre uma caixa de diálogo na qual você pode selecionar uma planilha e associá-la a uma nova posição. Os movimentos programados são listados em uma tabela de dados (pressione `Del` para remover um erro). Clique em `OK` e sua pasta de trabalho será reorganizada instantaneamente.

#### 3. Movimentador rápido de planilhas
Mova instantaneamente a planilha ativa para a esquerda, para a direita, para o início ou para o fim usando os atalhos de teclado.

#### 4. Renomeação acessível de planilhas
* Ao renomear uma planilha, o NVDA nativamente tem dificuldade para ler os caracteres que você está digitando.
* O BOA injeta uma classe personalizada `ExcelSheetRenameEdit` que usa o mecanismo `SafeRichEdit`. Assim, você pode ler com precisão por caractere, palavra ou linha durante a renomeação. Isso aprimora o comportamento padrão de renomeação já existente.

#### 5. Rastreador de linhas/colunas ocultas
* Acompanha proativamente seus movimentos pela grade para evitar que você deixe passar dados ocultos ou filtrados.
* **Células fragmentadas atravessadas:** Se você passar por uma seção muito fragmentada ou oculta da grade (por exemplo, ao ir da linha 3 para a linha 10 porque as linhas 4 a 9 estão ocultas), o BOA anuncia explicitamente: "Linhas 4 a 9 ocultas". Isso garante que você sempre saiba quando dados foram ignorados na estrutura.

#### 6. Anunciador de formatação condicional
* Lê automaticamente a cor, o estilo da fonte e a tonalidade do plano de fundo das células que foram alteradas dinamicamente pelas regras de formatação condicional do Excel.
* Fornece o estado visual real da célula, em vez de apenas o valor bruto subjacente. Inicialmente, ao colocar o foco na célula, anuncia "tem formatação condicional e alguns outros detalhes menores". Para obter informações completas, use a configuração de atalho detalhado, que é NVDA E e F.

#### 7. Anúncio aprimorado da seleção
Informa se uma célula ou um intervalo está selecionado ou desmarcado.

#### 8. Monitor de células
* **Monitor de células:** Use sequências de comandos para associar células específicas a espaços de memória. Você pode voltar a elas e lê-las a qualquer momento usando o espaço numérico atribuído.
* **Monitoramento contínuo:** As células associadas a espaços são monitoradas automaticamente em segundo plano. Se o Excel iniciar um recálculo ou uma edição de célula, o BOA anuncia instantaneamente o novo valor. Ative ou desative manualmente, ou limpe tudo usando os espaços de comando.
* **Excel: atualizações do Monitor de Células Pro:**
    - **Caixa de diálogo do gerenciador de espaços (`NVDA+E`, depois `Alt+M`):** Abre uma caixa de diálogo que lista todas as células monitoradas ativamente. Pressione `Enter` para ir instantaneamente a uma delas.
    - **Voltar (`NVDA+E`, depois `\`):** Retorna instantaneamente à célula em que você estava trabalhando antes de verificar um espaço.
    - **Acesso direto ao espaço (`Prefix + Alt` + `Slot Number`):** Permite ir diretamente para um espaço de célula atribuído.

#### 9. Editor avançado
* **Excel: o Editor Avançado (Editor de Fórmulas Acessível):** Uma grande mudança para modificar fórmulas extensas.
    - **Uma pressão em `NVDA+E`, depois `F2`:** Anuncia instantaneamente a cadeia de fórmula bruta da célula ativa (ou anuncia "Sem fórmula").
    - **Duas pressões em `NVDA+E`, depois `F2`:** Abre um editor multilinha totalmente acessível para modificar com segurança fórmulas extensas e aninhadas. A tecla nativa `Enter` adiciona quebras de linha para facilitar a leitura, e `Ctrl+Enter` salva a fórmula de volta no Excel.
    - *Verificações de segurança:* Intercepta com segurança erros de sintaxe antes que danifiquem sua planilha e detecta erros após o cálculo (como `#NAME?` ou `#DIV/0!`) para avisar instantaneamente se uma fórmula apresentar problemas.

#### 10. Aprimoramentos de auditoria e avaliação de fórmulas
* **Excel: auditoria e avaliação de fórmulas:** Foram adicionados atalhos personalizados (`NVDA+E`, depois `Shift+P`, e `NVDA+E`, depois `Shift+D`) para rastrear com confiabilidade os precedentes e dependentes. Além disso, a caixa de diálogo nativa "Avaliar Fórmula" do Excel agora é totalmente acessível; o NVDA lê automaticamente os resultados avaliados à medida que você percorre as etapas do cálculo!

### Aprimoramentos do PowerPoint

#### 1. Seletores de cores acessíveis
* Desbloqueia a caixa de diálogo Cor Personalizada no PowerPoint.
* Identifica e lê corretamente as caixas de edição "Vermelho", "Verde" e "Azul" (substituindo `PowerPointRGBEdit`).
* Mapeia o campo de entrada Hex anteriormente invisível para que o NVDA possa ler claramente o valor Hex completo da cor.

#### 2. Suporte à grade de cores padrão
* Navegar pela grade hexagonal de cores "Padrão" do PowerPoint normalmente resulta na leitura de "Gráfico" ou em silêncio.
* O BOA acompanha as teclas de seta enquanto você percorre o hexágono e obtém silenciosamente o valor de cor oculto, anunciando-o em tempo real (por exemplo, "Cor #FF0000").

#### 3. Organizador de slides em lote
* **PowerPoint: Organizador de Slides em Lote (Experimental) (`NVDA+E`, depois `X`):** De forma semelhante ao recurso do Excel, agora você pode reordenar, mover e organizar instantaneamente vários slides do PowerPoint de uma só vez usando uma caixa de diálogo totalmente acessível.

#### 4. Analisador do layout do slide
* **PowerPoint: Analisador do Layout do Slide (Experimental) (`NVDA+E`, depois `L`):** Examina instantaneamente o slide ativo para compreender seu layout espacial e suas restrições de acessibilidade, garantindo uma experiência totalmente fluida e responsiva com o leitor de tela. Isso significa que você obterá detalhes sobre o slide atual, de maneira semelhante ao analisador do layout de planilhas do Excel.

#### 5. Analisador completo de documentos [PPT]
* **PowerPoint: Analisador Completo de Documentos (Experimental) (`NVDA+E`, depois `D`):** Uma ferramenta de acessibilidade altamente avançada, processada em segundo plano, que mapeia uma apresentação inteira sem congelar o mecanismo de fala do NVDA. Ela fornece um sumário virtual com navegação detalhada, detecta incompatibilidades na ordem de leitura (ordem visual em comparação com a ordem Z), sinaliza slides com "paredes de texto" e mapeia objetos complexos, como SmartArt e tabelas de dados.

#### 6. Aprimoramentos na movimentação [ajuste] de formas
* **PowerPoint: Modo de Áudio da Movimentação de Formas (Experimental):** Introduz sinais de áudio espacial 3D na área de trabalho do PowerPoint. Fornece retorno auditivo que indica a direção e os limites de um objeto enquanto você o move, melhorando consideravelmente a percepção espacial.

### Aprimoramentos do Word
#### 1. Analisador de documentos inspirado e derivado do complemento Word Access de Paul
* **Word: Analisador de Documentos (`NVDA+E`, depois `D`):** Exibe instantaneamente uma visão geral estrutural do seu documento do Word. *(Um agradecimento especial a Paul: este recurso foi diretamente inspirado em seu brilhante complemento "Word Access". Somos profundamente gratos pelo trabalho fundamental que ele realizou nessa área!)*

#### 2. Auditor de formatação
* **Word: Auditor de Formatação (`NVDA+E`, depois `F`):** Examina seu documento do Word em busca de inconsistências de formatação para garantir os padrões visuais.

#### 3. Mecanismo de notas de rodapé, notas de fim e comentários
Um sistema unificado de leitura, consulta e edição de anotações do Word, tanto no Microsoft 365 moderno (UIA) quanto no Word clássico.

* **Modo de navegação por caractere e palavra:** Configure **notas de rodapé**, **notas de fim** e **comentários** de forma independente nas Configurações do BOA (`Default NVDA behavior`, `Announce content (speech only)` ou `Announce content with acoustic earcons (beeps)`). Por padrão, as notas de rodapé são lidas em linha; tons sutis opcionais (**600 Hz** na abertura / **400 Hz** no fechamento) separam o conteúdo das anotações do texto principal, e a movimentação dentro de um trecho comentado evita anúncios repetitivos.
* **Leitura contínua e modo Ler Tudo:** Opcionalmente, anuncie notas de rodapé, notas de fim e comentários em linha durante **Ler Tudo**, a leitura por linha, parágrafo e bloco (`Off` por padrão, ou alterne para `Speech only` ou `Speech with acoustic earcons`, com caixas de seleção separadas para notas de rodapé, notas de fim, comentários ativos e ignorar comentários resolvidos). Notas formatadas leem listas aninhadas, hiperlinks, tabelas, imagens, gráficos, objetos incorporados e equações suavemente e na ordem correta.
* **Inspeção sob demanda e roteamento inteligente (`NVDA+E`, depois `N`, `Shift+N`, `C`):**
    - **Uma pressão:** Fala a nota de rodapé (`N`), a nota de fim (`Shift+N`) ou o comentário (`C`) no cursor, incluindo o autor, o estado de resolução, a quantidade de respostas e a resposta mais recente dos comentários.
    - **Toque duplo (`< 0.5 s`):**
        * **Notas em texto simples:** Abre o **Editor de Notas** com uma visão geral de 4 colunas (`Mark / Index`, `Contents`, `Page`, `Preview`) ou uma **visualização em árvore de pastas `Page X`** (`Alt+V`), permitindo editar e salvar texto simples (`Alt+S` / `Ctrl+S`).
        * **Notas complexas (Navegador de Notas Formatadas):** Notas que contêm tabelas, imagens, gráficos, equações, listas, links ou campos são abertas em um visualizador navegável de **Modo de Navegação** (no NVDA 2026.3 ou posterior, com retorno adequado ao Editor de Notas nas versões anteriores), preservando links clicáveis e tabelas estruturadas. Use **`Alt+W`** (*Editar no Word*), **`Alt+P` / `Alt+N`** (*Nota anterior / próxima*, quando houver 2 ou mais notas), **`Alt+L`** (*Lista de Todas as Notas*), **`Alt+E`** (*Editar Texto Simples*, somente para notas simples), **`Alt+C`** (*Copiar*) ou **`Escape`** (*Fechar*).
        * **Comentários:** Abre o **Editor de Comentários e Visualizador de Conversas** com uma lista de 3 colunas (`Author`, `Status`, `Comment Preview`) ou uma **visualização em árvore de comentários e respostas** (`Alt+V`), uma caixa de comentário editável (`Alt+S` / `Ctrl+S`) e um painel de respostas somente para leitura.
* **Relatório de páginas e transbordamentos + proteção de segurança:** Mostra tanto a página de referência do texto principal quanto se uma nota de rodapé se estende para outra página ou onde aparece o corpo de uma nota de fim. A edição em texto simples é bloqueada com segurança em notas formatadas para que tabelas, imagens, links ou equações incorporados não sejam apagados acidentalmente, orientando você a usar **Editar no Word (`Alt+W`)**.
* **Editar no Word e âncora de retorno (`NVDA+E`, depois `\`):** Ao escolher **Editar no Word (`Alt+W`)** no Navegador de Notas ou no Editor de Notas, você vai diretamente para o painel de notas de rodapé/notas de fim do Word, e a linha é falada claramente. Quando terminar a edição, pressione **`NVDA+E`, depois `\`** para voltar diretamente ao ponto exato salvo no documento principal e ouvir a linha restaurada.
* **Atalhos de teclado das caixas de diálogo:** Nos Editores de Notas e Comentários, pressione **`Alt+V`** para ir à Visualização de Apresentação (`List view` / `Tree view`), **`Ctrl+Tab` ou `F6`** para alternar entre a lista ou árvore de Notas/Comentários e o editor de texto, **`Alt+B`** para abrir Navegar com Formatação, **`Alt+S` ou `Ctrl+S`** para salvar e **`Escape`** para cancelar/fechar.
* **Gestos personalizáveis:** Todos os scripts sob demanda também podem ser associados diretamente na caixa de diálogo Gestos de Entrada do NVDA, na categoria `BOA (Better Office Accessibility)`.

#### 4. Dissecador de elementos do documento (`NVDA+E`, depois `E`)
Uma estação de trabalho do Word não bloqueante para examinar, explorar, navegar e modificar elementos do documento sem congelar o NVDA.

* **20 tipos de elementos (`Alt+E`):** Inspecione **comentários**, **revisões (Controlar Alterações)**, **notas de rodapé**, **notas de fim**, **marcadores**, **títulos / cabeçalhos**, **tabelas**, **hiperlinks**, **campos**, **campos de formulário**, **controles de conteúdo**, **formas de desenho (flutuantes)**, **formas em linha (camada de texto)**, **quadros**, **seções**, **erros ortográficos**, **erros gramaticais**, **equações matemáticas**, **citações e referências** e **legendas (figuras e tabelas)**.
* **5 escopos de pesquisa (`Alt+S`) e carregamento incremental:** Examine **Seleção / Área do Cursor** (ou o parágrafo que a contém), **Documento Inteiro**, **Página Atual**, **Cursor até o Fim do Documento** ou **Início do Documento até o Cursor**. Documentos grandes são examinados em lotes responsivos, com um botão **Carregar Mais (`Alt+L`)** para buscar itens adicionais sob demanda.
* **Visualização em lista e visualização em árvore inteligente (`Alt+V`):** Alterne instantaneamente entre uma **visualização em lista** simples e uma **visualização em árvore** sensível ao tipo, sem examinar novamente o Word. Isso inclui níveis de estrutura aninhados H1–H9 para títulos, pastas de âncora `Page X` com indicadores de transbordamento para notas de rodapé/notas de fim, pastas Ativos e Resolvidos com respostas expansíveis para comentários, status bibliográfico Verificado ou Não Resolvido para citações, estados Texto Alternativo Ausente ou Texto Alternativo Presente / Caixas de Texto para formas, estrutura Uniforme ou Irregular para tabelas e categorias agrupadas para revisões, hiperlinks, marcadores, legendas, campos, controles de conteúdo e equações.
* **Pré-visualização de metadados detalhados (`Alt+P`):** Leia rapidamente detalhes específicos de cada elemento, como equações matemáticas lineares e o contexto ao redor, verificação das fontes bibliográficas e contexto da frase para citações, verificações de figuras/tabelas adjacentes para legendas, configuração de página da seção (margens em cm, tamanho do papel, orientação, tipo de quebra), status/campos de ajuda dos campos de formulário, tipos e estados marcados dos controles de conteúdo, dimensões de formas/quadros, sugestões de ortografia e orientações de revisão do Microsoft Editor para erros gramaticais.
* **Ações e atalhos no próprio local:**
    - **Navegação e leitura:** **`Enter`** ou **`Alt+G`** (*Ir para* o elemento no Word ou alternar a pasta na Visualização em Árvore), **`Ctrl+Tab` / `F6`** (alternar entre filtros e resultados), **`Space`** (falar o texto completo/estado da pasta), **`Ctrl+Space`** (anunciar a resposta mais recente ao comentário), **`Alt+C`** (resumo *Copiar Tudo*), **`Escape`** (*Fechar*).
    - **Edição e ações:** **`Alt+O` / `Ctrl+O`** (*Abrir Link*), **`Alt+N` / `F2`** (*Renomear Marcador*), **`Alt+A`** (*Aplicar* correção ortográfica ou *Aceitar* revisão), **`Alt+J`** (*Rejeitar* revisão), **`Alt+T` / `Ctrl+T`** (*Editar Texto Alternativo* em formas), **`Alt+R`** (*Responder* ao comentário), **`Alt+M` / `Ctrl+M`** (*Modificar Texto* em comentários ou notas de rodapé/notas de fim em texto simples), **`Alt+U` / `Ctrl+U`** (*Modificar Autor* em comentários) e **`Alt+D` / `Delete`** (*Excluir* itens compatíveis ou rejeitar a confirmação de revisões).

### Infraestrutura e mecanismos técnicos

#### O modo de comando com prefixo
Para evitar conflitos de teclas com outros complementos do NVDA, o BOA usa um **Modo de Comando com Prefixo**:

1. Pressione o atalho de ativação para entrar no Modo de Comando. Você ouvirá um bipe agudo. O padrão é NVDA mais E.
2. Pressione uma tecla secundária para acionar um recurso específico.
3. Se você pressionar uma tecla inválida, ouvirá um bipe de erro.

#### Personalização e painel de configurações
* Os recursos do BOA são totalmente modulares e podem ser ativados ou desativados a qualquer momento. Acesse `NVDA Menu -> Preferences -> Settings -> BOA Office Enhancements` para ativar ou desativar recursos individualmente.
* **Teclas aceleradoras inteligentes:** Cada configuração possui um atalho acelerador `Alt+Key` matematicamente exclusivo dentro do painel. Por exemplo, pressione `Alt+E` para ir instantaneamente ao grupo do Excel, `Alt+P` para PowerPoint e `Alt+W` para Word.
* As configurações são salvas com segurança em um arquivo JSON independente (`boa_settings.json`), garantindo que sua configuração principal do NVDA nunca seja corrompida.
* Se a Microsoft corrigir oficialmente um problema de acessibilidade no futuro, você poderá desativar com segurança o hook de substituição específico do BOA sem perder o restante da funcionalidade do complemento.
* **Personalização dos Gestos de Entrada:** Todos os recursos de todos os aplicativos do Office foram explicitamente disponibilizados na caixa de diálogo nativa Gestos de Entrada do NVDA, dando a você liberdade total para personalizar cada atalho de teclado.

#### Segurança e limites de integração
* As injeções na área de transferência verificam rigorosamente os IDs dos processos da janela em primeiro plano para impedir o vazamento de dados para outros aplicativos.
* Os atalhos personalizados do Excel, Word e PowerPoint são disponibilizados na caixa de diálogo Gestos de Entrada do NVDA, na categoria `"BOA (Better Office Accessibility)"`.

---

## 📋 Requisitos

* **NVDA:** versão 2026.1.0 ou posterior (testado até a versão 2026.3.1).
* **Aplicativos:** Microsoft Excel, Microsoft Word e Microsoft PowerPoint.

---

## 💾 Instalação

1. Baixe o arquivo de lançamento `.nvda-addon` mais recente ou localize-o na Loja de Complementos nativa do NVDA.
2. Se estiver instalando a partir de um arquivo, abra-o ou use `NVDA's Add-on Store -> Install from external file`.
3. Reinicie o NVDA.

---

## 🛠️ Registro de alterações
### Versão 3.0.0
#### Novos recursos
* **Word: Dissecador de Elementos do Documento (`NVDA+E`, depois `E`):** Uma estação de trabalho rápida e responsiva para examinar, consultar e editar **20 tipos de elementos de documentos do Word** — incluindo comentários, revisões controladas, notas de rodapé, notas de fim, marcadores, títulos, tabelas, hiperlinks, campos, campos de formulário, controles de conteúdo, formas flutuantes e em linha, quadros, seções, erros ortográficos, erros gramaticais, equações matemáticas, citações e referências e legendas. Inclui 5 escopos de pesquisa, carregamento em lotes (**Carregar Mais**, `Alt+L`), pré-visualizações detalhadas e ações no próprio local (ir para o elemento, abrir links, renomear marcadores, aplicar correções ortográficas, editar texto alternativo, responder/editar comentários e aceitar/rejeitar revisões).
* **Word: Mecanismo de Notas de Rodapé, Notas de Fim e Comentários (`NVDA+E`, depois `N`, `Shift+N`, `C`, `\`):**
    - **Leitura por caractere separada da leitura contínua:** Escolha se as notas de rodapé, notas de fim e comentários serão lidos durante a navegação por caractere/palavra, durante Ler Tudo / leitura por linha / parágrafo ou em ambos os casos — com tons suaves opcionais de enquadramento (**600 Hz** no início / **400 Hz** no fim) e controles para ignorar comentários resolvidos.
    - **Leitura sob demanda e visualizadores inteligentes:** Uma única pressão em `N` (nota de rodapé), `Shift+N` (nota de fim) ou `C` (comentário) permite ouvir todos os detalhes no cursor; um toque duplo permite editar notas simples, gerenciar conversas de comentários ou consultar notas formatadas (com tabelas, imagens, equações, listas e links) em um visualizador acessível de **Modo de Navegação** no NVDA 2026.3 ou posterior.
    - **Transbordamento entre páginas e edição segura:** Mostra onde as notas de rodapé e de fim estão localizadas ou se passam de uma página para outra, protege notas complexas contra substituição acidental por texto simples e permite ir ao Word (**Editar no Word**, `Alt+W`) e voltar diretamente ao ponto exato de leitura com `NVDA+E`, depois `\`.
    - **Gestos personalizáveis:** Todos os comandos podem receber atalhos personalizados na caixa de diálogo Gestos de Entrada do NVDA, na categoria `BOA (Better Office Accessibility)`.
* **Apresentações em Visualização de Lista e Visualização em Árvore (`Alt+V`):** Foi adicionada uma alternância memorizada entre **Visualização de Lista / Visualização em Árvore** no Dissecador de Elementos, no Editor de Notas (pastas `Page X`) e no Editor de Comentários (conversas de respostas a comentários), com alternância de painéis por `Ctrl+Tab` / `F6` e sem saltos de foco durante a atualização das visualizações.

#### Aprimoramentos de UX/UI e compatibilidade
* **Guia de configurações do Word ampliada:** O antigo menu suspenso único de notas de rodapé foi substituído por configurações separadas para o Dissecador de Elementos, navegação por caractere/palavra por tipo, leitura contínua Ler Tudo, filtragem de comentários e atalhos sob demanda — preservando automaticamente as configurações anteriores do BOA.
* **Maior confiabilidade no Word 365 e no Word clássico:** O acesso a documentos do Word foi reforçado no **Analisador de Documentos** e na leitura de anotações, para que os recursos funcionem de maneira consistente tanto no Microsoft 365 moderno quanto no Word clássico.
* **Suporte ao NVDA 2026.3.1:** Compatibilidade com o NVDA 2026.3.1 testada e atualizada.

### Versão 2.0.1
#### Aprimoramentos de UX/UI
* **Caixa de diálogo de configurações com guias: [inspirada no Vision Assistant Pro]** O Painel de Configurações do BOA foi reorganizado em guias acessíveis (&Excel, &Word e &PowerPoint) usando `wx.Notebook`, melhorando significativamente a navegação com o leitor de tela e eliminando longas listas com rolagem.
* **Compatibilidade com o NVDA 2026.2:** Compatibilidade com o NVDA 2026.2 testada e garantida.

### Versão 2.0.0
#### Novos recursos
* **PowerPoint: Analisador Completo de Documentos (Experimental) (`NVDA+E`, depois `D`):** Uma ferramenta de acessibilidade altamente avançada, processada em segundo plano, que mapeia uma apresentação inteira sem congelar o mecanismo de fala do NVDA. Ela fornece um sumário virtual com navegação detalhada, detecta incompatibilidades na ordem de leitura (ordem visual em comparação com a ordem Z), sinaliza slides com "paredes de texto" e mapeia objetos complexos, como SmartArt e tabelas de dados.
* **PowerPoint: Analisador do Layout do Slide (Experimental) (`NVDA+E`, depois `L`):** Examina instantaneamente o slide ativo para compreender seu layout espacial e suas restrições de acessibilidade, garantindo uma experiência totalmente fluida e responsiva com o leitor de tela. Isso significa que você obterá detalhes sobre o slide atual, de maneira semelhante ao analisador do layout de planilhas do Excel.
* **PowerPoint: Organizador de Slides em Lote (Experimental) (`NVDA+E`, depois `X`):** De forma semelhante ao recurso do Excel, agora você pode reordenar, mover e organizar instantaneamente vários slides do PowerPoint de uma só vez usando uma caixa de diálogo totalmente acessível.
* **PowerPoint: Modo de Áudio da Movimentação de Formas (Experimental):** Introduz sinais de áudio espacial 3D na área de trabalho do PowerPoint. Fornece retorno auditivo que indica a direção e os limites de um objeto enquanto você o move, melhorando consideravelmente a percepção espacial. Como mencionado, esse recurso é experimental e aguarda comentários para ser aprimorado.
* **Word: Auditor de Formatação (`NVDA+E`, depois `F`):** Examina seu documento do Word em busca de inconsistências de formatação para garantir os padrões visuais.
* **Word: Analisador de Documentos (`NVDA+E`, depois `D`):** Exibe instantaneamente uma visão geral estrutural do seu documento do Word. *(Um agradecimento especial a Paul: este recurso foi diretamente inspirado em seu brilhante complemento "Word Access". Somos profundamente gratos pelo trabalho fundamental que ele realizou nessa área!)*
* **Word: Anunciador Automático de Notas de Rodapé:** As notas de rodapé agora serão anunciadas automaticamente em linha durante a leitura, dependendo das suas configurações personalizadas do BOA. *(Observação: o suporte a notas de fim e comentários está planejado para uma versão futura.)*
* **Excel: o Editor Avançado (Editor de Fórmulas Acessível):** Uma grande mudança para modificar fórmulas extensas.
    - **Uma pressão em `NVDA+E`, depois `F2`:** Anuncia instantaneamente a cadeia de fórmula bruta da célula ativa (ou anuncia "Sem fórmula").
    - **Duas pressões em `NVDA+E`, depois `F2`:** Abre um editor multilinha totalmente acessível para modificar com segurança fórmulas extensas e aninhadas. A tecla nativa `Enter` adiciona quebras de linha para facilitar a leitura, e `Ctrl+Enter` salva a fórmula de volta no Excel.
    - *Verificações de segurança:* Intercepta com segurança erros de sintaxe antes que danifiquem sua planilha e detecta erros após o cálculo (como `#NAME?` ou `#DIV/0!`) para avisar instantaneamente se uma fórmula apresentar problemas.
* **Excel: auditoria e avaliação de fórmulas:** Foram adicionados atalhos personalizados (`NVDA+E`, depois `Shift+P`, e `NVDA+E`, depois `Shift+D`) para rastrear com confiabilidade os precedentes e dependentes. Além disso, a caixa de diálogo nativa "Avaliar Fórmula" do Excel agora é totalmente acessível; o NVDA lê automaticamente os resultados avaliados à medida que você percorre as etapas do cálculo!
* **Excel: atualizações do Monitor de Células Pro:**
    - **Caixa de diálogo do gerenciador de espaços (`NVDA+E`, depois `Alt+M`):** Abre uma caixa de diálogo que lista todas as células monitoradas ativamente. Pressione `Enter` para ir instantaneamente a uma delas.
    - **Voltar (`NVDA+E`, depois `\`):** Retorna instantaneamente à célula em que você estava trabalhando antes de verificar um espaço.
    - **Acesso direto ao espaço (`Alt` + `Slot Number`):** Ignora totalmente o prefixo e vai instantaneamente para um espaço de célula atribuído.
* **Personalização dos Gestos de Entrada:** Todos os recursos de todos os aplicativos do Office foram explicitamente disponibilizados na caixa de diálogo nativa Gestos de Entrada do NVDA, dando a você liberdade total para personalizar cada atalho de teclado.

#### Aprimoramentos de UX/UI
* **Relatórios unificados navegáveis:** Adotamos um sistema unificado de relatórios HTML em todo o complemento. Recursos como o Anunciador de Formatação Condicional do Excel, os Analisadores de Layout e os Analisadores de Documentos não se limitam mais a falar grandes blocos de texto; seus resultados agora são abertos em uma janela HTML nativa e navegável, permitindo que você examine os dados no seu próprio ritmo.
* **Excel: acompanhamento aprimorado de dependentes/precedentes:** A saída de fala dos atalhos nativos de rastreamento de fórmulas do Excel (`Ctrl+[` para precedentes diretos e `Ctrl+]` para dependentes diretos) foi significativamente aprimorada. O NVDA agora anuncia explicitamente exatamente quais células foram selecionadas.
* **Excel: suporte a células mescladas:** Células mescladas agora são detectadas corretamente e anunciadas explicitamente pelo rastreador de células que ignora lacunas.

#### Correções de bugs
* **Word: leitura dupla de itens de lista:** Foi implementada uma correção temporária para resolver o bug em que o NVDA lê duas vezes itens de lista de parágrafos em determinadas visualizações do Word.
* **Excel: bug de localização do Monitor de Células:** Foram resolvidos bugs subjacentes de acompanhamento causados pelas atualizações recentes de localização da tradução.

### Novidades na versão 1.6.1
* **Localização profunda de arquivos:** Foram corrigidas traduções de strings ausentes em partes internas dos módulos de aprimoramento do Excel (como o Analisador do Layout da Planilha e o Movimentador Rápido de Planilhas) para garantir 100% de cobertura de localização.
* **Suporte ampliado a traduções:** Foram adicionados 7 novos idiomas ao sistema (turco, polonês, coreano, ucraniano, tcheco, urdu e punjabi).
  *(Observação: essas traduções foram geradas por IA, portanto podem conter alguns pequenos erros ou imprecisões.)*

### Versão 1.6.0
* **Suporte abrangente a traduções:** O complemento agora está totalmente localizado, com suporte a 17 idiomas globais.
  *(Observação: essas traduções foram geradas por IA, portanto podem conter alguns pequenos erros ou imprecisões.)*
* **Governança rigorosa do código:** Foram aplicados cabeçalhos de direitos autorais GPL-2.0 em toda a base de código.

### Versão 1.5.0
#### Novos recursos
##### Radar de fim dos dados
Ao navegar por planilhas grandes, pode ser difícil saber se uma célula vazia significa que você chegou ao fim de uma lista ou se existe apenas uma lacuna nos dados. O **Radar de Fim dos Dados** funciona como uma verificação inteligente de limite para evitar que você percorra às cegas espaços vazios usando as teclas de seta.
Sempre que você navega para uma célula vazia, o BOA examina instantaneamente as células restantes na direção em que você está se deslocando. Se não houver absolutamente nenhum dado restante, ele anuncia proativamente:

* *"Não há mais dados abaixo"*
* *"Não há mais dados acima"*
* *"Não há mais dados à direita"*
* *"Não há mais dados à esquerda"*

**Opções de configuração:**
Você pode configurar esse recurso em `NVDA Preferences -> Settings -> BOA Office Enhancements`. Como as planilhas podem conter complexidades ocultas (como fórmulas invisíveis ou linhas recolhidas), o radar oferece três modos de operação:

1. **Desativado:** Desativa totalmente o radar.
2. **Verificação estrita da memória (CountA) [Padrão]:** A abordagem mais segura e rápida. Ela verifica a memória bruta da planilha. Se detectar *qualquer coisa* abaixo de você (incluindo linhas ocultas, texto, números ou fórmulas invisíveis), permanece completamente em silêncio para evitar alarmes falsos. Só anuncia "Não há mais dados" quando o restante da planilha está 100% em branco do ponto de vista matemático.
3. **Somente dados visíveis (Mecanismo Matemático):** Um mecanismo altamente avançado, projetado para planilhas complexas. Ele filtra de maneira inteligente linhas ocultas e fórmulas invisíveis (por exemplo, `=""`). Só permanece em silêncio se ainda houver números ou texto realmente visíveis no seu caminho.

### Versão 1.4 - 2026-06-12
#### Novos recursos
* **Monitor de Células:** Use sequências de comandos para associar células específicas a espaços de memória. Você pode voltar a elas e lê-las a qualquer momento usando o espaço numérico atribuído.
* **Monitoramento contínuo:** As células associadas a espaços são monitoradas automaticamente em segundo plano. Se o Excel iniciar um recálculo ou uma edição de célula, o BOA anuncia instantaneamente o novo valor. Ative ou desative manualmente, ou limpe tudo usando os espaços de comando.

#### Correções de bugs

### Versão 1.3.0 — 2026-06-05
*Versão final.*

#### Novos recursos
* **Analisador do Layout da Planilha:** Foi adicionada uma infraestrutura poderosa de análise de layout. Detecta instantaneamente a proteção da planilha, filtros de coluna ativos, guias de planilhas ocultas e bordas absolutas ocultas, enquanto armazena em cache os blocos de dados encontrados.
* **Navegação guiada por blocos de dados:** Após a análise, a navegação permite deslocamentos imediatos do cursor entre os principais agrupamentos de dados, ignorando células vazias sem dificuldade.
* **Anunciador de Formatação Condicional:** Detecta e lê automaticamente a cor dinâmica, o estilo da fonte e a tonalidade do plano de fundo das células alteradas pelas regras de formatação condicional do Excel.
* **Aceleradores explícitos das configurações:** A interface gráfica das Configurações do BOA foi completamente reformulada para cumprir rigorosamente a arquitetura do NVDA. Cada caixa de seleção de recurso agora possui um atalho `Alt+Letter` globalmente exclusivo, evitando o ciclo de navegação do teclado e eliminando falhas na navegação pela primeira letra.

#### Correções de bugs
* **Detecção absoluta dos limites das bordas:** As verificações nativas de borda `UsedRange` do COM foram substituídas por verificações matemáticas absolutas de limite unidimensional (`Row 1048576` e `Column 16384`) para garantir a detecção de linhas/colunas ocultas, mesmo quando estão muito além do bloco de dados ativo.
* **Saídas de segurança para propriedades COM carregadas sob demanda:** Os loops de propriedades COM foram reforçados para evitar que as threads do NVDA congelem ao avaliar milhões de estruturas ocultas contíguas.

### Versão 1.2.0 — 2026-06-03
*Versão final.*

#### Novos recursos
* **Armazenamento em cache na inicialização do aplicativo:** Grande reformulação arquitetural. Os módulos principais agora são carregados sob demanda exatamente quando você coloca o foco nos aplicativos do Office, eliminando a lentidão na inicialização, resolvendo completamente a falha de foco de objeto "desconhecido" nas caixas de diálogo de renomeação e preservando a estrutura da base de código distribuída em vários arquivos.
* **Rastreador de células aprimorado (cálculo COM 1D):** A lógica de detecção de lacunas em células ocultas foi reescrita para avaliar somente seções transversais unidimensionais (`current_col` ou `current_row`). Isso reduz a carga de cálculo do COM em mais de 16 milhões de células, eliminando instantaneamente os congelamentos de navegação ao saltar intervalos ocultos.
* **Limpeza da memória do processo:** Foi implementado o acompanhamento do identificador da janela do Excel (`Hwnd`) para detectar quando o usuário fecha e reabre o Excel. Isso apaga ativamente estados antigos da memória global e resolve completamente o falso anúncio "Planilha oculta" ao abrir um novo arquivo "Book1".

#### Correções de bugs
* **Anúncio duplicado da seleção:** Foi abandonado o uso do método assíncrono pouco confiável `winUser.getKeyState`, que foi substituído por `api.getLastInputGesture()` para suprimir perfeitamente anúncios duplicados ao usar as teclas Shift+Seta.
* **Desativação do detector de limites:** O Detector Proativo de Limites foi desativado para proteger a estabilidade da navegação nativa do NVDA, passando a depender inteiramente do rastreador que ignora lacunas.

### Versão 1.1.0 — 2026-05-30
*Versão final.*

#### Novos recursos
* **Interface gráfica de configurações:** Foi adicionado um painel nativo BOA Office Enhancements em `NVDA -> Preferences -> Settings` para ativar ou desativar recursos com facilidade.
* **Hook SafeRichEdit:** Impede falhas silenciosas do NVDA ao interagir com controles RichEdit no Office 2024.
* **Atalhos personalizáveis:** Todos os atalhos do BOA agora estão totalmente disponíveis na caixa de diálogo Gestos de Entrada do NVDA, na categoria "Better Office Accessibility".
* **Excel: detecção de saltos sobre linhas/colunas ocultas:** Anuncia proativamente quando você navega além de linhas ou colunas ocultas, garantindo que nunca deixe passar dados filtrados. Pode ser ativado ou desativado nas configurações.

#### Correções de bugs
* **Segurança das threads:** Todos os atrasos bloqueantes (`time.sleep`) foram removidos e substituídos por callbacks assíncronos não bloqueantes do NVDA para garantir que o leitor de tela nunca apresente interrupções durante operações em segundo plano.

### Versão 1.0.0 — 2026-05-24
*Lançamento público inicial.*

#### Novos recursos
* **Excel: Organizador de Planilhas em Lote:** Reordene instantaneamente várias planilhas de uma só vez usando uma caixa de diálogo totalmente acessível.
* **Excel: Movimentador Rápido de Planilhas:** Mova a planilha ativa para a esquerda, para a direita, para o início ou para o fim por meio de comandos de teclado.
* **Excel: Renomeação Acessível de Planilhas:** Intercepta o campo nativo de renomeação inacessível e o substitui por uma caixa de diálogo acessível e confiável.
* **Excel: Acompanhamento Inteligente da Seleção:** Anuncia com precisão seleções e desmarcações de intervalos com várias células.
* **PowerPoint: Seletores de Cores Acessíveis:** Permite que o NVDA leia com precisão os valores RGB e Hex na caixa de diálogo Cor Personalizada.
* **PowerPoint: Suporte à Grade de Cores Padrão:** Intercepta a navegação pelas teclas de seta para ler códigos Hex ocultos na grade hexagonal de cores inacessível.

---

## 🙏 Créditos e agradecimentos

* **Paul (`paulber19`) — *Word Access* (`wordAccessEnhancement`, GPL-2.0):** Agradecimentos especiais pelos conceitos fundamentais de propriedades e enumeração de objetos do Word que inspiraram o **Analisador de Documentos do Word** e o **Dissecador de Elementos de Documentos do Word** do BOA.
* **Vision Assistant Pro:** Reconhecimento pela inspiração para o layout acessível com guias do tipo Notebook no painel de Configurações do BOA (`&Excel`, `&Word`, `&PowerPoint`).
* **Testadores e colaboradores com comentários:** Agradecemos sinceramente aos usuários do NVDA e aos testadores da comunidade cujos comentários do mundo real, relatórios de bugs e sugestões ajudam a moldar e aprimorar o BOA.
