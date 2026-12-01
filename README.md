# logikanban
Quadro Kanban desktop em PowerShell (Windows Forms) para gestão visual de incidências de encomendas. Inclui arrastar e largar, pesquisa instantânea, persistência em CSV e backups automáticos sem dependências externas.
LogiKanban PS — Gestor Visual de Incidências de Encomendas

LogiKanban PS é uma aplicação desktop nativa desenvolvida integralmente em PowerShell e Windows Forms para o acompanhamento operacional de exceções e incidências na entrega de encomendas.

Concebida para ambientes administrativos e logísticos onde a agilidade é crítica e a instalação de software de terceiros é restrita, a ferramenta transforma o controlo de ocorrências numa experiência visual Kanban, sem necessitar de servidores, bases de dados externas ou dependências adicionais.

O Que Faz Esta Ferramenta?

Nas operações de logística e apoio ao cliente, encomendas com problemas de entrega (destinatário ausente, morada incompleta ou incorreta, recusa de receção) perdem-se frequentemente em folhas de cálculo estáticas ou trocas de e-mails. O LogiKanban PS resolve este problema através de:

Quadro Kanban Dinâmico: Organiza as encomendas ativas por estados de incidência com contadores automáticos por coluna e codificação por cores.

Interação Drag & Drop (Arrastar e Largar): Permite mover cartões diretamente entre colunas de estado, atualizando automaticamente a data/hora da última alteração e gravando os dados.

Fluxo de Ações Operacionais: Associa cada ocorrência a uma ação concreta (Enviar email, Email enviado, Pedido, Stand by, Devolver, Destruir) e permite registar observações detalhadas.

Pesquisa Instantânea: Filtra em tempo real todos os cartões do quadro por número de encomenda, ação ou texto nas observações.

Gestão de Ciclo de Vida (Arquivar vs. Eliminar): Permite concluir e arquivar encomendas resolvidas (mantendo o registo histórico no ficheiro de dados sem poluir o quadro ativo) ou eliminar definitivamente registos criados por engano.

Persistência Segura e Backups Automáticos: Todos os dados são guardados localmente num ficheiro CSV (UTF-8) com parser dedicado para caracteres especiais, criando uma cópia de segurança com carimbo temporal sempre que a aplicação é iniciada.

Arquitetura do Código

O script está estruturado em cinco blocos funcionais independentes para facilitar a manutenção e personalização:

Configurações e Dicionário de Estados: Define a diretoria de trabalho (%USERPROFILE%\Desktop\KanbanEncomendas) e o dicionário ordenado ($script:mapEstados) que controla as colunas do quadro.

Sistema de Persistência e Parser CSV: Implementa funções próprias de leitura, escrita e escape de campos CSV delimitados por ponto e vírgula (Converter-LinhaCsv e Escapar-CampoCsv), evitando corrupção de dados quando existem observações complexas.

Helpers de Interface e Renderização: Gere o mapeamento de cores por estado, a construção dos itens e a atualização dinâmica das colunas e contadores.

Construção da Interface Gráfica (GUI): Constrói o formulário Windows Forms responsivo com renderização personalizada (OwnerDraw) e eventos de rato (seleção, duplo clique para detalhes e Drag & Drop).

Handlers de Eventos e Regras de Negócio: Controla a validação de duplicados na inserção, atualização de registos, arquivamento lógico (Estado = 0) e eliminação definitiva.

Requisitos e Como Executar

Requisitos

Sistema Operativo Windows 10 / 11 ou Windows Server.

Windows PowerShell 5.1 (pré-instalado no Windows) ou PowerShell 7+.

.NET Framework (nativo no Windows).

Execução

Descarregue o ficheiro LogiKanban-PS.ps1.

Abra o PowerShell e navegue até à pasta onde guardou o ficheiro.

Caso a política de execução do sistema bloqueie scripts locais, execute o comando abaixo na sessão atual:

Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass


Inicie a aplicação:

.\LogiKanban-PS.ps1


Na primeira execução, será criada automaticamente a pasta KanbanEncomendas no seu Ambiente de Trabalho, contendo o ficheiro Encomendas_Kanban.csv e a subpasta Backups.
