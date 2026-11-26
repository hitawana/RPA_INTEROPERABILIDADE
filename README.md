# RPA de Interoperabilidade Escolar — Conciliação de Matrículas Discentes (TOTVS × LEX)

Automação de Processos Robóticos (**RPA**) desenvolvida em **UiPath Studio (C# / .NET Windows)** para automatizar a conciliação cadastral de matrículas discentes entre um ERP acadêmico (**TOTVS**) e uma plataforma educacional web (**LEX**), promovendo interoperabilidade operacional, rastreabilidade por evidências e governança com revisão humana (*human-in-the-loop*) para casos ambíguos.

> **Aviso de Conformidade (LGPD) e Escopo de Execução Pública**
>
> Esta é a **versão pública sanitizada** do projeto desenvolvido em contexto de pesquisa aplicada / Trabalho de Conclusão de Curso (TCC). Por conformidade com a **Lei Geral de Proteção de Dados Pessoais (LGPD — Lei nº 13.709/2018)**, especialmente quanto à proteção de dados de crianças e adolescentes (Art. 14), **todos os dados reais de alunos, responsáveis, códigos de turma, credenciais, tokens de sessão, relatórios e capturas de tela foram removidos**.
>
> Como consequência intencional de *Privacy & Security by Design*, o robô **não executa ponta a ponta diretamente após o clone sem reconfiguração local** (planilha de configuração, credencial no Gerenciador de Credenciais do Windows e acesso autenticado à plataforma alvo). Toda a **arquitetura modular, regras de negócio, lógica de normalização, conciliação bidirecional, classificação de divergências e estrutura de seletores** permanecem íntegras para inspeção, validação no UiPath Studio, auditoria acadêmica e adaptação a outros ambientes.

---

## Sumário

- [Objetivo](#objetivo)
- [Arquitetura do Projeto](#arquitetura-do-projeto)
- [Fluxo de Conciliação e Regras de Negócio](#fluxo-de-conciliação-e-regras-de-negócio)
- [Estrutura de Diretórios](#estrutura-de-diretórios)
- [Pré-requisitos e Stack Tecnológica](#pré-requisitos-e-stack-tecnológica)
- [Configuração para Execução Local](#configuração-para-execução-local)
- [Artefatos de Saída e Auditoria](#artefatos-de-saída-e-auditoria)
- [Segurança e Conformidade com a LGPD](#segurança-e-conformidade-com-a-lgpd)
- [Publicação Acadêmica (CONCISTEC)](#publicação-acadêmica-concistec)
- [Licença](#licença)

---

## Objetivo

Em instituições de ensino, a ausência de integração nativa entre o sistema de gestão acadêmica (**ERP TOTVS**, considerado a *fonte única da verdade* das matrículas) e ambientes digitais de aprendizagem (**plataforma LEX**) gera divergências recorrentes de enturmação (alunos transferidos de turma que permanecem na turma antiga, alunos recém-matriculados ausentes na plataforma ou cadastros com grafia inconsistente).

Este projeto resolve o problema por meio de uma automação determinística que:
1. Lê e normaliza a base de matrículas exportada do ERP TOTVS.
2. Acessa a plataforma educacional, filtra a série configurada e itera automaticamente sobre cada turma.
3. Extrai a relação atual de discentes da turma na plataforma e compara bidirecionalmente com o TOTVS.
4. Classifica cada divergência em **remoção**, **inclusão** ou **revisão humana** (homônimos / sem correspondência).
5. Executa apenas alterações determinísticas seguras, captura evidências visuais de cada operação e consolida um relatório Excel para auditoria da secretaria escolar.

---

## Arquitetura do Projeto

O projeto adota uma separação clara em duas camadas orquestradas pelo ponto de entrada `Main.xaml`:

- **`Framework/`** — Infraestrutura, configuração externa, leitura/escrita de planilhas, autenticação, navegação web e encerramento de sessão.
- **`Process/`** — Regras de negócio puras (normalização Unicode, conciliação bidirecional, classificação), automação das ações corretivas (remoção e inclusão), registro de revisão humana e captura de evidências.

### Orquestrador (`Main.xaml`)

```mermaid
flowchart TD
    A["Main.xaml (Orquestrador)"] --> B["Framework/Init_Config.xaml<br/>Lê Data/Config.xlsx + Credencial Windows"]
    B --> C["Framework/Read_TOTVS.xaml<br/>Lê aba Sheet a partir de A4"]
    C --> D["Process/Normalize_TOTVS.xaml<br/>Normalização Unicode FormD + Upper"]
    D --> E["Filtro por SERIE configurada<br/>+ Criação de DataTables de auditoria"]
    E --> F["Framework/LoginLex.xaml<br/>Autenticação na plataforma alvo"]
    F --> G["Framework/Navigate_To_Turmas.xaml<br/>Acesso ao módulo de Turmas"]
    G --> H["Framework/Filter_Serie_Lex.xaml<br/>Filtro da série na interface web"]
    H --> I{"Loop por TURMA distinta<br/>no TOTVS"}

    I --> J["Framework/Open_Turma.xaml"]
    J --> K["Process/Extract_Lex_Data.xaml"]
    K --> L["Process/Normalize_Lex.xaml"]
    L --> M["Process/Compare_Data.xaml<br/>Conciliação Bidirecional"]
    M --> N["Process/Classify_Divergence.xaml<br/>Divergências vs. Revisão Humana"]
    N --> O["Process/Execute_Remove.xaml<br/>+ Process/Take_Evidence.xaml"]
    O --> P["Framework/Open_Turma.xaml<br/>(Re-entrada na turma)"]
    P --> Q["Process/Execute_Add.xaml<br/>+ Process/Take_Evidence.xaml"]
    Q --> R["Process/Register_Revision.xaml"]
    R --> I

    I -->|Fim das turmas| S["Framework/Write_Relatorio.xaml<br/>Gera Excel (Divergencias + Revisao)"]
    S --> T["Framework/Close_Session.xaml<br/>Encerra sessão"]
```

### Catálogo de Workflows

#### Camada `Framework/`

| Workflow | Responsabilidade |
| :--- | :--- |
| `Framework/Init_Config.xaml` | Carrega parâmetros de `Data/Config.xlsx` (aba `Config`), monta dinamicamente o caminho do relatório e recupera a senha de forma segura via **Gerenciador de Credenciais do Windows** (`GetSecureCredential`). |
| `Framework/Read_TOTVS.xaml` | Abre a planilha exportada do TOTVS em modo somente leitura e lê a aba `Sheet` a partir da célula `A4` (`Range["A4"]`). |
| `Framework/LoginLex.xaml` | Lê `UrlLex` de `Data/Config.xlsx`, abre o navegador Chrome e executa o fluxo de login com as credenciais recebidas em memória. |
| `Framework/Navigate_To_Turmas.xaml` | Navega pelo menu lateral da plataforma educacional até a listagem de turmas. |
| `Framework/Filter_Serie_Lex.xaml` | Aplica o filtro pela série configurada (`SerieAtualLex`) na listagem de turmas. |
| `Framework/Open_Turma.xaml` | Localiza e abre a tela de edição da turma em processamento (também reutilizado na re-entrada entre remoção e inclusão). |
| `Framework/Write_Relatorio.xaml` | Gera a planilha consolidada em `Output/` contendo as abas `Divergencias` e `Revisao`. |
| `Framework/Close_Session.xaml` | Encerra a janela/sessão do navegador ao término do processamento. |

#### Camada `Process/`

| Workflow | Responsabilidade |
| :--- | :--- |
| `Process/Normalize_TOTVS.xaml` | Normaliza `ALUNO` removendo acentuação/diacríticos (`NormalizationForm.FormD`), espaços excedentes e convertendo para maiúsculas; padroniza `SERIE`, `TURMA` e `SITUACAO_STATUS`. |
| `Process/Extract_Lex_Data.xaml` | Filtra por perfil `Aluno` na turma aberta e extrai a tabela de discentes vinculados (`dt_LexTurma`). |
| `Process/Normalize_Lex.xaml` | Aplica a mesma normalização Unicode (`FormD` + `Trim` + `ToUpper`) em `NOME_ALUNO_LEX` para pareamento exato. |
| `Process/Compare_Data.xaml` | Cruza `dt_LexTurma` com `dt_TurmaTotvs` e com a base global `dt_Totvs`, gerando três filas: `out_dtRemover`, `out_dtAdicionar` e `out_dtSemMatch`. |
| `Process/Classify_Divergence.xaml` | Popula `dt_Divergencias` (ações `REMOVER` e `INCLUIR`) e `dt_Revisao` (casos que exigem análise manual). |
| `Process/Execute_Remove.xaml` | Remove da turma na LEX os alunos presentes em `dt_Remover`, salva a alteração e aciona `Take_Evidence.xaml`. |
| `Process/Execute_Add.xaml` | Pesquisa e adiciona os alunos de `dt_Adicionar` com perfil `Aluno`; caso o aluno não apareça no autocomplete da plataforma, encaminha o registro para `dt_Revisao` em vez de falhar o lote. |
| `Process/Register_Revision.xaml` | Contabiliza e registra em log estruturado o volume de casos encaminhados para revisão humana na turma atual. |
| `Process/Take_Evidence.xaml` | Captura screenshot da operação concluída e salva em `Output/evidencias/<nome_evidencia>.png`. |

---

## Fluxo de Conciliação e Regras de Negócio

O núcleo decisório (`Process/Compare_Data.xaml` + `Process/Classify_Divergence.xaml`) segue uma política **conservadora e segura** contra exclusões indevidas:

| Cenário Identificado | Condição de Pareamento | Classificação | Ação Executada pelo Robô |
| :--- | :--- | :--- | :--- |
| **Conformidade** | Aluno está na turma da LEX e possui match único (`== 1`) na mesma turma do TOTVS | Sem divergência | Nenhuma alteração |
| **Aluno em turma errada** | Aluno está na turma da LEX, não pertence à turma atual no TOTVS, mas existe na base global `dt_Totvs` em outra turma | `REMOVER` (`Divergencias`) | Removido da turma atual via `Execute_Remove.xaml` + evidência PNG |
| **Aluno ausente na LEX** | Aluno consta na turma do TOTVS (`dt_TurmaTotvs`), mas não está na turma da LEX (`== 0`) | `INCLUIR` (`Divergencias`) | Incluído via `Execute_Add.xaml` com perfil `Aluno` + evidência PNG |
| **Homônimo / Ambíguo** | Mais de um registro (`> 1`) encontrado com o mesmo nome normalizado na turma | `Revisao` (humana) | **Não alterado automaticamente**; registrado na aba `Revisao` |
| **Sem correspondência no TOTVS** | Aluno presente na LEX não localizado em nenhuma turma da base TOTVS | `Revisao` (humana) | **Não removido automaticamente**; registrado na aba `Revisao` |
| **Ausente no autocomplete** | Aluno a incluir no TOTVS não possui conta ativa localizada no autocomplete da LEX | `Revisao` (humana) | Registrado na aba `Revisao` durante `Execute_Add.xaml` |

---

## Estrutura de Diretórios

```text
rpa-interoperabilidade-escolar/
├── Main.xaml                         # Orquestrador principal
├── project.json                      # Manifesto e dependências UiPath (C# / Windows)
├── project.uiproj                    # Metadados de projeto do UiPath Studio
├── entry-points.json                 # Definição do ponto de entrada
├── Framework/                        # Módulos de configuração, I/O e navegação web
│   ├── Init_Config.xaml
│   ├── Read_TOTVS.xaml
│   ├── LoginLex.xaml
│   ├── Navigate_To_Turmas.xaml
│   ├── Filter_Serie_Lex.xaml
│   ├── Open_Turma.xaml
│   ├── Write_Relatorio.xaml
│   └── Close_Session.xaml
├── Process/                          # Módulos de regra de negócio e execução
│   ├── Normalize_TOTVS.xaml
│   ├── Extract_Lex_Data.xaml
│   ├── Normalize_Lex.xaml
│   ├── Compare_Data.xaml
│   ├── Classify_Divergence.xaml
│   ├── Execute_Remove.xaml
│   ├── Execute_Add.xaml
│   ├── Register_Revision.xaml
│   └── Take_Evidence.xaml
├── Data/
│   ├── Config.example.xlsx           # Modelo de configuração (versionado)
│   ├── alunos_exemplo.xlsx           # Massa fictícia no schema TOTVS (versionado)
│   └── Config.xlsx                   # Configuração local real (IGNORADO pelo Git)
├── Output/
│   └── .gitkeep                      # Diretório de relatórios e evidências (conteúdo ignorado)
├── .objects/                         # Seletores do Object Repository (sem imagens)
├── .settings/                        # Configurações padrão de Debug/Design/Release do Studio
├── .gitignore                        # Regras DevSecOps contra vazamento de PII e caches
├── LICENSE                           # Licença do projeto
└── README.md                         # Documentação técnica
```

---

## Pré-requisitos e Stack Tecnológica

- **Sistema Operacional:** Windows 10 / 11 (compatibilidade `targetFramework: "Windows"`).
- **IDE / Runtime:** UiPath Studio `26.0+` (linguagem de expressões **C#**).
- **Navegador:** Google Chrome com a extensão oficial do UiPath habilitada.
- **Microsoft Excel:** instalado localmente (requerido por `ExcelApplicationCard` / `UiPath.Excel.Activities`).
- **Pacotes NuGet (`project.json`):**
  - `UiPath.System.Activities` (`[26.2.4]`)
  - `UiPath.UIAutomation.Activities` (`[25.10.30]`)
  - `UiPath.Excel.Activities` (`[3.5.0-preview]`)
  - `UiPath.Credentials.Activities` (`[3.1.1]`)
  - `UiPath.FlowchartBuilder.Activities` (`[1.1.2]`)

---

## Configuração para Execução Local

Como nenhum segredo ou dado institucional é versionado, siga os passos abaixo para executar ou adaptar o projeto localmente:

### 1. Cadastrar a Credencial no Gerenciador de Credenciais do Windows
1. Abra o **Painel de Controle → Gerenciador de Credenciais → Credenciais do Windows**.
2. Clique em **Adicionar uma credencial genérica**.
3. Preencha:
   - **Endereço na Internet ou na rede:** `RPA_LEX_Credentials` *(ou o nome escolhido na chave `CredentialTarget` do `Config.xlsx`)*
   - **Nome de usuário:** e-mail/login de acesso à plataforma
   - **Senha:** senha da conta de serviço/operador

### 2. Criar `Data/Config.xlsx` a partir do Modelo
Copie `Data/Config.example.xlsx` para `Data/Config.xlsx` (arquivo automaticamente ignorado pelo `.gitignore`) e preencha a aba **`Config`** com as colunas `Chave` e `Valor`:

| Chave | Exemplo de Valor | Descrição |
| :--- | :--- | :--- |
| `Habilitacao` | `SERIE EXEMPLO 1` | Nome exato da série na coluna `SERIE` do TOTVS (maiúsculo) |
| `SerieAtualLex` | `Serie Exemplo 1` | Rótulo exato da série no filtro da interface web da LEX |
| `TotvsPath` | `Data\alunos_exemplo.xlsx` | Caminho relativo da planilha de entrada exportada do TOTVS |
| `EvidenciasPath` | `Output\evidencias\` | Pasta de destino das capturas de tela de evidência |
| `UrlLex` | `https://sso.lex.education/` | URL base do portal educacional |
| `LoginLex` | `operador@exemplo.com` | E-mail de login (se deixado vazio, usa o `Username` da credencial Windows) |
| `CredentialTarget` | `RPA_LEX_Credentials` | Nome exato da credencial genérica no Gerenciador de Credenciais do Windows |

### 3. Preparar a Planilha de Entrada (`Data/*.xlsx`)
O workflow `Framework/Read_TOTVS.xaml` espera o formato padrão da exportação TOTVS:
- **Aba:** `Sheet`
- **Linhas 1–3:** cabeçalho/filtros de relatório TOTVS
- **Linha 4 (`A4:AC4`):** linha de títulos das colunas (`CURSO`, `SERIE`, `TURMA`, `RA`, `ALUNO`, `TIPO_MATRICULA`, `SITUACAO_STATUS`, campos de responsáveis e `QTDE Total`), sendo obrigatórias para o processamento as colunas `SERIE`, `TURMA`, `ALUNO` e `SITUACAO_STATUS`.

> Consulte `Data/alunos_exemplo.xlsx` para visualizar o layout exato preenchido exclusivamente com registros fictícios.

### 4. Abrir e Validar no UiPath Studio
1. Abra `project.json` no UiPath Studio e aguarde a restauração automática das dependências.
2. Execute **Validate Project** para confirmar a integridade dos workflows.
3. Caso utilize em outra instância ou versão da interface web, revise os seletores do Object Repository (`.objects/`) conforme necessário.

---

## Artefatos de Saída e Auditoria

Ao final de cada execução, o robô gera localmente em `Output/` (diretório ignorado pelo Git):

- **Relatório consolidado:** `Output/relatorio_<Habilitacao>_<yyyyMMdd>.xlsx`
  - **Aba `Divergencias`:** `Aluno`, `Serie`, `Turma_TOTVS`, `Turma_LEX`, `Situacao_Matricula`, `Classificacao` (`REMOVER` / `INCLUIR`), `Observacao`.
  - **Aba `Revisao`:** `Aluno`, `Turma_LEX`, `Situacao_Matricula`, `Motivo`, `Observacao`.
- **Evidências visuais:** `Output/evidencias/*.png`, capturadas automaticamente após cada operação efetiva de remoção ou inclusão na plataforma.

---

## Segurança e Conformidade com a LGPD

Este repositório aplica práticas de **DevSecOps** voltadas à proteção de dados pessoais:
- **Zero PII versionado:** bases reais do TOTVS, relatórios de saída e evidências reais ficam permanentemente bloqueados no `.gitignore`.
- **Zero credenciais no código:** senhas nunca são armazenadas em `.xaml` ou `.xlsx`; são recuperadas em tempo de execução via `UiPath.Credentials.Activities` (Windows Credential Manager).
- **Zero artefatos visuais/sessão residuais:** `.screenshots/`, `.storage/`, `.local/`, `.objects/**/.images/`, atributos `ImageBase64`/`InformativeScreenshot` e tokens JWT foram completamente expurgados.
- **Histórico Git limpo:** repositório iniciado do zero (`git init`) após auditoria automatizada de zero achados, sem herança de commits antigos.

---

## Publicação Acadêmica (CONCISTEC 2026)

Este projeto integra a pesquisa aplicada publicada nos anais do **CONCISTEC 2026**:

> ARAÚJO, Hitawana da Silva; SILVA, Wildemarkes de Almeida da. **RPA como Estratégia de Interoperabilidade entre Sistemas de Gestão Escolar e Plataformas Educacionais Digitais**. In: *Anais do 15º Congresso Científico da Semana Nacional de Ciência e Tecnologia no IFSP (CONCISTEC 2026)*. Bragança Paulista, SP, 21–22 out. 2026. ISSN 2178-9940.

---

## Licença

Este projeto é distribuído sob a **Licença MIT** — consulte o arquivo [`LICENSE`](./LICENSE) para detalhes.

