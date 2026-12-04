# 3º Dia de Jogos — agenda da quadra

Um site de uma página (GitHub Pages) que salva tudo numa Planilha Google (Apps Script).

- **Jogador:** escolhe o nome, toca nos horários em que pode jogar e salva.
- **Organizador** (`seusite/#admin`, com senha): vê os jogos em que os dois jogadores têm horário em comum, com um horário sugerido, e confirma. Depois lança o placar e desmarca jogos em caso de chuva.
- **Todo mundo:** agenda dos jogos marcados e tabela (grupos + mata-mata). A chave se preenche sozinha com os resultados.

Sem `API_URL` configurada, o site abre em **modo demonstração** com dados de exemplo.

## 1. Planilha + Apps Script (uns 10 min)

1. Crie uma Planilha Google nova.
2. Vá em **Extensões → Apps Script**, apague o conteúdo de `Code.gs` e cole o `Code.gs` deste projeto. Salve.
3. No seletor de funções escolha **setup** e clique em **Executar**. Autorize com sua conta. Isso cria as abas.
4. Clique em **Implantar → Nova implantação → (engrenagem) App da Web**:
   - Executar como: **Eu**
   - Quem pode acessar: **Qualquer pessoa**
5. Copie a URL que termina em `/exec`.

> Se mudar o `Code.gs` depois, use **Implantar → Gerenciar implantações → editar → Nova versão** para manter a mesma URL.

## 2. Preencher a planilha

| Aba | O que colocar |
|---|---|
| **Config** | `ADMIN_SENHA` (troque!), `INICIO` e `FIM` (AAAA-MM-DD), horários de seg–sex, sábado e domingo separados por vírgula. |
| **Jogadores** | Nome · Campeonato · Grupo (A, B, C…). Os jogos de grupo (todos contra todos) são gerados sozinhos. |
| **Chave** | Mata-mata de cada campeonato, em ordem. Já vem preenchida com a chave do Intermediário. |
| **Bloqueios** | Data + Hora para tirar um horário da quadra, ou só a Data para fechar o dia inteiro. |
| **Jogos** | Preenchida pelo site (horário marcado e placar). Dá pra corrigir à mão. |
| **Disponibilidade** | Preenchida pelo site. |

### Códigos da aba Chave

| Código | Significa |
|---|---|
| `1A` | 1º colocado do grupo A |
| `2A` | 2º colocado do grupo A |
| `M1`, `M2`, `M3` | 1º, 2º, 3º melhor segundo colocado (só sai quando todos os grupos terminam) |
| `V:QF1` | vencedor do jogo QF1 |
| um nome | o próprio jogador (útil pra resolver um empate na mão) |

Nomes de jogo: `QF1…` = Quartas, `SF1…` = Semi, `F` = Final (na final o placar é em sets).

**Classificação:** vitórias, depois games vencidos, depois saldo de games (o game extra de desempate conta). Quem vence os 2 jogos do grupo já é 1º garantido e o jogo seguinte libera na hora.

**Cuidado:** os jogos são identificados pelo nome dos jogadores. Evite renomear alguém depois que o campeonato começar.

## 3. Publicar no GitHub Pages

1. Em `index.html`, cole a URL na linha `const API_URL = '';`
2. Crie um repositório, suba o `index.html` e ative **Settings → Pages → Deploy from branch → main / (root)**.
3. Mande o link no grupo. O organizador entra em `…/#admin`.
