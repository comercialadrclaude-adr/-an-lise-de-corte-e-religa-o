# Prompt: ligar um painel à pasta da Central de links

Cole o texto abaixo numa sessão do Claude Code aberta no repositório do painel. Troque o que estiver entre `<…>`.
Há duas versões: uma para os **painéis** e outra para a **Central de links**.

---

## 1. Para cada painel

```text
Quero que este painel deixe de ter o botão "Conectar pasta" e passe a usar a pasta
conectada na Central de links. Todos os painéis e a Central ficam no mesmo endereço
(https://comercialadrclaude-adr.github.io/...), então o navegador deixa eles dividirem
o armazenamento (IndexedDB) e a permissão da pasta.

Regras do armazenamento combinado (iguais em todos os repositórios, não mude os nomes):
- banco IndexedDB "aguas_central_pasta", versão 1, loja "pasta", chave "raiz";
- o valor é o FileSystemDirectoryHandle da pasta-raiz escolhida na Central
  (ex.: a raiz do OneDrive/SharePoint sincronizado).

O que fazer:
1. Remova o botão "📁 Conectar pasta", o <input webkitdirectory> e a função que chama
   showDirectoryPicker. Mantenha o "↻ Atualizar".
2. Ao abrir a página, leia o handle em aguas_central_pasta/pasta/raiz. Se o painel já
   guardava a pasta em outro banco próprio, use esse só como reserva, depois do da Central.
3. Com o handle, procure só pelo NOME das pastas (sem abrir arquivos), nível por nível,
   até 3 níveis abaixo, a subpasta deste painel: o nome, sem acento, maiúsculas, espaços
   ou pontuação, deve conter <palavras do nome, ex.: "pre" e "via" e "interior">, ou ser
   igual a um destes: <"Nome da pasta 1", "Nome da pasta 2">. Ignore pastas que começam
   com ".". Achou: leia só essa subpasta (e as subpastas dela). Não achou, ou a pasta-raiz
   já é a do painel: leia a pasta-raiz toda. Mostre um aviso "Pasta do painel encontrada:
   <caminho> — lendo só ela".
4. Permissão: chame queryPermission({mode:"read"}). Se for "granted", leia na hora.
   Se não, mostre um botão "▶ Carregar a pasta “<nome>”" que chama
   requestPermission({mode:"read"}) no clique (o navegador só pede com um clique), e
   também leia no primeiro clique em qualquer lugar da página.
5. Sem pasta na Central: mostre na tela inicial "Nenhuma pasta conectada na Central de
   links ainda. Abra a Central de links, conecte a pasta lá e volte a abrir este painel
   pelo link dela." Sem showDirectoryPicker (Firefox/Safari): avise para usar Chrome ou Edge.
6. Pasta renomeada ou movida (NotFoundError/NotReadableError): avise para conectar a
   pasta de novo na Central.
7. Atualize o texto "Como usar" da tela inicial e o README, suba a versão do site como as
   regras do repositório pedem, rode os testes e publique. Teste no navegador: sem nada em
   aguas_central_pasta a tela mostra o aviso; gravando um objeto {kind:"directory", name:"X"}
   em aguas_central_pasta/pasta/raiz e recarregando, aparece o botão "Carregar a pasta “X”".
```

---

> **30/12/2026:** todos os painéis da conta já foram ligados. O código comum é o `pasta-do-painel.js` (acha a subpasta pelo nome
> do painel, cuida da permissão, dos avisos e da data embaixo do nome) e é igual em todos os repositórios. Para um painel novo,
> copie esse arquivo e acrescente o painel na lista `PAINEIS`.

---

## 2. Para a Central de links

```text
Esta é a Central de links dos painéis (todos em https://comercialadrclaude-adr.github.io/...).
Quero que ela tenha o único botão "📁 Conectar pasta" dos painéis:

1. O botão chama showDirectoryPicker({ id: "central", mode: "read" }) e grava o handle no
   armazenamento combinado: banco IndexedDB "aguas_central_pasta", versão 1, loja "pasta",
   chave "raiz" (crie a loja no onupgradeneeded). Não mude esses nomes: os painéis leem
   exatamente esse lugar.
2. Chame navigator.storage.persist() para o navegador não apagar a pasta lembrada.
3. Mostre o nome da pasta conectada e um botão para trocar de pasta (grava por cima).
   Ao abrir a Central, se já houver pasta guardada, mostre "Pasta conectada: <nome>" e,
   se queryPermission não for "granted", um botão que chama requestPermission no clique.
   Oriente a marcar "Permitir em todas as visitas" no aviso do Chrome: assim os painéis
   abrem a pasta sozinhos.
4. Os links para os painéis são links normais (mesmo endereço), sem passar a pasta pela URL.
5. Só funciona no Chrome ou no Edge, em https. Avise no Firefox/Safari.
6. Atualize o README, rode os testes e publique.
```

---

### Por que funciona

O navegador guarda a pasta conectada e a permissão por **endereço base** (origem). Todos os sites do GitHub Pages da
conta ficam em `https://comercialadrclaude-adr.github.io`, então a Central e os painéis enxergam o mesmo banco
`aguas_central_pasta`. Se algum painel for publicado em outro endereço (outra conta ou domínio próprio), ele não enxerga
a pasta da Central.
