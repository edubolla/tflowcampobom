# Sorteador Black TFLOW

Site estático para sortear comentários do Instagram pelo número da linha da planilha. Sem servidor e sem banco de dados: a planilha é lida somente no navegador.

## Para o cliente testar

https://tflowcampobom.vercel.app/?teste abre direto na tela do sorteio, com participantes fictícios e o aviso "Simulação".

## Lista pronta com senha

`/black2026` abre o sorteio com a lista já carregada, criptografada (PBKDF2 + AES-GCM). O arquivo `black2026.enc.json` **não vai para o GitHub**: publique com `vercel deploy --prod`. Um deploy feito a partir do GitHub não teria a lista.

## Como usar

1. Abra o site e carregue a planilha (`.xlsx`, `.xls` ou `.csv`) com **usuário, comentário e data e hora**.
2. Confira as colunas e informe os perfis que não podem participar.
3. Baixe a lista de conferência e revise quem ficou de fora.
4. Abra a tela do sorteio, aperte `F` para tela cheia, inicie a gravação e aperte `Espaço`.
5. Confira cada sorteado. Se não cumprir as regras, use **Anular e sortear de novo**.
6. No fim, salve a imagem e o comprovante **antes de fechar a página** (o resultado não fica guardado).

## Regras

- O número sorteado é o número da linha no Excel. Linhas inválidas apenas não concorrem.
- Não reordene nem filtre a planilha depois de exportada.
- Por padrão, concorre todo comentário que marca um amigo (a própria marcação e as da loja não contam).
- O prazo (18/11/2026 9h00 a 25/11/2026 23h59, Brasília) e o limite de uma vez por amigo são opções desligadas por padrão. O regulamento publicado prevê as duas (itens 2.2 e 4.2).
- O comprovante registra os critérios aplicados.
- A conferência de seguir, curtir, compartilhar, grupo VIP, idade, residência e perfis falsos é manual.
- Sorteio com `crypto.getRandomValues`, sem viés. A mesma pessoa não é sorteada duas vezes.
- Cada resultado é definido antes da animação, que apenas o revela. Anulações ficam no comprovante.
- O comprovante traz o SHA-256 do arquivo, para conferir que a lista não mudou.

## Desenvolvimento

```bash
python3 -m http.server 4173
```

```bash
node test.js
```

**Não coloque planilhas de participantes neste repositório.**
