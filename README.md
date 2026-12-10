# Raio-X das Entregas

Programa simples para Windows. Ele abre a exportação **"carta de porte de entrega"** do JMS e monta a tabela dinâmica:

**Responsável pela entrega → Destinatário → Remessas**, separada por **dia**. O dia vem do "Horário de entrega".

- Clique no ▸ para abrir os destinatários e as remessas.
- Clique numa linha para ver os detalhes. Duplo clique numa remessa copia o número.
- Filtros: dia (com ◀ ▶ para andar de um dia para outro), "destinatário com pelo menos N remessas" e busca por nome ou remessa.
- **Exportar Excel** sai com duas abas: a tabela dinâmica e as remessas, do jeito que estiverem filtradas.
- O arquivo é lido **só no computador de quem usa**. Nada é enviado para fora.

## Baixar

Vá em **Releases**, à direita na página do repositório, e baixe o `RaioX_Entregas.exe` mais novo.

## Rodar sem o .exe

```
py -m pip install pandas openpyxl python-calamine
py raiox_entregas.py
```

## Atualizar

Edite o `raiox_entregas.py` aqui no GitHub e clique em **Commit**. A aba **Actions** gera o .exe novo sozinha, em uns 3 minutos, e ele aparece em Releases.

> Nunca suba planilhas com dados de clientes para este repositório: só o código.
