# Apresenta

Monte uma sequência de PPTX, PDF, vídeos, imagens e sites e apresente tudo numa tela só. Não precisa de login, servidor nem banco de dados: seus arquivos ficam no próprio navegador.

## Usar sem instalar nada

Depois de publicado no GitHub Pages (veja abaixo), basta abrir o endereço. No Chrome ou Edge dá para clicar em **Instalar** e usar como aplicativo, inclusive sem internet.

### Publicar no GitHub Pages

1. Envie este projeto para o repositório (branch `main`).
2. No GitHub: **Settings → Pages → Source: GitHub Actions**.
3. A cada `push`, o workflow `.github/workflows/pages.yml` compila e publica sozinho.

## Rodar no computador

```bash
pnpm install
pnpm dev
```

Para gerar a versão final: `pnpm build` (a pasta `dist/` é um site estático).

## Atalhos na apresentação

| Tecla | Ação |
| --- | --- |
| `→` `↓` `Page Down` | próximo |
| `←` `↑` `Page Up` | anterior |
| `Ctrl` + `→` / `←` | próximo / anterior (inclusive quando há um site aberto) |
| `1`–`9` | ir para o item |
| `F` | tela cheia |

## Sites dentro da apresentação

O site abre na própria tela, com uma barra fina contendo os botões de voltar/avançar. Navegue à vontade e, ao terminar, use `Ctrl + →`.

Se o clique estiver dentro do site, o navegador envia as teclas para ele. Para voltar o controle, tire o mouse de cima do site ou clique na barra de cima. Alguns sites (Google, bancos, redes sociais) proíbem ser exibidos dentro de outra página. Para esses, use o botão de abrir em outra aba. Links do YouTube e do Vimeo são convertidos automaticamente para o formato que permite exibição.
