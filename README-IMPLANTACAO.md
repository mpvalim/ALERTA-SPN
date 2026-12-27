# ALERTA-SPN — implantação no Render e incorporação no Google Sites

## Arquitetura

- **GitHub:** repositório do código-fonte e histórico de versões.
- **Render:** execução da aplicação Python/Flask.
- **Google Sites:** página institucional que incorpora a aplicação publicada no Render.

O GitHub Pages não executa o backend Flask; por isso, o Render é necessário nesta arquitetura.

## Publicar no GitHub

1. Entre no GitHub e crie um repositório chamado `ALERTA-SPN`.
2. Se o repositório for público, lembre-se de que todo o código ficará visível. Não envie arquivos `.env`, senhas, tokens ou dados privados.
3. Envie o conteúdo desta pasta para a raiz do repositório.
4. Confirme que `app.py`, `config.py`, `search.py`, `taxon_match.py`, `requirements.txt`, `Procfile`, `render.yaml` e as pastas `harvesters/` e `templates/` estão na raiz/estrutura correta.

## Criar o serviço no Render

1. Acesse https://render.com/ e entre/crie uma conta.
2. Escolha **New +** → **Blueprint** (ou conecte o repositório e crie um Web Service usando o `render.yaml`).
3. Autorize o acesso ao repositório `ALERTA-SPN`.
4. O Render deverá reconhecer o `render.yaml`. Confira o serviço `alerta-spn` e confirme a implantação.
5. A variável `SECRET_KEY` será gerada automaticamente pela configuração. Não a publique nem a compartilhe.
6. Ao terminar, abra a URL `https://SEU-SERVICO.onrender.com/healthz`. A resposta esperada é `{"status":"ok"}`.
7. Abra a URL principal do serviço e faça uma busca de teste.

## Incorporar no Google Sites

1. Abra o Google Sites e edite a página desejada.
2. Selecione **Inserir** → **Incorporar** → **Por URL**.
3. Cole a URL principal do serviço Render (não a URL `/healthz`).
4. Ajuste a largura e a altura do quadro incorporado e publique o site.

Se a incorporação por URL não for aceita, use **Incorporar código** com um iframe apontando para a URL HTTPS do serviço Render.

## Observações

- O plano gratuito do Render pode suspender o serviço após um período sem tráfego; a primeira visita depois da suspensão pode demorar para carregar.
- O Render executa o Flask; o GitHub apenas armazena o código e aciona novas implantações quando configurado para isso.
- A aplicação continua sem banco de dados persistente, conforme o comportamento do projeto original.
- A rota `/healthz` verifica apenas se a aplicação Flask está respondendo; não testa a disponibilidade da API OpenAlex.
- O arquivo `Procfile` permanece para compatibilidade com plataformas que reconhecem esse formato.
