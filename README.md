# Painel web WARDIP

Painel Streamlit para acompanhar as formações WARDIP, o programa Startup e o seguimento aos seis meses na Guiné-Bissau. As análises apresentam dados agregados por género e situação de deficiência.

## Publicar no Streamlit Community Cloud

1. Coloque o conteúdo desta pasta na raiz do repositório no GitHub, incluindo `.gitignore` e `.streamlit/config.toml`.
2. No Streamlit Community Cloud, selecione o repositório e indique `streamlit_app.py` como ficheiro principal. As dependências estão em `requirements.txt`. Use Python 3.11 ou mais recente.
3. Em **Advanced settings → Secrets**, configure `KOBO_TOKEN = "valor-do-token"` com o token do Kobo.
4. Nas definições de partilha, deixe a aplicação privada e convide a equipa. Os ficheiros Excel de acompanhamento incluem dados individuais de participantes.
5. Abra o link publicado, escolha **Formações e seguimento** ou **Startup** e clique em **Atualizar dados** na área que quer consultar.

Se estiver a atualizar um repositório que já contém `NAO_APAGAR_COMPONENTES_DO_SISTEMA`, remova essa pasta antiga do repositório no mesmo commit que adiciona `wardip`. Mantenha `streamlit_app.py` na raiz. Se o alojamento tiver um ficheiro privado de decisões da ODC, copie-o para o novo caminho abaixo.

Esta pasta inclui os dois formulários de referência usados para carregar o catálogo dos cursos. O servidor cria os ficheiros de trabalho na primeira atualização. As decisões históricas são opcionais. Se a equipa precisar delas, configure em privado o ficheiro `wardip/data/controlo/decisoes_odc.xlsx` no servidor. Dedique armazenamento persistente aos ficheiros de trabalho e aos retornos da ODC.

Referências oficiais para [publicar a aplicação](https://docs.streamlit.io/deploy/streamlit-community-cloud/deploy-your-app/deploy), [configurar o token](https://docs.streamlit.io/deploy/streamlit-community-cloud/deploy-your-app/secrets-management) e [dar acesso à equipa](https://docs.streamlit.io/deploy/streamlit-community-cloud/share-your-app#share-your-private-app).

## Utilizar o painel

- **Formações e seguimento** reúne inscrições e conclusões das formações, níveis, competências digitais, alertas e entrevistas de seguimento aos seis meses. As recusas de participação ficam fora dos indicadores das entrevistas. Nesta área também pode consultar os **Ficheiros ODC e Excel** e guardar o retorno preenchido.
- **Startup** mostra os registos do programa por pessoa, projeto e edição, com os indicadores de perfil dos inscritos.
- O botão **Atualizar dados** consulta apenas os formulários Kobo da atividade selecionada. Cada atividade mostra a sua data de atualização.
- Para baixar o PDF da atividade, entre em **Relatório PDF**, escolha o período e clique em **Preparar PDF**. O ficheiro inclui apenas a atividade selecionada e traz o nome da atividade e o período no nome.

## Testar localmente

```text
python -m pip install -r requirements.txt
python -m streamlit run streamlit_app.py --server.address 127.0.0.1
```

Abra [localhost:8501](http://localhost:8501). Para consultar o Kobo no teste local, defina a variável de ambiente `KOBO_TOKEN` ou guarde o token em `wardip/data/kobo_token.local`. O `.gitignore` exclui esse ficheiro, a base operacional e os relatórios gerados.
