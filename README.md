# Gestão Funerárias — Machado + Caminhos de Luz

Aplicativo desktop em Python + PySide6 baseado no projeto da Funerária Machado.

## Fluxo de entrada

1. Ao abrir o programa, selecione ou crie o **perfil do usuário**.
2. Em seguida, escolha a empresa:
   - **Funerária Machado**
   - **Caminhos de Luz**
3. O painel é carregado com o banco e a identidade visual da empresa escolhida.

Os perfis são compartilhados entre as duas empresas, mas os dados dos atendimentos não.

## Funerária Machado

Mantém as principais funções do projeto original:

- Dashboard
- Atendimentos
- Calendário
- Financeiro
- Relatórios
- Configurações
- Usuários
- Backups
- Importação de Excel
- Cadastro, edição, exclusão e pagamentos
- Histórico por perfil

A interface continua no estilo dark/navy do projeto original.

## Caminhos de Luz

Usa a mesma estrutura de gestão, porém com identidade visual própria:

- Fundo claro
- Branco e creme
- Marrom pastel
- Elementos suaves e limpos

Além das funções de atendimento humano, existe uma aba exclusiva chamada **Crematório Pet**.

### Crematório Pet

Os registros PET são totalmente separados dos atendimentos humanos.

Campos principais:

- Nome do pet
- Espécie
- Raça
- Data do atendimento
- Nome do responsável
- Telefone
- Valor total
- Número de parcelas
- Observações

Funções:

- Criar atendimento PET
- Buscar atendimento PET
- Visualizar cadastro e histórico
- Editar
- Excluir
- Registrar pagamentos PET
- Visualizar total pago e saldo
- Visualizar recibos e observações de pagamento

Os pagamentos PET não aparecem no Financeiro dos atendimentos humanos.

## Bancos locais separados

Durante esta etapa o aplicativo usa SQLite local.

Arquivos criados automaticamente em:

```text
%APPDATA%\GestaoFunerarias\
```

Principais bancos:

```text
perfis.db
funeraria_machado.db
caminhos_de_luz.db
```

Isso impede que os atendimentos da Machado apareçam na Caminhos de Luz e vice-versa.

## Supabase

O Supabase antigo foi removido desta versão.

A integração com um **novo projeto Supabase** será feita na etapa final, depois de validar:
- telas;
- separação das empresas;
- cadastro PET;
- pagamentos;
- fluxo de usuários.

Veja também `SUPABASE_PROXIMA_ETAPA.txt`.

## Rodar pelo Python

```bat
python -m venv .venv
.venv\Scripts\activate
python -m pip install -r requirements.txt
python main.py
```

## Criar o executável

Execute:

```bat
build_exe.bat
```

O executável será criado em:

```text
dist\GestaoFunerarias.exe
```

## PDFs personalizados

A versão atual permite gerar PDF de qualquer atendimento humano da Funerária Machado ou Caminhos de Luz e também dos atendimentos do Crematório Pet.

- Botão **P / Gerar PDF** nas ações da tabela.
- Botão **Gerar PDF** dentro da visualização do atendimento.
- Tela de personalização com título, documentos/endereços, detalhes, resumo financeiro, histórico de pagamentos, observações e assinaturas.
- PDFs usam a identidade visual da empresa ativa.
- O usuário escolhe onde salvar e pode abrir o documento automaticamente após a geração.
- Pasta sugerida: `%APPDATA%\GestaoFunerarias\PDFs`.

A geração usa `reportlab`, já incluído em `requirements.txt` e no script de build do executável.
