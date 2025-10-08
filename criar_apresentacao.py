#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Script para criar apresentação PowerPoint sobre Plataforma EAD
Baseado no arquivo estrutura_apresentacao_ead.txt
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor

def create_presentation():
    """Cria a apresentação PowerPoint completa"""
    
    # Carrega o template
    prs = Presentation('template.pptx')
    
    # Slide 1: CAPA
    slide = prs.slides.add_slide(prs.slide_layouts[0])  # Layout de título
    title = slide.shapes.title
    subtitle = slide.placeholders[1]
    
    title.text = "Plataforma de Ensino à Distância"
    subtitle.text = "Arquitetura em Camadas - Solução com Diagramas UML\nCenário 1 - Plataforma EaD\n\n[Seu Nome/Turma/Data]"
    
    # Slide 2: O PROBLEMA
    slide = prs.slides.add_slide(prs.slide_layouts[1])  # Layout título e conteúdo
    title = slide.shapes.title
    title.text = "O Problema"
    
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "Cenário:"
    
    p = tf.add_paragraph()
    p.text = '"Uma universidade deseja desenvolver uma plataforma de ensino à distância (EaD) própria para atender a uma crescente demanda de cursos online."'
    p.level = 0
    p.space_after = Pt(14)
    
    p = tf.add_paragraph()
    p.text = "Requisitos Identificados:"
    p.space_before = Pt(14)
    
    requisitos = [
        "Suportar diferentes tipos de conteúdo (vídeos, textos, quizzes)",
        "Interação em tempo real (chat, fóruns)",
        "Escalabilidade para suportar grande número de estudantes",
        "Gestão de cursos, atividades e notas",
        "Segurança e controle de acesso"
    ]
    
    for req in requisitos:
        p = tf.add_paragraph()
        p.text = req
        p.level = 1
    
    # Slide 3: NOSSA SOLUÇÃO
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Nossa Solução - Arquitetura em Camadas"
    
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "Por que Arquitetura em Camadas?"
    
    solucoes = [
        "Escalabilidade: Camadas podem ser escaladas independentemente",
        "Manutenibilidade: Facilita atualizações e correções isoladas",
        "Organização: Separação clara de responsabilidades",
        "Performance: Cache, balanceamento de carga e replicação de dados",
        "Segurança: Isolamento entre camadas e controle de acesso"
    ]
    
    for sol in solucoes:
        p = tf.add_paragraph()
        p.text = sol
        p.level = 1
    
    # Slide 4: VISÃO GERAL DA SOLUÇÃO
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Visão Geral da Solução"
    
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "Componentes Principais:"
    
    componentes = [
        "Frontend Web/Mobile: Interface para professores e alunos",
        "Backend (API): Lógica de negócio e orquestração",
        "Serviços em Tempo Real: Chat e notificações via WebSocket",
        "Streaming de Vídeo: Lives e aulas gravadas",
        "Armazenamento: Banco de dados + Object Storage (S3)",
        "Processamento Assíncrono: Workers para tarefas em background",
        "Segurança: Cloudflare WAF/DDoS + JWT Authentication"
    ]
    
    for comp in componentes:
        p = tf.add_paragraph()
        p.text = comp
        p.level = 1
    
    # Slide 5: DIAGRAMA DE COMPONENTES
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Diagrama de Componentes - Estrutura Lógica"
    
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "O que este diagrama mostra:"
    
    items = [
        "Organização lógica dos componentes do sistema",
        "Interfaces e dependências entre componentes",
        "Separação por responsabilidades (camadas)"
    ]
    
    for item in items:
        p = tf.add_paragraph()
        p.text = item
        p.level = 1
    
    p = tf.add_paragraph()
    p.text = "\nPerfis de Usuário:"
    p.level = 0
    p.space_before = Pt(14)
    
    perfis = [
        "Professor: Dashboard, gestão de notas e atividades",
        "Aluno: Dashboard, visualização e calendário",
        "Secretaria: Biblioteca de conteúdos"
    ]
    
    for perfil in perfis:
        p = tf.add_paragraph()
        p.text = perfil
        p.level = 1
    
    p = tf.add_paragraph()
    p.text = "\n[INSERIR IMAGEM: DiagramaDeComponentes-1.jpg]"
    p.level = 0
    
    # Slide 6: CAMADA DE APRESENTAÇÃO
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Componentes - Camada de Apresentação"
    
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "Interfaces de Usuário (UI):"
    
    uis = [
        "LoginUI: Autenticação com JWT",
        "ProfessorDashboardUI: Gestão de turmas e notas",
        "AlunoDashboardUI: Acesso a conteúdos e calendário",
        "SecretariaBibliotecaUI: Gestão de materiais didáticos"
    ]
    
    for ui in uis:
        p = tf.add_paragraph()
        p.text = ui
        p.level = 1
    
    p = tf.add_paragraph()
    p.text = "\nComunicação: REST API usando DTOs para transferência de dados"
    p.level = 0
    p.space_before = Pt(14)
    
    # Slide 7: CAMADA DE SERVIÇOS
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Componentes - Camada de Serviços"
    
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "Serviços de Negócio:"
    
    servicos = [
        "AuthService: Autenticação e autorização",
        "NotasService: Gestão de notas e avaliações",
        "ProfessorService: Funcionalidades para professores",
        "ComunicaçãoService: Mensagens e notificações",
        "ConteúdoService: Gestão de materiais (vídeos, textos, quizzes)",
        "AtividadesService: Gestão de tarefas e prazos",
        "SecretariaService: Funcionalidades administrativas"
    ]
    
    for servico in servicos:
        p = tf.add_paragraph()
        p.text = servico
        p.level = 1
    
    p = tf.add_paragraph()
    p.text = "\nObjetivo: Orquestrar regras de negócio e coordenar componentes"
    p.level = 0
    p.space_before = Pt(14)
    
    # Slide 8: CAMADA DE NEGÓCIOS
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Componentes - Camada de Negócios"
    
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "Casos de Uso Implementados:"
    
    casos_uso = [
        "GestãoUsuários: CRUD de professores, alunos e secretaria",
        "GestãoNotas: Lançamento e consulta de notas",
        "GestãoConteúdos: Upload e organização de materiais",
        "GestãoAtividades: Criação e acompanhamento",
        "Comunicação: Chat, fóruns e notificações",
        "Notificação: Alertas sobre prazos e novidades",
        "Secretaria: Gestão administrativa"
    ]
    
    for caso in casos_uso:
        p = tf.add_paragraph()
        p.text = caso
        p.level = 1
    
    # Slide 9: CAMADA DE PERSISTÊNCIA
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Componentes - Camada de Persistência"
    
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "Repositories (Padrão Repository):"
    
    repositories = [
        "NotaRepository: Persistência de notas",
        "UsuarioRepository: Dados de usuários",
        "ConteudoRepository: Metadados de conteúdos",
        "AtividadeRepository: Atividades e prazos",
        "DocumentoRepository: Documentos e materiais"
    ]
    
    for repo in repositories:
        p = tf.add_paragraph()
        p.text = repo
        p.level = 1
    
    p = tf.add_paragraph()
    p.text = "\nInfraestrutura:"
    p.level = 0
    p.space_before = Pt(14)
    
    infraestrutura = [
        "PostgreSQL: Banco de dados relacional",
        "S3Storage: Armazenamento de vídeos, PDFs, imagens",
        "Kafka: Mensageria para eventos assíncronos",
        "RedisCache: Cache para performance",
        "EmailAdapter: Integração com serviço de e-mail"
    ]
    
    for infra in infraestrutura:
        p = tf.add_paragraph()
        p.text = infra
        p.level = 1
    
    # Slide 10: DIAGRAMA DE IMPLANTAÇÃO
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Diagrama de Implantação - Infraestrutura Física"
    
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "O que este diagrama mostra:"
    
    items = [
        "Distribuição física dos componentes na nuvem",
        "Nós de execução e conectividade",
        "Protocolos de comunicação utilizados"
    ]
    
    for item in items:
        p = tf.add_paragraph()
        p.text = item
        p.level = 1
    
    p = tf.add_paragraph()
    p.text = "\nCamadas:"
    p.level = 0
    p.space_before = Pt(14)
    
    camadas = [
        "Clientes (Web/Mobile)",
        "Segurança (Cloudflare + Load Balancer)",
        "Backend e Serviços",
        "Persistência (Dados)"
    ]
    
    for idx, camada in enumerate(camadas, 1):
        p = tf.add_paragraph()
        p.text = f"{idx}. {camada}"
        p.level = 1
    
    p = tf.add_paragraph()
    p.text = "\n[INSERIR IMAGEM: DiagramadeImplantacao-2.jpg]"
    p.level = 0
    
    # Slide 11: CAMADA 1 - CLIENTES
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Implantação - Camada 1: Clientes"
    
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "Dispositivos dos Usuários:"
    
    dispositivos = [
        "Cliente Web (Browser): Aplicação React/Vue",
        "Cliente Mobile (Android/iOS): Aplicação Flutter/React Native"
    ]
    
    for disp in dispositivos:
        p = tf.add_paragraph()
        p.text = disp
        p.level = 1
    
    p = tf.add_paragraph()
    p.text = "\nComunicação: HTTPS com autenticação JWT para segurança"
    p.level = 0
    p.space_before = Pt(14)
    
    p = tf.add_paragraph()
    p.text = "\n✓ Atende requisito: Acesso multiplataforma para estudantes"
    p.level = 0
    
    # Slide 12: CAMADA 2 - SEGURANÇA
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Implantação - Camada 2: Segurança e Roteamento"
    
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "Cloudflare (Primeira Linha de Defesa):"
    
    cloudflare = [
        "WAF (Web Application Firewall): Proteção contra ataques",
        "DDoS Protection: Mitigação de ataques distribuídos",
        "CDN: Cache de conteúdo estático para performance"
    ]
    
    for cf in cloudflare:
        p = tf.add_paragraph()
        p.text = cf
        p.level = 1
    
    p = tf.add_paragraph()
    p.text = "\nLoad Balancer:"
    p.level = 0
    p.space_before = Pt(14)
    
    load_balancer = [
        "Distribuição de carga entre múltiplas instâncias",
        "Alta disponibilidade e redundância"
    ]
    
    for lb in load_balancer:
        p = tf.add_paragraph()
        p.text = lb
        p.level = 1
    
    p = tf.add_paragraph()
    p.text = "\n✓ Atende requisito: Escalabilidade e segurança"
    p.level = 0
    
    # Slide 13: CAMADA 3 - BACKEND
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Implantação - Camada 3: Backend e Serviços"
    
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "Servidor de Aplicação (Kubernetes/Docker):"
    
    servidor = [
        "Backend LMS: Spring Boot com serviços REST",
        "Worker Background: Processamento assíncrono",
        "Cache (Redis): Sessões e notificações em tempo real",
        "Message Broker (Kafka): Eventos assíncronos"
    ]
    
    for serv in servidor:
        p = tf.add_paragraph()
        p.text = serv
        p.level = 1
    
    p = tf.add_paragraph()
    p.text = "\nComponentes para Requisitos Específicos:"
    p.level = 0
    p.space_before = Pt(14)
    
    componentes_req = [
        "Chat em Tempo Real: WebSocket para interação instantânea",
        "Streaming: Media Server para transmissão de aulas"
    ]
    
    for comp in componentes_req:
        p = tf.add_paragraph()
        p.text = comp
        p.level = 1
    
    p = tf.add_paragraph()
    p.text = "\n✓ Atende requisito: Interação em tempo real (chat, fóruns)"
    p.level = 0
    
    # Slide 14: CAMADA 4 - DADOS
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Implantação - Camada 4: Dados"
    
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "Banco de Dados PostgreSQL:"
    
    postgres = [
        "Master: Operações de escrita",
        "Replica (Slave): Operações de leitura (escalabilidade)",
        "PgBouncer: Pooling de conexões para otimização"
    ]
    
    for pg in postgres:
        p = tf.add_paragraph()
        p.text = pg
        p.level = 1
    
    p = tf.add_paragraph()
    p.text = "\nObject Storage (S3/GCP Bucket):"
    p.level = 0
    p.space_before = Pt(14)
    
    storage = [
        "Armazenamento de vídeos, PDFs, imagens",
        "Streaming eficiente de conteúdo"
    ]
    
    for st in storage:
        p = tf.add_paragraph()
        p.text = st
        p.level = 1
    
    p = tf.add_paragraph()
    p.text = "\n✓ Atende requisito: Diferentes tipos de conteúdo (vídeos, textos, quizzes)"
    p.level = 0
    
    # Slide 15: FLUXO DE REQUISIÇÃO
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Fluxo de Uma Requisição"
    
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "Exemplo: Aluno Acessando Aula em Vídeo"
    
    fluxo = [
        "Aluno acessa via browser → HTTPS + JWT",
        "Cloudflare valida e filtra requisição → CDN cache",
        "Load Balancer distribui para Backend",
        "Backend autentica e consulta metadados (PostgreSQL Replica)",
        "Backend retorna URL do vídeo no S3",
        "Aluno faz streaming direto do S3 via CDN",
        "Worker registra evento de visualização no Kafka",
        "Notificações atualizadas no Redis (progresso do curso)"
    ]
    
    for idx, item in enumerate(fluxo, 1):
        p = tf.add_paragraph()
        p.text = f"{idx}. {item}"
        p.level = 1
    
    # Slide 16: ESCALABILIDADE
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Escalabilidade da Solução"
    
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "Como a arquitetura suporta grande número de estudantes:"
    
    escalabilidade = [
        "Horizontal Scaling: Múltiplas instâncias do Backend no Kubernetes",
        "Load Balancer: Distribui carga entre servidores",
        "Database Replica: Leituras distribuídas (Master/Slave)",
        "CDN (Cloudflare): Cache próximo aos usuários",
        "Redis Cache: Reduz consultas ao banco de dados",
        "S3/Object Storage: Armazenamento escalável e distribuído",
        "Kafka: Processamento assíncrono sem bloquear requisições"
    ]
    
    for esc in escalabilidade:
        p = tf.add_paragraph()
        p.text = f"✓ {esc}"
        p.level = 1
    
    # Slide 17: INTERAÇÃO TEMPO REAL
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Interação em Tempo Real"
    
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "Como atendemos o requisito de chat e fóruns:"
    
    p = tf.add_paragraph()
    p.text = "\nChat WebSocket Server:"
    p.level = 0
    p.space_before = Pt(14)
    
    websocket = [
        "Conexão persistente bidirecional para mensagens instantâneas",
        "Baixa latência para comunicação em tempo real",
        "Persistência no banco de dados de chat"
    ]
    
    for ws in websocket:
        p = tf.add_paragraph()
        p.text = ws
        p.level = 1
    
    p = tf.add_paragraph()
    p.text = "\nRedis para Presença:"
    p.level = 0
    p.space_before = Pt(14)
    
    redis_presenca = [
        "Lista de usuários online",
        "Status de leitura de mensagens"
    ]
    
    for rp in redis_presenca:
        p = tf.add_paragraph()
        p.text = rp
        p.level = 1
    
    p = tf.add_paragraph()
    p.text = "\nKafka para Histórico:"
    p.level = 0
    p.space_before = Pt(14)
    
    kafka_hist = [
        "Eventos de mensagens processados assincronamente",
        "Notificações push para usuários offline"
    ]
    
    for kh in kafka_hist:
        p = tf.add_paragraph()
        p.text = kh
        p.level = 1
    
    # Slide 18: GESTÃO DE CONTEÚDOS
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Gestão de Conteúdos Diversos"
    
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "Como suportamos vídeos, textos e quizzes:"
    
    p = tf.add_paragraph()
    p.text = "\nS3/Object Storage:"
    p.level = 0
    p.space_before = Pt(14)
    
    s3_items = [
        "Vídeos: Streaming otimizado com CDN",
        "PDFs/Documentos: Download rápido",
        "Imagens: Otimizadas e cacheadas"
    ]
    
    for s3 in s3_items:
        p = tf.add_paragraph()
        p.text = s3
        p.level = 1
    
    p = tf.add_paragraph()
    p.text = "\nPostgreSQL:"
    p.level = 0
    p.space_before = Pt(14)
    
    postgres_items = [
        "Metadados de conteúdos (título, descrição, tipo)",
        "Estrutura de quizzes (perguntas, respostas, pontuação)",
        "Relacionamento entre conteúdo e cursos"
    ]
    
    for pg in postgres_items:
        p = tf.add_paragraph()
        p.text = pg
        p.level = 1
    
    p = tf.add_paragraph()
    p.text = "\nBackend Services:"
    p.level = 0
    p.space_before = Pt(14)
    
    backend_items = [
        "ConteúdoService: Gerencia upload e organização",
        "AtividadesService: Gestão de quizzes e avaliações"
    ]
    
    for bi in backend_items:
        p = tf.add_paragraph()
        p.text = bi
        p.level = 1
    
    # Slide 19: SEGURANÇA
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Segurança da Plataforma"
    
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "Medidas de Segurança Implementadas:"
    
    p = tf.add_paragraph()
    p.text = "\nCamada 1 - Edge:"
    p.level = 0
    p.space_before = Pt(14)
    
    edge = [
        "Cloudflare WAF protege contra OWASP Top 10",
        "DDoS mitigation em múltiplas camadas (L3/L4/L7)"
    ]
    
    for e in edge:
        p = tf.add_paragraph()
        p.text = e
        p.level = 1
    
    p = tf.add_paragraph()
    p.text = "\nCamada 2 - Autenticação:"
    p.level = 0
    p.space_before = Pt(10)
    
    auth = [
        "JWT (JSON Web Token) para sessões stateless",
        "AuthService centralizado para controle de acesso"
    ]
    
    for a in auth:
        p = tf.add_paragraph()
        p.text = a
        p.level = 1
    
    p = tf.add_paragraph()
    p.text = "\nCamada 3 - Rede:"
    p.level = 0
    p.space_before = Pt(10)
    
    rede = [
        "Security Groups isolam acesso ao banco de dados",
        "Comunicação HTTPS/SSL obrigatória",
        "PgBouncer com conexões criptografadas"
    ]
    
    for r in rede:
        p = tf.add_paragraph()
        p.text = r
        p.level = 1
    
    p = tf.add_paragraph()
    p.text = "\nCamada 4 - Dados:"
    p.level = 0
    p.space_before = Pt(10)
    
    dados = [
        "Banco de dados acessível apenas via backend",
        "Backup automático e replicação"
    ]
    
    for d in dados:
        p = tf.add_paragraph()
        p.text = d
        p.level = 1
    
    # Slide 20: BENEFÍCIOS
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Benefícios da Arquitetura em Camadas"
    
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "Para a Universidade:"
    
    beneficios = [
        "Escalabilidade: Suporta crescimento de alunos sem reescrita",
        "Manutenibilidade: Atualizações e correções isoladas",
        "Disponibilidade: Alta disponibilidade com redundância",
        "Performance: Cache, CDN e replicação otimizam experiência",
        "Segurança: Múltiplas camadas de proteção",
        "Custo-efetivo: Escala recursos conforme demanda",
        "Flexibilidade: Fácil adicionar novos recursos ou integrações"
    ]
    
    for ben in beneficios:
        p = tf.add_paragraph()
        p.text = f"✓ {ben}"
        p.level = 1
    
    # Slide 21: TECNOLOGIAS
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Tecnologias Utilizadas"
    
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "Stack Tecnológico:"
    
    tecnologias = [
        "Frontend: React/Vue, Flutter - Interface Web/Mobile",
        "Backend: Spring Boot (Java) - API REST e lógica de negócio",
        "Banco de Dados: PostgreSQL - Dados estruturados",
        "Cache: Redis - Performance e sessões",
        "Mensageria: Kafka - Eventos assíncronos",
        "Storage: AWS S3 / GCP Bucket - Vídeos e arquivos",
        "Segurança: Cloudflare, JWT - Proteção e autenticação",
        "Infraestrutura: Docker, Kubernetes - Orquestração de containers",
        "Monitoramento: Prometheus, ELK - Logs e métricas"
    ]
    
    for tec in tecnologias:
        p = tf.add_paragraph()
        p.text = tec
        p.level = 1
    
    # Slide 22: REQUISITOS VS SOLUÇÃO
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Comparação: Requisitos vs. Solução"
    
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "Requisitos Atendidos:"
    
    requisitos_solucao = [
        "Diferentes tipos de conteúdo → S3 Storage + PostgreSQL + ConteúdoService",
        "Vídeos → S3 Streaming + CDN Cloudflare + Media Server",
        "Textos e Quizzes → PostgreSQL + AtividadesService",
        "Chat em tempo real → WebSocket Server + Redis (presença)",
        "Fóruns → ComunicaçãoService + Notificações",
        "Escalabilidade → Load Balancer + Kubernetes + DB Replica + CDN",
        "Grande número de estudantes → Horizontal Scaling + Cache + Async Processing"
    ]
    
    for rs in requisitos_solucao:
        p = tf.add_paragraph()
        p.text = rs
        p.level = 1
    
    # Slide 23: PADRÕES UTILIZADOS
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Padrões e Boas Práticas"
    
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "Principais Padrões Utilizados:"
    
    padroes = [
        "Layered Architecture: Separação em camadas",
        "Repository Pattern: Acesso a dados",
        "DTO Pattern: Transferência entre camadas",
        "Service Layer: Orquestração de lógica de negócio",
        "Event-Driven: Kafka para comunicação assíncrona",
        "CQRS: Command Query Responsibility Segregation (Master/Replica)"
    ]
    
    for pad in padroes:
        p = tf.add_paragraph()
        p.text = pad
        p.level = 1
    
    # Slide 24: CONCLUSÃO
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Conclusão"
    
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "A solução proposta atende todos os requisitos:"
    
    conclusao = [
        "Suporta diversos tipos de conteúdo através de S3 e banco de dados",
        "Garante interação em tempo real com WebSocket e Redis",
        "Oferece escalabilidade para milhares de estudantes simultâneos",
        "Proporciona segurança robusta com múltiplas camadas de proteção",
        "Facilita manutenção e evolução através da arquitetura em camadas"
    ]
    
    for conc in conclusao:
        p = tf.add_paragraph()
        p.text = f"✓ {conc}"
        p.level = 1
    
    p = tf.add_paragraph()
    p.text = "\nA arquitetura em camadas é a escolha ideal para uma plataforma EaD escalável e robusta."
    p.level = 0
    p.space_before = Pt(14)
    
    # Slide 25: PERGUNTAS
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    title = slide.shapes.title
    title.text = "Perguntas?"
    
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.clear()
    
    p = tf.paragraphs[0]
    p.text = "\n\n\n"
    p.alignment = PP_ALIGN.CENTER
    
    p = tf.add_paragraph()
    p.text = "Obrigado pela atenção!"
    p.alignment = PP_ALIGN.CENTER
    p.font.size = Pt(32)
    p.font.bold = True
    
    # Salva a apresentação
    prs.save('apresentacao_ead.pptx')
    print("✓ Apresentação criada com sucesso: apresentacao_ead.pptx")
    print(f"✓ Total de slides criados: {len(prs.slides)}")

if __name__ == "__main__":
    create_presentation()
