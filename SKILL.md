---
name: diagramacao-materiais-instrucionais-avaliacoes
description: >
  Use esta skill quando precisar criar e diagramar materiais instrucionais e instrumentos avaliativos acadêmicos.
  Ativa quando o usuário pede para formatar provas, planos de ensino, cronogramas, roteiros de seminários ou documentos para organizações estudantis.
  Entrega documentos prontos para impressão ou ambiente virtual de aprendizagem, com cabeçalhos institucionais, paginação, rubricas e gabaritos blindados.
---
# Skill: Diagramação de Materiais Instrucionais e Avaliações

## Propósito
Funcionar como motor editorial acadêmico de alta precisão para criação e diagramação de materiais instrucionais e instrumentos avaliativos. A skill ingere planejamento bruto e converte em documentos estruturados: planos de ensino, cronogramas, roteiros de seminários, provas, gabaritos e documentos para organizações estudantis, com templates institucionais dinâmicos e formatação rigorosa.

## O que esta skill NÃO faz
- Não cria conteúdo pedagógico — apenas formata e diagrama
- Não avalia学生s — apenas gera instrumentos de avaliação
- Não substitui LMS (Moodle, etc.) — complementa com documentos editáveis
- Não gerencia turmas — apenas produz materiais estáticos

## Fontes
- Referência: `skill externa de Diagramação.pdf` (skill externa EscreveAI)
- Internet: Documentação do `python-docx` para geração de DOCX
- Internet: Documentação do `reportlab` para geração de PDF
- Internet: Padrões de formatação acadêmica (ABNT, APA)
- Internet: Guias de elaboração de avaliações (MEC, universidades)

## Pré-requisitos
- Python 3.10+
- `python-docx` (pip install python-docx) — para DOCX editável
- `reportlab` (pip install reportlab) — para PDF profissional
- `Pillow` (pip install Pillow) — para imagens (escudos)
- `jinja2` (pip install jinja2) — para templates
- `json` (biblioteca padrão) — para configurações

## Arquitetura de Dados

### Estrutura de Configuração
```python
from dataclasses import dataclass, field
from typing import List, Dict, Any, Optional, Tuple
from enum import Enum
from pathlib import Path
import json

class TipoDocumento(Enum):
    PLANO_ENSINO = "plano_ensino"
    CRONOGRAMA = "cronograma"
    ROTEIRO_SEMINARIO = "roteiro_seminario"
    PROVA = "prova"
    GABARITO = "gabarito"
    ESTUDO_CASO = "estudo_caso"
    REGIMENTO = "regimento"
    FORMULARIO_RECRUTAMENTO = "formulario_recrutamento"
    APRESENTACAO = "apresentacao"

class NivelAvaliacao(Enum):
    GRADUACAO = "graduacao"
    POS_GRADUACAO = "pos_graduacao"
    EXTENSAO = "extensao"
    CAPACITACAO = "capacitacao"

class TipoQuestao(Enum):
    OBJETIVA = "objetiva"
    DISCURSIVA = "discursiva"
    MISTA = "mista"
    PRA_TICA = "pratica"
    ESTUDO_CASO = "estudo_caso"

@dataclass
class ConfiguracaoInstitucional:
    """Configuração da instituição e templates."""
    nome_instituicao: str = "Universidade Exemplo"
    nome_curso: str = "Curso de Psicologia"
    departamento: str = "Departamento de Psicologia"
    semestre: str = "2026.1"
    periodo_letivo: str = "Março a Julho de 2026"
    
    # Templates
    template_cabecalho: str = "padrao"
    template_rodape: str = "padrao"
    incluir_escudo: bool = True
    caminho_escudo: Optional[Path] = None
    
    # Configurações de avaliação
    nota_minima: float = 6.0
    nota_maxima: float = 10.0
    peso_prova_final: float = 0.4
    peso_trabalhos: float = 0.6
    
    # Margens e espaçamentos
    margem_superior: float = 2.5
    margem_inferior: float = 2.5
    margem_esquerda: float = 3.0
    margem_direita: float = 2.0
    espacamento_entrelinhas: float = 1.5
    recuo_primeira_linha: float = 1.25

@dataclass
class Questao:
    """Estrutura de uma questão de avaliação."""
    numero: int
    tipo: TipoQuestao
    enunciado: str
    alternativas: List[str] = field(default_factory=list)
    resposta_correta: Optional[str] = None
    pontos: float = 1.0
    dicas: Optional[str] = None
    criterios_avaliacao: Optional[str] = None
    espaco_resposta: Optional[int] = None  # Linhas para resposta discursiva

@dataclass
class SecaoAvaliacao:
    """Seção de uma avaliação (prova, trabalho, etc.)."""
    titulo: str
    descricao: str
    questoes: List[Questao]
    peso: float = 1.0
    tempo_estimado: Optional[int] = None  # minutos

@dataclass
class Avaliacao:
    """Avaliação completa."""
    titulo: str
    disciplina: str
    professor: str
    data: str
    duracao: Optional[int]  # minutos
    instrucoes: List[str]
    secoes: List[SecaoAvaliacao]
    nota_total: float = 10.0
    material_permitido: List[str] = field(default_factory=lambda: ["Caneta", "Borracha"])
    nivel: NivelAvaliacao = NivelAvaliacao.GRADUACAO

@dataclass
class Gabarito:
    """Gabarito e rubrica de avaliação."""
    titulo_avaliacao: str
    respostas_corretas: Dict[int, str]  # numero_questao -> resposta
    rubricas: Dict[int, str]  # numero_questao -> rubrica
    criterios_gerais: List[str]
    expectativas_desempenho: List[str]
    nota_media_turma: Optional[float] = None
    observacoes: Optional[str] = None

@dataclass
class TemplateDocumento:
    """Template para geração de documentos."""
    nome: str
    tipo: TipoDocumento
    cabecalho: Dict[str, Any]
    rodape: Dict[str, Any]
    estilos: Dict[str, Any]
    blocos_conteudo: List[Dict[str, Any]] = field(default_factory=list)
```

## Fluxo de Execução

### Passo 1: Sistema de Templates Dinâmicos
```python
class GerenciadorTemplates:
    """Motor de gerenciamento de templates institucionais."""
    
    def __init__(self, config: ConfiguracaoInstitucional):
        self.config = config
        self.templates = self._carregar_templates_padrao()
    
    def _carregar_templates_padrao(self) -> Dict[str, TemplateDocumento]:
        """Carrega templates padrão para diferentes tipos de documento."""
        templates = {}
        
        # Template Plano de Ensino
        templates['plano_ensino'] = TemplateDocumento(
            nome="Plano de Ensino",
            tipo=TipoDocumento.PLANO_ENSINO,
            cabecalho={
                'titulo': "PLANO DE ENSINO",
                'instituicao': self.config.nome_instituicao,
                'departamento': self.config.departamento,
                'semestre': self.config.semestre,
                'escudo': self.config.incluir_escudo
            },
            rodape={
                'pagina': True,
                'texto': f"{self.config.nome_instituicao} - {self.config.departamento}"
            },
            estilos={
                'titulo': {'tamanho': 14, 'negrito': True, 'centralizado': True},
                'subtitulo': {'tamanho': 12, 'negrito': True},
                'corpo': {'tamanho': 11, 'alinhamento': 'justificado'}
            },
            blocos_conteudo=[
                {'tipo': 'campo', 'rotulo': 'Disciplina', 'chave': 'disciplina'},
                {'tipo': 'campo', 'rotulo': 'Código', 'chave': 'codigo'},
                {'tipo': 'campo', 'rotulo': 'Carga Horária', 'chave': 'carga_horaria'},
                {'tipo': 'campo', 'rotulo': 'Professor', 'chave': 'professor'},
                {'tipo': 'campo', 'rotulo': 'Período', 'chave': 'periodo'},
                {'tipo': 'secao', 'titulo': '1. Ementa'},
                {'tipo': 'texto', 'chave': 'ementa'},
                {'tipo': 'secao', 'titulo': '2. Objetivos'},
                {'tipo': 'lista', 'chave': 'objetivos'},
                {'tipo': 'secao', 'titulo': '3. Programa'},
                {'tipo': 'texto', 'chave': 'programa'},
                {'tipo': 'secao', 'titulo': '4. Metodologia'},
                {'tipo': 'texto', 'chave': 'metodologia'},
                {'tipo': 'secao', 'titulo': '5. Avaliação'},
                {'tipo': 'tabela', 'chave': 'avaliacao'},
                {'tipo': 'secao', 'titulo': '6. Bibliografia'},
                {'tipo': 'lista', 'chave': 'bibliografia'}
            ]
        )
        
        # Template Prova
        templates['prova'] = TemplateDocumento(
            nome="Prova",
            tipo=TipoDocumento.PROVA,
            cabecalho={
                'titulo': "AVALIAÇÃO FINAL",
                'instituicao': self.config.nome_instituicao,
                'disciplina': '',
                'professor': '',
                'data': '',
                'duracao': '',
                'escudo': self.config.incluir_escudo
            },
            rodape={
                'pagina': True,
                'texto': "Folha de Resposta - {numero_questao}"
            },
            estilos={
                'titulo': {'tamanho': 16, 'negrito': True, 'centralizado': True},
                'subtitulo': {'tamanho': 12, 'negrito': True, 'centralizado': True},
                'enunciado': {'tamanho': 11, 'alinhamento': 'justificado'},
                'alternativa': {'tamanho': 11, 'recuo': 1.0}
            },
            blocos_conteudo=[
                {'tipo': 'campo', 'rotulo': 'Nome', 'chave': 'aluno_nome'},
                {'tipo': 'campo', 'rotulo': 'Matrícula', 'chave': 'aluno_matricula'},
                {'tipo': 'secao', 'titulo': 'INSTRUÇÕES GERAIS'},
                {'tipo': 'lista', 'chave': 'instrucoes'},
                {'tipo': 'secao', 'titulo': 'QUESTÕES'},
                {'tipo': 'questoes'}
            ]
        )
        
        # Template Gabarito
        templates['gabarito'] = TemplateDocumento(
            nome="Gabarito",
            tipo=TipoDocumento.GABARITO,
            cabecalho={
                'titulo': "GABARITO OFICIAL - DOCUMENTO BLINDADO",
                'instituicao': self.config.nome_instituicao,
                'avaliacao': '',
                'professor': '',
                'confidencial': True,
                'escudo': self.config.incluir_escudo
            },
            rodape={
                'pagina': True,
                'texto': "DOCUMENTO CONFIDENCIAL - USO EXCLUSIVO DO DOCENTE"
            },
            estilos={
                'titulo': {'tamanho': 16, 'negrito': True, 'centralizado': True, 'cor': 'vermelho'},
                'resposta': {'tamanho': 11, 'negrito': True},
                'rubrica': {'tamanho': 10, 'italico': True}
            },
            blocos_conteudo=[
                {'tipo': 'campo', 'rotulo': 'Avaliação', 'chave': 'titulo_avaliacao'},
                {'tipo': 'campo', 'rotulo': 'Disciplina', 'chave': 'disciplina'},
                {'tipo': 'campo', 'rotulo': 'Professor', 'chave': 'professor'},
                {'tipo': 'secao', 'titulo': 'RESPOSTAS CORRETAS'},
                {'tipo': 'tabela_gabarito'},
                {'tipo': 'secao', 'titulo': 'RUBRICAS DE AVALIAÇÃO'},
                {'tipo': 'rubricas'},
                {'tipo': 'secao', 'titulo': 'CRITÉRIOS GERAIS'},
                {'tipo': 'lista', 'chave': 'criterios_gerais'},
                {'tipo': 'secao', 'titulo': 'EXPECTATIVAS DE DESEMPENHO'},
                {'tipo': 'lista', 'chave': 'expectativas_desempenho'},
                {'tipo': 'observacoes'}
            ]
        )
        
        return templates
    
    def obter_template(self, nome: str) -> Optional[TemplateDocumento]:
        """Obtém template pelo nome."""
        return self.templates.get(nome)
    
    def criar_template_personalizado(self, nome: str, tipo: TipoDocumento, 
                                   configuracoes: Dict[str, Any]) -> TemplateDocumento:
        """Cria template personalizado."""
        template = TemplateDocumento(
            nome=nome,
            tipo=tipo,
            cabecalho=configuracoes.get('cabecalho', {}),
            rodape=configuracoes.get('rodape', {}),
            estilos=configuracoes.get('estilos', {}),
            blocos_conteudo=configuracoes.get('blocos', [])
        )
        
        self.templates[nome] = template
        return template
```

### Passo 2: Motor de Geração de Planos de Ensino
```python
class GeradorPlanosEnsino:
    """Motor de geração de planos de ensino."""
    
    def __init__(self, config: ConfiguracaoInstitucional):
        self.config = config
        self.templates = GerenciadorTemplates(config)
    
    def gerar_plano(self, dados_brutos: Dict[str, Any]) -> Any:
        """
        Gera plano de ensino a partir de dados brutos.
        
        Args:
            dados_brutos: Dicionário com informações do plano
        """
        template = self.templates.obter_template('plano_ensino')
        
        # Criar documento
        doc = self._criar_documento(template, dados_brutos)
        
        return doc
    
    def _criar_documento(self, template: TemplateDocumento, dados: Dict[str, Any]) -> Any:
        """Cria documento a partir de template e dados."""
        from docx import Document
        from docx.shared import Pt, Cm, RGBColor
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        
        doc = Document()
        
        # Configurar página
        section = doc.sections[0]
        section.topMargin = Cm(self.config.margem_superior)
        section.bottomMargin = Cm(self.config.margem_inferior)
        section.leftMargin = Cm(self.config.margem_esquerda)
        section.rightMargin = Cm(self.config.margem_direita)
        
        # Adicionar cabeçalho
        self._adicionar_cabecalho(doc, template.cabecalho, dados)
        
        # Adicionar blocos de conteúdo
        for bloco in template.blocos_conteudo:
            self._processar_bloco(doc, bloco, dados, template.estilos)
        
        # Adicionar rodapé
        self._adicionar_rodape(doc, template.rodape)
        
        return doc
    
    def _adicionar_cabecalho(self, doc, cabecalho: Dict[str, Any], dados: Dict[str, Any]):
        """Adiciona cabeçalho do documento."""
        from docx.shared import Pt, RGBColor
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        
        # Título principal
        titulo = doc.add_paragraph()
        titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = titulo.add_run(cabecalho.get('titulo', ''))
        run.bold = True
        run.font.size = Pt(16)
        
        # Instituição
        if cabecalho.get('instituicao'):
            inst = doc.add_paragraph()
            inst.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = inst.add_run(cabecalho['instituicao'])
            run.font.size = Pt(12)
            run.font.color.rgb = RGBColor(0, 0, 128)
        
        # Departamento
        if cabecalho.get('departamento'):
            dept = doc.add_paragraph()
            dept.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = dept.add_run(cabecalho['departamento'])
            run.font.size = Pt(11)
        
        # Semestre
        if cabecalho.get('semestre'):
            sem = doc.add_paragraph()
            sem.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = sem.add_run(f"Período Letivo: {cabecalho['semestre']}")
            run.font.size = Pt(11)
        
        # Espaço
        doc.add_paragraph()
    
    def _processar_bloco(self, doc, bloco: Dict[str, Any], dados: Dict[str, Any], 
                        estilos: Dict[str, Any]):
        """Processa um bloco de conteúdo."""
        from docx.shared import Pt
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        
        tipo = bloco.get('tipo')
        
        if tipo == 'campo':
            rotulo = bloco.get('rotulo', '')
            chave = bloco.get('chave', '')
            valor = dados.get(chave, '')
            
            p = doc.add_paragraph()
            run = p.add_run(f"{rotulo}: ")
            run.bold = True
            run.font.size = Pt(11)
            run = p.add_run(str(valor))
            run.font.size = Pt(11)
        
        elif tipo == 'secao':
            titulo = bloco.get('titulo', '')
            p = doc.add_paragraph()
            p.space_before = Pt(12)
            run = p.add_run(titulo)
            run.bold = True
            run.font.size = Pt(12)
        
        elif tipo == 'texto':
            chave = bloco.get('chave', '')
            texto = dados.get(chave, '')
            
            p = doc.add_paragraph(texto)
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            for run in p.runs:
                run.font.size = Pt(11)
        
        elif tipo == 'lista':
            chave = bloco.get('chave', '')
            itens = dados.get(chave, [])
            
            for i, item in enumerate(itens, 1):
                p = doc.add_paragraph(style='List Number')
                p.text = item
                for run in p.runs:
                    run.font.size = Pt(11)
        
        elif tipo == 'tabela':
            chave = bloco.get('chave', '')
            tabela_dados = dados.get(chave, [])
            
            if tabela_dados:
                self._criar_tabela_avaliacao(doc, tabela_dados)
    
    def _criar_tabela_avaliacao(self, doc, dados: List[Dict[str, Any]]):
        """Cria tabela de avaliação."""
        from docx.shared import Pt
        
        # Criar tabela
        table = doc.add_table(rows=len(dados) + 1, cols=3)
        table.style = 'Table Grid'
        
        # Cabeçalho
        headers = ['Componente', 'Peso', 'Periodicidade']
        for i, header in enumerate(headers):
            cell = table.rows[0].cells[i]
            cell.text = header
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.bold = True
                    run.font.size = Pt(10)
        
        # Dados
        for i, dado in enumerate(dados, 1):
            table.rows[i].cells[0].text = dado.get('componente', '')
            table.rows[i].cells[1].text = str(dado.get('peso', ''))
            table.rows[i].cells[2].text = dado.get('periodicidade', '')
    
    def _adicionar_rodape(self, doc, rodape: Dict[str, Any]):
        """Adiciona rodapé ao documento."""
        # Implementação simplificada
        # Em produção, usar propriedades de seção do python-docx
        pass
```

### Passo 3: Motor de Diagramação de Avaliações
```python
class DiagramadorAvaliacoes:
    """Motor de diagramação de instrumentos avaliativos."""
    
    def __init__(self, config: ConfiguracaoInstitucional):
        self.config = config
        self.templates = GerenciadorTemplates(config)
    
    def criar_avaliacao(self, avaliacao: Avaliacao) -> Any:
        """Cria avaliação completa formatada."""
        template = self.templates.obter_template('prova')
        
        # Criar documento
        doc = self._criar_documento_avaliacao(template, avaliacao)
        
        return doc
    
    def _criar_documento_avaliacao(self, template: TemplateDocumento, 
                                 avaliacao: Avaliacao) -> Any:
        """Cria documento de avaliação."""
        from docx import Document
        from docx.shared import Pt, Cm
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        
        doc = Document()
        
        # Configurar página
        section = doc.sections[0]
        section.topMargin = Cm(self.config.margem_superior)
        section.bottomMargin = Cm(self.config.margem_inferior)
        section.leftMargin = Cm(self.config.margem_esquerda)
        section.rightMargin = Cm(self.config.margem_direita)
        
        # Cabeçalho da avaliação
        self._adicionar_cabecalho_avaliacao(doc, avaliacao)
        
        # Instruções gerais
        self._adicionar_instrucoes(doc, avaliacao.instrucoes)
        
        # Questões
        numero_questao = 1
        for secao in avaliacao.secoes:
            self._adicionar_secao(doc, secao, numero_questao)
            numero_questao += len(secao.questoes)
        
        return doc
    
    def _adicionar_cabecalho_avaliacao(self, doc, avaliacao: Avaliacao):
        """Adiciona cabeçalho da avaliação."""
        from docx.shared import Pt, RGBColor
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        
        # Título
        titulo = doc.add_paragraph()
        titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = titulo.add_run("AVALIAÇÃO FINAL")
        run.bold = True
        run.font.size = Pt(16)
        
        # Disciplina e Professor
        info = doc.add_paragraph()
        info.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = info.add_run(f"Disciplina: {avaliacao.disciplina}")
        run.font.size = Pt(12)
        
        info2 = doc.add_paragraph()
        info2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = info2.add_run(f"Professor(a): {avaliacao.professor}")
        run.font.size = Pt(12)
        
        # Data e Duração
        data_duracao = doc.add_paragraph()
        data_duracao.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = data_duracao.add_run(f"Data: {avaliacao.data}")
        run.font.size = Pt(11)
        
        if avaliacao.duracao:
            run = data_duracao.add_run(f" | Duração: {avaliacao.duracao} minutos")
            run.font.size = Pt(11)
        
        # Campo do aluno
        doc.add_paragraph()
        self._adicionar_campo(doc, "Nome: ", "___________________________")
        self._adicionar_campo(doc, "Matrícula: ", "___________________________")
        
        doc.add_paragraph()
    
    def _adicionar_instrucoes(self, doc, instrucoes: List[str]):
        """Adiciona instruções gerais."""
        from docx.shared import Pt
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        
        # Título
        titulo = doc.add_paragraph()
        run = titulo.add_run("INSTRUÇÕES GERAIS")
        run.bold = True
        run.font.size = Pt(12)
        
        # Lista de instruções
        for i, instrucao in enumerate(instrucoes, 1):
            p = doc.add_paragraph()
            run = p.add_run(f"{i}. ")
            run.bold = True
            run.font.size = Pt(11)
            run = p.add_run(instrucao)
            run.font.size = Pt(11)
        
        # Material permitido
        if hasattr(self.config, 'material_permitido'):
            p = doc.add_paragraph()
            run = p.add_run("Material permitido: ")
            run.bold = True
            run.font.size = Pt(11)
            run = p.add_run(", ".join(self.config.material_permitido))
            run.font.size = Pt(11)
        
        doc.add_paragraph()
    
    def _adicionar_secao(self, doc, secao: SecaoAvaliacao, numero_inicio: int):
        """Adiciona seção da avaliação."""
        from docx.shared import Pt
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        
        # Título da seção
        titulo = doc.add_paragraph()
        titulo.space_before = Pt(12)
        run = titulo.add_run(secao.titulo)
        run.bold = True
        run.font.size = Pt(12)
        
        # Descrição
        if secao.descricao:
            desc = doc.add_paragraph(secao.descricao)
            for run in desc.runs:
                run.font.size = Pt(11)
        
        # Tempo estimado
        if secao.tempo_estimado:
            tempo = doc.add_paragraph()
            run = tempo.add_run(f"Tempo estimado: {secao.tempo_estimado} minutos")
            run.italic = True
            run.font.size = Pt(10)
        
        # Questões
        numero_atual = numero_inicio
        for questao in secao.questoes:
            self._adicionar_questao(doc, questao, numero_atual)
            numero_atual += 1
        
        doc.add_paragraph()
    
    def _adicionar_questao(self, doc, questao: Questao, numero: int):
        """Adiciona questão ao documento."""
        from docx.shared import Pt
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        
        # Enunciado
        p = doc.add_paragraph()
        run = p.add_run(f"{numero}. ")
        run.bold = True
        run.font.size = Pt(11)
        
        run = p.add_run(questao.enunciado)
        run.font.size = Pt(11)
        
        # Pontuação
        if questao.pontos != 1.0:
            run = p.add_run(f" ({questao.pontos} pontos)")
            run.italic = True
            run.font.size = Pt(10)
        
        # Alternativas (para questões objetivas)
        if questao.tipo == TipoQuestao.OBJETIVA and questao.alternativas:
            for i, alternativa in enumerate(questao.alternativas):
                p = doc.add_paragraph()
                p.paragraph_format.left_indent = Pt(20)
                run = p.add_run(f"{chr(65 + i)}) ")
                run.bold = True
                run.font.size = Pt(11)
                run = p.add_run(alternativa)
                run.font.size = Pt(11)
        
        # Espaço para resposta discursiva
        elif questao.tipo == TipoQuestao.DISCURSIVA:
            espaco = questao.espaco_resposta or 10
            for _ in range(espaco):
                p = doc.add_paragraph()
                p.paragraph_format.space_after = Pt(6)
                run = p.add_run("_" * 80)
                run.font.size = Pt(11)
                run.font.color.rgb = RGBColor(200, 200, 200)
        
        # Espaço para estudo de caso
        elif questao.tipo == TipoQuestao.ESTUDO_CASO:
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(6)
            run = p.add_run("Responda nas folhas de respostas.")
            run.italic = True
            run.font.size = Pt(10)
    
    def _adicionar_campo(self, doc, rotulo: str, valor: str):
        """Adiciona campo de preenchimento."""
        from docx.shared import Pt
        
        p = doc.add_paragraph()
        run = p.add_run(rotulo)
        run.bold = True
        run.font.size = Pt(11)
        run = p.add_run(valor)
        run.font.size = Pt(11)
```

### Passo 4: Motor de Geração de Gabaritos
```python
class GeradorGabaritos:
    """Motor de geração de gabaritos e rubricas."""
    
    def __init__(self, config: ConfiguracaoInstitucional):
        self.config = config
        self.templates = GerenciadorTemplates(config)
    
    def criar_gabarito(self, avaliacao: Avaliacao, gabarito: Gabarito) -> Any:
        """Cria documento espelho blindado com gabarito."""
        template = self.templates.obter_template('gabarito')
        
        # Criar documento
        doc = self._criar_documento_gabarito(template, avaliacao, gabarito)
        
        return doc
    
    def _criar_documento_gabarito(self, template: TemplateDocumento, 
                                avaliacao: Avaliacao, gabarito: Gabarito) -> Any:
        """Cria documento de gabarito."""
        from docx import Document
        from docx.shared import Pt, Cm, RGBColor
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        
        doc = Document()
        
        # Configurar página
        section = doc.sections[0]
        section.topMargin = Cm(self.config.margem_superior)
        section.bottomMargin = Cm(self.config.margem_inferior)
        section.leftMargin = Cm(self.config.margem_esquerda)
        section.rightMargin = Cm(self.config.margem_direita)
        
        # Cabeçalho de segurança
        self._adicionar_cabecalho_seguranca(doc, gabarito)
        
        # Informações da avaliação
        self._adicionar_informacoes_avaliacao(doc, avaliacao)
        
        # Tabela de respostas corretas
        self._adicionar_tabela_gabarito(doc, gabarito)
        
        # Rubricas de avaliação
        self._adicionar_rubricas(doc, gabarito)
        
        # Critérios gerais
        self._adicionar_criterios_gerais(doc, gabarito)
        
        # Expectativas de desempenho
        self._adicionar_expectativas(doc, gabarito)
        
        # Observações
        if gabarito.observacoes:
            self._adicionar_observacoes(doc, gabarito.observacoes)
        
        return doc
    
    def _adicionar_cabecalho_seguranca(self, doc, gabarito: Gabarito):
        """Adiciona cabeçalho de segurança do documento."""
        from docx.shared import Pt, RGBColor
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        
        # Aviso de confidencialidade
        aviso = doc.add_paragraph()
        aviso.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = aviso.add_run("⚠️ DOCUMENTO CONFIDENCIAL ⚠️")
        run.bold = True
        run.font.size = Pt(14)
        run.font.color.rgb = RGBColor(255, 0, 0)
        
        # Título
        titulo = doc.add_paragraph()
        titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = titulo.add_run("GABARITO OFICIAL")
        run.bold = True
        run.font.size = Pt(16)
        run.font.color.rgb = RGBColor(255, 0, 0)
        
        # Subtítulo
        sub = doc.add_paragraph()
        sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = sub.add_run("USO EXCLUSIVO DO DOCENTE - NÃO DIVULGAR")
        run.font.size = Pt(12)
        run.font.color.rgb = RGBColor(255, 0, 0)
        
        doc.add_paragraph()
    
    def _adicionar_informacoes_avaliacao(self, doc, avaliacao: Avaliacao):
        """Adiciona informações da avaliação."""
        from docx.shared import Pt
        
        # Disciplina
        p = doc.add_paragraph()
        run = p.add_run("Disciplina: ")
        run.bold = True
        run.font.size = Pt(11)
        run = p.add_run(avaliacao.disciplina)
        run.font.size = Pt(11)
        
        # Professor
        p = doc.add_paragraph()
        run = p.add_run("Professor(a): ")
        run.bold = True
        run.font.size = Pt(11)
        run = p.add_run(avaliacao.professor)
        run.font.size = Pt(11)
        
        # Data
        p = doc.add_paragraph()
        run = p.add_run("Data: ")
        run.bold = True
        run.font.size = Pt(11)
        run = p.add_run(avaliacao.data)
        run.font.size = Pt(11)
        
        doc.add_paragraph()
    
    def _adicionar_tabela_gabarito(self, doc, gabarito: Gabarito):
        """Adiciona tabela com respostas corretas."""
        from docx.shared import Pt
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        
        # Título
        titulo = doc.add_paragraph()
        run = titulo.add_run("RESPOSTAS CORRETAS")
        run.bold = True
        run.font.size = Pt(12)
        
        # Criar tabela
        table = doc.add_table(rows=len(gabarito.respostas_corretas) + 1, cols=3)
        table.style = 'Table Grid'
        
        # Cabeçalho
        headers = ['Questão', 'Resposta', 'Pontos']
        for i, header in enumerate(headers):
            cell = table.rows[0].cells[i]
            cell.text = header
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.bold = True
                    run.font.size = Pt(10)
        
        # Respostas
        for i, (numero, resposta) in enumerate(gabarito.respostas_corretas.items(), 1):
            table.rows[i].cells[0].text = str(numero)
            table.rows[i].cells[1].text = resposta
            table.rows[i].cells[2].text = "1,0"  # Pontuação padrão
        
        doc.add_paragraph()
    
    def _adicionar_rubricas(self, doc, gabarito: Gabarito):
        """Adiciona rubricas de avaliação."""
        from docx.shared import Pt
        
        # Título
        titulo = doc.add_paragraph()
        run = titulo.add_run("RUBRICAS DE AVALIAÇÃO")
        run.bold = True
        run.font.size = Pt(12)
        
        # Rubricas
        for numero, rubrica in gabarito.rubricas.items():
            p = doc.add_paragraph()
            run = p.add_run(f"Questão {numero}: ")
            run.bold = True
            run.font.size = Pt(11)
            run = p.add_run(rubrica)
            run.font.size = Pt(11)
        
        doc.add_paragraph()
    
    def _adicionar_criterios_gerais(self, doc, gabarito: Gabarito):
        """Adiciona critérios gerais de avaliação."""
        from docx.shared import Pt
        
        # Título
        titulo = doc.add_paragraph()
        run = titulo.add_run("CRITÉRIOS GERAIS DE AVALIAÇÃO")
        run.bold = True
        run.font.size = Pt(12)
        
        # Lista de critérios
        for i, criterio in enumerate(gabarito.criterios_gerais, 1):
            p = doc.add_paragraph()
            run = p.add_run(f"{i}. ")
            run.bold = True
            run.font.size = Pt(11)
            run = p.add_run(criterio)
            run.font.size = Pt(11)
        
        doc.add_paragraph()
    
    def _adicionar_expectativas(self, doc, gabarito: Gabarito):
        """Adiciona expectativas de desempenho."""
        from docx.shared import Pt
        
        # Título
        titulo = doc.add_paragraph()
        run = titulo.add_run("EXPECTATIVAS DE DESEMPENHO")
        run.bold = True
        run.font.size = Pt(12)
        
        # Lista de expectativas
        for i, expectativa in enumerate(gabarito.expectativas_desempenho, 1):
            p = doc.add_paragraph()
            run = p.add_run(f"{i}. ")
            run.bold = True
            run.font.size = Pt(11)
            run = p.add_run(expectativa)
            run.font.size = Pt(11)
        
        doc.add_paragraph()
    
    def _adicionar_observacoes(self, doc, observacoes: str):
        """Adiciona observações adicionais."""
        from docx.shared import Pt
        
        # Título
        titulo = doc.add_paragraph()
        run = titulo.add_run("OBSERVAÇÕES")
        run.bold = True
        run.font.size = Pt(12)
        
        # Observações
        p = doc.add_paragraph(observacoes)
        for run in p.runs:
            run.font.size = Pt(11)
```

### Passo 5: Motor de Cronogramas e Roteiros
```python
class GeradorCronogramasRoteiros:
    """Motor de geração de cronogramas e roteiros."""
    
    def __init__(self, config: ConfiguracaoInstitucional):
        self.config = config
    
    def gerar_cronograma(self, dados_brutos: Dict[str, Any]) -> Any:
        """
        Gera cronograma de disciplina.
        
        Args:
            dados_brutos: Dicionário com semanas, atividades, datas
        """
        from docx import Document
        from docx.shared import Pt, Cm
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        
        doc = Document()
        
        # Configurar página
        section = doc.sections[0]
        section.topMargin = Cm(self.config.margem_superior)
        section.bottomMargin = Cm(self.config.margem_inferior)
        section.leftMargin = Cm(self.config.margem_esquerda)
        section.rightMargin = Cm(self.config.margem_direita)
        
        # Título
        titulo = doc.add_paragraph()
        titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = titulo.add_run("CRONOGRAMA DE ATIVIDADES")
        run.bold = True
        run.font.size = Pt(14)
        
        # Disciplina
        disciplina = doc.add_paragraph()
        disciplina.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = disciplina.add_run(f"Disciplina: {dados_brutos.get('disciplina', '')}")
        run.font.size = Pt(12)
        
        doc.add_paragraph()
        
        # Criar tabela do cronograma
        semanas = dados_brutos.get('semanas', [])
        if semanas:
            table = doc.add_table(rows=len(semanas) + 1, cols=4)
            table.style = 'Table Grid'
            
            # Cabeçalho
            headers = ['Semana', 'Período', 'Tema/Conteúdo', 'Atividades']
            for i, header in enumerate(headers):
                cell = table.rows[0].cells[i]
                cell.text = header
                for paragraph in cell.paragraphs:
                    for run in paragraph.runs:
                        run.bold = True
                        run.font.size = Pt(10)
            
            # Dados
            for i, semana in enumerate(semanas, 1):
                table.rows[i].cells[0].text = str(semana.get('numero', i))
                table.rows[i].cells[1].text = semana.get('periodo', '')
                table.rows[i].cells[2].text = semana.get('tema', '')
                table.rows[i].cells[3].text = semana.get('atividades', '')
        
        return doc
    
    def gerar_roteiro_seminario(self, dados_brutos: Dict[str, Any]) -> Any:
        """
        Gera roteiro para seminário de leitura.
        
        Args:
            dados_brutos: Dicionário com informações do seminário
        """
        from docx import Document
        from docx.shared import Pt, Cm
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        
        doc = Document()
        
        # Configurar página
        section = doc.sections[0]
        section.topMargin = Cm(self.config.margem_superior)
        section.bottomMargin = Cm(self.config.margem_inferior)
        section.leftMargin = Cm(self.config.margem_esquerda)
        section.rightMargin = Cm(self.config.margem_direita)
        
        # Título
        titulo = doc.add_paragraph()
        titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = titulo.add_run("ROTEIRO DE SEMINÁRIO DE LEITURA")
        run.bold = True
        run.font.size = Pt(14)
        
        # Informações do seminário
        info = doc.add_paragraph()
        info.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = info.add_run(f"Texto: {dados_brutos.get('texto', '')}")
        run.font.size = Pt(12)
        
        info2 = doc.add_paragraph()
        info2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = info2.add_run(f"Autor: {dados_brutos.get('autor', '')}")
        run.font.size = Pt(11)
        
        doc.add_paragraph()
        
        # Seções do roteiro
        secoes = dados_brutos.get('secoes', [])
        for secao in secoes:
            # Título da seção
            titulo_secao = doc.add_paragraph()
            run = titulo_secao.add_run(secao.get('titulo', ''))
            run.bold = True
            run.font.size = Pt(12)
            
            # Questões de reflexão
            questoes = secao.get('questoes', [])
            for i, questao in enumerate(questoes, 1):
                p = doc.add_paragraph()
                run = p.add_run(f"{i}. ")
                run.bold = True
                run.font.size = Pt(11)
                run = p.add_run(questao)
                run.font.size = Pt(11)
            
            doc.add_paragraph()
        
        # Instruções finais
        if 'instrucoes_finais' in dados_brutos:
            instrucoes = doc.add_paragraph()
            run = instrucoes.add_run("INSTRUÇÕES FINAIS:")
            run.bold = True
            run.font.size = Pt(11)
            
            for instrucao in dados_brutos['instrucoes_finais']:
                p = doc.add_paragraph(style='List Bullet')
                p.text = instrucao
                for run in p.runs:
                    run.font.size = Pt(11)
        
        return doc
```

### Passo 6: Pipeline Completo
```python
class PipelineMateriaisInstrucionais:
    """Pipeline completo de criação de materiais instrucionais."""
    
    def __init__(self, config: ConfiguracaoInstitucional = None):
        self.config = config or ConfiguracaoInstitucional()
        self.gerador_planos = GeradorPlanosEnsino(self.config)
        self.diagramador_avaliacoes = DiagramadorAvaliacoes(self.config)
        self.gerador_gabaritos = GeradorGabaritos(self.config)
        self.gerador_cronogramas = GeradorCronogramasRoteiros(self.config)
    
    def criar_plano_ensino(self, dados_brutos: Dict[str, Any], 
                          caminho_saida: Path) -> Path:
        """
        Cria plano de ensino.
        
        Args:
            dados_brutos: Dados do plano de ensino
            caminho_saida: Caminho do arquivo de saída
        
        Returns:
            Caminho do arquivo gerado
        """
        doc = self.gerador_planos.gerar_plano(dados_brutos)
        
        # Salvar como DOCX
        caminho_docx = caminho_saida.with_suffix('.docx')
        doc.save(str(caminho_docx))
        
        return caminho_docx
    
    def criar_avaliacao(self, avaliacao: Avaliacao, 
                       caminho_saida: Path) -> Tuple[Path, Path]:
        """
        Cria avaliação e gabarito.
        
        Args:
            avaliacao: Dados da avaliação
            caminho_saida: Caminho base para arquivos
        
        Returns:
            Tupla com caminhos (avaliação, gabarito)
        """
        # Criar avaliação
        doc_avaliacao = self.diagramador_avaliacoes.criar_avaliacao(avaliacao)
        caminho_avaliacao = caminho_saida.with_suffix('.docx')
        doc_avaliacao.save(str(caminho_avaliacao))
        
        # Criar gabarito (se houver)
        caminho_gabarito = None
        if hasattr(avaliacao, 'gabarito') and avaliacao.gabarito:
            doc_gabarito = self.gerador_gabaritos.criar_gabarito(
                avaliacao, avaliacao.gabarito
            )
            caminho_gabarito = caminho_saida.parent / f"{caminho_saida.stem}_gabarito.docx"
            doc_gabarito.save(str(caminho_gabarito))
        
        return caminho_avaliacao, caminho_gabarito
    
    def criar_cronograma(self, dados_brutos: Dict[str, Any], 
                        caminho_saida: Path) -> Path:
        """Cria cronograma de disciplina."""
        doc = self.gerador_cronogramas.gerar_cronograma(dados_brutos)
        
        caminho_docx = caminho_saida.with_suffix('.docx')
        doc.save(str(caminho_docx))
        
        return caminho_docx
    
    def criar_roteiro_seminario(self, dados_brutos: Dict[str, Any], 
                               caminho_saida: Path) -> Path:
        """Cria roteiro para seminário de leitura."""
        doc = self.gerador_cronogramas.gerar_roteiro_seminario(dados_brutos)
        
        caminho_docx = caminho_saida.with_suffix('.docx')
        doc.save(str(caminho_docx))
        
        return caminho_docx
    
    def criar_pacote_completo(self, nome_disciplina: str, 
                             professor: str, 
                             dados_planos: List[Dict[str, Any]],
                             dados_avaliacoes: List[Avaliacao],
                             dados_cronogramas: List[Dict[str, Any]],
                             diretorio_saida: Path) -> Dict[str, Path]:
        """
        Cria pacote completo de materiais instrucionais.
        
        Returns:
            Dicionário com caminhos dos arquivos gerados
        """
        # Criar diretório de saída
        diretorio_saida.mkdir(parents=True, exist_ok=True)
        
        arquivos_gerados = {}
        
        # Planos de ensino
        for i, plano in enumerate(dados_planos):
            caminho = diretorio_saida / f"plano_ensino_{i+1}.docx"
            self.criar_plano_ensino(plano, caminho)
            arquivos_gerados[f'plano_{i+1}'] = caminho
        
        # Avaliações
        for i, avaliacao in enumerate(dados_avaliacoes):
            caminho = diretorio_saida / f"avaliacao_{i+1}.docx"
            caminho_avaliacao, caminho_gabarito = self.criar_avaliacao(avaliacao, caminho)
            arquivos_gerados[f'avaliacao_{i+1}'] = caminho_avaliacao
            if caminho_gabarito:
                arquivos_gerados[f'gabarito_{i+1}'] = caminho_gabarito
        
        # Cronogramas
        for i, cronograma in enumerate(dados_cronogramas):
            caminho = diretorio_saida / f"cronograma_{i+1}.docx"
            self.criar_cronograma(cronograma, caminho)
            arquivos_gerados[f'cronograma_{i+1}'] = caminho
        
        return arquivos_gerados
```

## Tratamento de Erros
- **Arquivo não encontrado**: Verificar caminho e permissões
- **Dados incompletos**: Usar valores padrão ou omitir campos
- **Template não encontrado**: Usar template padrão
- **Formatação falhou**: Gerar versão simplificada
- **Imagem não encontrada**: Gerar sem escudo

## Regras
### O que SEMPRE fazer
- Aplicar cabeçalhos institucionais padronizados
- Incluir paginação em todas as páginas
- Formatar grades de múltipla escolha com alinhamento perfeito
- Calcular espaço para respostas discursivas
- Gerar gabaritos blindados para avaliações
- Exportar arquivos nativos editáveis (DOCX)

### O que NUNCA fazer
- Divulgar gabaritos em documentos não blindados
- Alterar pontuação ou critérios sem autorização
- Omitir informações do docente ou disciplina
- Gerar documentos sem cabeçalho institucional
- Criar avaliações sem instruções claras

### Quando algo falhar
1. **Dados faltantes**: Omitir campo ou usar "A definir"
2. **Template quebrado**: Usar template simplificado
3. **Imagem não carrega**: Gerar documento sem escudo
4. **Tabela muito longa**: Dividir em múltiplas páginas

## Exemplos de Uso

### Exemplo 1: Criar plano de ensino
```python
config = ConfiguracaoInstitucional(
    nome_instituicao="Universidade Federal",
    departamento="Departamento de Psicologia",
    semestre="2026.1"
)
pipeline = PipelineMateriaisInstrucionais(config)
pipeline.criar_plano_ensino(
    dados_brutos={
        'disciplina': 'Psicologia Clínica',
        'codigo': 'PSI301',
        'carga_horaria': '64h',
        'professor': 'Dr. João Silva',
        'ementa': 'Estudo das teorias e práticas da psicologia clínica...',
        'objetivos': ['Compreender as bases teóricas', 'Aplicar técnicas terapêuticas'],
        'avaliacao': [
            {'componente': 'Prova Final', 'peso': '40%', 'periodicidade': 'Semestral'},
            {'componente': 'Trabalhos', 'peso': '60%', 'periodicidade': 'Contínuo'}
        ]
    },
    caminho_saida=Path('planos/plano_psicologia_clinica.docx')
)
```

### Exemplo 2: Criar prova e gabarito
```python
avaliacao = Avaliacao(
    titulo="Prova Final",
    disciplina="Psicologia Clínica",
    professor="Dr. João Silva",
    data="15/07/2026",
    duracao=120,
    instrucoes=[
        "Leia atentamente todas as questões antes de começar a responder.",
        "Use caneta azul ou preta.",
        "É proibido o uso de celular."
    ],
    secoes=[
        SecaoAvaliacao(
            titulo="Parte Objetiva",
            descricao="Questões de múltipla escolha (2,0 pontos cada)",
            questoes=[
                Questao(1, TipoQuestao.OBJETIVA, "Qual é o principal objetivo da terapia cognitivo-comportamental?",
                       ["A) Analisar o inconsciente", "B) Modificar padrões de pensamento", 
                        "C) Fortalecer o eu", "D) Explorar sonhos"], "B", 2.0),
                # Mais questões...
            ],
            peso=4.0
        ),
        SecaoAvaliacao(
            titulo="Parte Discursiva",
            descricao="Questões dissertativas (3,0 pontos cada)",
            questoes=[
                Questao(5, TipoQuestao.DISCURSIVA, 
                       "Descreva e discuta os principais conceitos da abordagem psicanalítica.",
                       espaco_resposta=20, pontos=3.0),
                # Mais questões...
            ],
            peso=6.0
        )
    ],
    nivel=NivelAvaliacao.GRADUACAO
)
pipeline = PipelineMateriaisInstrucionais(config)
caminho_avaliacao, caminho_gabarito = pipeline.criar_avaliacao(
    avaliacao, Path('avaliacoes/prova_final_psi301.docx')
)
```

### Exemplo 3: Criar pacote completo
```python
pipeline = PipelineMateriaisInstrucionais(config)
pipeline.criar_pacote_completo(
    nome_disciplina="Psicologia Clínica",
    professor="Dr. João Silva",
    dados_planos=[plano1, plano2],
    dados_avaliacoes=[avaliacao1, avaliacao2],
    dados_cronogramas=[cronograma1],
    diretorio_saida=Path('materiais_psi301/')
)
```
