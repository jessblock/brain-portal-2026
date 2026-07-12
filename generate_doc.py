from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

doc = Document()

# Title
doc.add_heading('Brain Portal: Arquitetura de Informação e Design System', 0)

# 1. Introdução
doc.add_heading('1. Introdução', level=1)
doc.add_paragraph(
    'Este documento detalha a arquitetura de informação, o copywriting e o desenvolvimento front-end '
    'das três páginas principais do portal do Brain Inovação (Home, Solutions e Carreiras). O projeto '
    'foi desenvolvido seguindo rigorosamente as 10 Heurísticas de Nielsen, com foco em Consistência, '
    'Design Minimalista, Prevenção de Erros e Visibilidade do Estado do Sistema.'
)

# 2. Design System
doc.add_heading('2. Design System Global', level=1)
doc.add_paragraph('O sistema de design foi estruturado para garantir a unidade visual e a acessibilidade em todo o portal.')

doc.add_heading('2.1. Paleta de Cores', level=2)
p = doc.add_paragraph()
p.add_run('Fundo Geral: ').bold = True
p.add_run('#161616 (Dark Gray/Black)\n')
p.add_run('Azul Institucional: ').bold = True
p.add_run('#006EE6 (Used for emphasis and backgrounds in Solutions)\n')
p.add_run('Verde Tecnológico: ').bold = True
p.add_run('#41FF28 (Used for call-to-actions and accents)\n')
p.add_run('Amarelo/Laranja de Destaque: ').bold = True
p.add_run('#FFC300 (Used for highlights and secondary CTAs)')

doc.add_heading('2.2. Tipografia', level=2)
doc.add_paragraph('A fonte primária utilizada em toda a folha de estilo é a família "Exo".')
doc.add_paragraph(
    '- Pesos utilizados: Light (300), Regular (400), Medium (500), SemiBold (600) e Extra Bold (800).'
)

doc.add_heading('2.3. Grid Modular', level=2)
doc.add_paragraph(
    'Foi adotado um sistema 3x3 simétrico. As margens periféricas são fixas em 25px e os '
    'medianizes (gutters) entre as colunas possuem 25px de espaçamento.'
)

# 3. Heurísticas de Nielsen Aplicadas
doc.add_heading('3. Heurísticas de Nielsen (Aplicação Prática)', level=1)
doc.add_paragraph(
    'A aplicação das heurísticas foi feita com foco em quatro pilares principais:'
)

doc.add_heading('3.1. Visibilidade do Estado do Sistema', level=2)
doc.add_paragraph(
    'Feedback constante através de estados de hover nos botões (transições de gradientes digitais) '
    'e mensagens claras no formulário de consultoria (prevenção de erros e mensagens de sucesso).'
)

doc.add_heading('3.2. Consistência e Padrões', level=2)
doc.add_paragraph(
    'A barra de navegação (Header) e o rodapé (Footer) são monolíticos em todas as 3 páginas, '
    'mantendo a mesma hierarquia visual e posicionamento dos botões de ação (CTAs).'
)

doc.add_heading('3.3. Design Estético e Minimalista', level=2)
doc.add_paragraph(
    'O uso do fundo escuro (#161616) em contraste com a tipografia Exo e os acentos de cor (#41FF28, #FFC300) '
    'reduz a carga cognitiva, destacando o conteúdo essencial. A aplicação da "Regra de Escaneabilidade" '
    'garante que textos densos sejam transformados em subtópicos (bullet points) ou listados em cards.'
)

doc.add_heading('3.4. Prevenção de Erros', level=2)
doc.add_paragraph(
    'O formulário consultivo na página "Solutions" utiliza campos de seleção (dropdowns) para evitar '
    'inputs inválidos, fornecendo mensagens amigáveis (UX Writing) para guiar o usuário no preenchimento.'
)

# 4. Arquitetura de Informação e Copywriting
doc.add_heading('4. Detalhamento das Páginas', level=1)

doc.add_heading('4.1. Home Page (Hub de Conteúdo Vivo)', level=2)
doc.add_paragraph(
    '- Hero Section: Headline impactante com gradiente, espaço para Vídeo Manifesto e botões de CTA com efeito de hover.\n'
    '- Ecossistema: Apresentação dos 3 pilares (Consulting, Training, Lab) em cards interativos.\n'
    '- Verticais: Seção destacando as 5 áreas de atuação (Agronegócio, Indústria 4.0, Saúde, Smart Spaces, SMB).\n'
    '- Manifesto: Trecho convidativo para leitura completa.'
)

doc.add_heading('4.2. Aba "Solutions" (Consultoria B2B)', level=2)
doc.add_paragraph(
    '- Cabeçalho Monolítico: Marca mãe monocromática + espaçamento X + "SOLUTIONS" em Exo Medium 34pt.\n'
    '- Matiz Azul (#006EE6): Seção estilizada apresentando o propósito da consultoria.\n'
    '- Serviços: Blocos divididos em Estratégia, Cultura, Crescimento e Governança.\n'
    '- Casos de Sucesso: Dados quantificados (35% de eficiência, 10x de aceleração, 120+ projetos).\n'
    '- Formulário Inteligente: Perguntas focadas em dores de negócio para alta conversão.'
)

doc.add_heading('4.3. Aba "Carreiras" (Employer Branding)', level=2)
doc.add_paragraph(
    '- Seção de Atração: Foco em profissionais de tecnologia. Galeria em grid para "Videotalks" de colaboradores.\n'
    '- Cultura e Soft Skills: Busca por curiosidade, adaptabilidade e colaboração interdisciplinar.\n'
    '- Benefícios: Grid detalhando o pacote de vantagens para os #brainers.\n'
    '- Linha do Tempo: Infográfico textual (5 etapas) desenhando a jornada transparente do processo seletivo.'
)

# Save the document
doc.save('/home/ubuntu/brain-portal/Brain_Portal_Arquitetura_e_DesignSystem.docx')

print("Documento Word gerado com sucesso.")
