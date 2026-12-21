from pathlib import Path
import sys,json,textwrap
ROOT=Path(__file__).resolve().parent
sys.path.insert(0,str(ROOT/'lib'))
from pptx import Presentation
from pptx.util import Inches,Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.colors import HexColor
FONT='/usr/share/fonts/truetype/dejavu/'
for name,file in [('Sans','DejaVuSans.ttf'),('Bold','DejaVuSans-Bold.ttf'),('Serif','DejaVuSerif.ttf')]:pdfmetrics.registerFont(TTFont(name,FONT+file))
OUT=ROOT.parent
BASE='Apresentação Contra-Ataque v1 (27-11-2026)'
W,H=960,540
BG='F5F3EE'; INK='242625'; MUTED='60645F'; LINE='D8DAD4'; LIGHT='E8E9E3'; WHITE='FFFFFF'; ACC='555D55'
slides=[]
def rect(s,x,y,w,h,c):s['items'].append(dict(kind='rect',x=x,y=y,w=w,h=h,c=c))
def text(s,t,x,y,w,size=20,font='Sans',color=INK,leading=1.28):
    lines=[]
    for para in t.split('\n'):
        line=''
        for word in para.split():
            cand=(line+' '+word).strip()
            if pdfmetrics.stringWidth(cand,font,size)>w and line:lines.append(line);line=word
            else:line=cand
        lines.append(line)
    for i,line in enumerate(lines):
        s['items'].append(dict(kind='text',t=line,x=x,y=y+i*size*leading,w=w,size=size,font=font,c=color))
    return y+len(lines)*size*leading

def new(title,kicker,source,sub=''):
    s=dict(title=title,source=source,items=[],notes=[]);slides.append(s)
    rect(s,0,0,W,H,BG);text(s,kicker.upper(),42,25,875,11,'Bold',MUTED)
    text(s,title,42,57,880,31,'Serif')
    if sub:text(s,sub,42,104,875,14,color=MUTED)
    rect(s,42,498,876,1,LINE)
    text(s,'CONTRA-ATAQUE  •  Proposta para aprovação  •  Visual provisório',42,510,800,9,color=MUTED)
    text(s,f'{len(slides):02}',890,509,30,10,'Bold',MUTED)
    s['notes']=['Fontes: '+source,'Visual provisório: identidade oficial de Marco Antonio ainda pendente.','Metas, calendário e orçamento são propostas sujeitas à aprovação.']
    return s

def card(s,x,y,w,h,label,body,size=18):
    rect(s,x,y,w,h,WHITE);end=text(s,label,x+18,y+17,w-36,18,'Bold');text(s,body,x+18,max(y+52,end+8),w-36,size)
def band(s,t,y=450):rect(s,42,y,876,35,LIGHT);text(s,t,55,y+8,850,13,color=INK)

s=new('Contra-Ataque','Projeto pessoal e ministerial de Anderson Gandra','Briefing: capa, §§1–2; Plano: capa e §11')
text(s,'Planejamento do ciclo\ndezembro de 2026 a novembro de 2027',44,161,820,32,'Serif')
text(s,'Reunião inicial • briefing e plano anual',44,278,800,22)
text(s,'Anderson Gandra  |  Direção ministerial\nYvens Arruda  |  Estratégia, marketing e tecnologia\nMarco Antonio  |  Identidade visual e design',44,340,780,17,color=MUTED)
band(s,'Versão 1 • 27/11/2026 • Identidade visual provisória; não representa a marca oficial.')

s=new('Servir pessoas. Ampliar o acesso.','01 / Propósito','Briefing §§1–2; Plano §1', 'Uma jornada cristã de renovação da mente e desenvolvimento integral.')
card(s,42,150,278,245,'Origem','Visão ministerial de Anderson: refletir sobre crenças e padrões à luz da verdade bíblica.',20)
card(s,341,150,278,245,'Caminho','Conteúdos, encontros e comunidade para aprendizado, comunhão e aplicação cotidiana.',20)
card(s,640,150,278,245,'Continuidade','Sustentabilidade financeira a serviço do propósito, com despesas transparentes e acesso acessível.',20)
band(s,'A metodologia, sua fundamentação bíblica e suas práticas serão validadas por Anderson.')

s=new('Fundamentos da marca','02 / Direção proposta','Briefing §2')
card(s,42,139,427,130,'Missão','Tornar a metodologia acessível por conteúdos, encontros, materiais e experiências de aprendizado.',18)
card(s,490,139,428,130,'Visão','Consolidar uma comunidade cristã ativa, acolhedora, organizada e sustentável.',18)
text(s,'VALORES',42,298,430,12,'Bold',MUTED);text(s,'Fé • verdade • serviço • responsabilidade\nAcolhimento • integridade • respeito • crescimento',42,323,860,19)
text(s,'POSICIONAMENTO E TOM',42,392,800,12,'Bold',MUTED);text(s,'Jornada cristã de renovação da mente e desenvolvimento integral.\nAcolhedor, direto, cristocêntrico, didático, acessível e esperançoso.',42,417,876,18)

s=new('Mensagem e cuidado na comunicação','03 / Mensagem central proposta','Briefing §2: mensagem central e diretrizes')
rect(s,42,143,876,125,LIGHT)
text(s,'“A renovação da mente começa quando identificamos as crenças que nos limitam e as confrontamos com a verdade da Palavra de Deus.”',62,164,832,24,'Serif')
card(s,42,292,427,166,'Comunicar com cuidado','Linguagem simples e respeitosa. Referências bíblicas validadas. Testemunhos somente com autorização.',18)
card(s,490,292,428,166,'Preservar o acolhimento','Sem promessas de cura ou resultados garantidos. Sem medo, culpa ou pressão financeira. Apoio humano quando necessário.',18)
s['notes'].append('A frase em destaque é trecho literal da mensagem central proposta no briefing; não é slogan oficial.')

s=new('Público: hipóteses a validar','04 / Escuta e comunidade','Briefing §3', 'Adultos interessados em conteúdos cristãos, crescimento pessoal e participação comunitária.')
for x,y,a,b in [(42,146,'Aprofundamento cristão','Identidade, fé e aplicação cotidiana da Bíblia.'),(490,146,'Desenvolvimento pessoal','Hábitos, pensamentos, escolhas e propósito.'),(42,285,'Família e relacionamentos','Comunicação, perdão e responsabilidade.'),(490,285,'Continuidade','Rotina de aprendizado e convivência.')]:card(s,x,y,428,122,a,b,18)
band(s,'Validar no primeiro trimestre; idade, renda, localização e mercado ainda não estão definidos.')

s=new('Seis eixos para organizar o conteúdo','05 / Arquitetura editorial inicial','Briefing §4', 'Organização editorial proposta; não são etapas oficiais da metodologia.')
axes=[('Identidade','Identidade em Cristo, propósito e pertencimento.'),('Renovação da mente','Crenças, pensamentos e reflexão bíblica.'),('Vida espiritual','Fé, oração, Palavra e disciplina espiritual.'),('Vida emocional','Autoconhecimento, perdão e responsabilidade.'),('Família e relacionamentos','Comunicação, convivência, casamento e limites.'),('Desenvolvimento pessoal','Hábitos, decisões e maturidade.')]
for i,(a,b) in enumerate(axes):card(s,42+(i%3)*299,144+(i//3)*157,278,148,a,b,17)

s=new('Ecossistema e marcos previstos','06 / Produtos e experiências','Briefing §5; Plano §§2–3 e 5', 'Datas e formatos sujeitos à aprovação; preços ainda não definidos.')
text(s,'BASE CONTÍNUA',42,143,850,12,'Bold',MUTED)
text(s,'Redes sociais + podcast → comunidade WhatsApp + lives semanais',42,169,870,20)
rect(s,42,245,876,3,LINE)
for i,(date,title,body) in enumerate([('MAI/27','Livro principal','Material de referência'),('JUN/27','1º evento','Experiência coletiva'),('JUL/27','Imersão','Mínimo de 12 meses'),('SET/27','Devocional','Aplicação recorrente'),('OUT/27','2º evento','Experiência coletiva')]):
 x=42+i*178
 rect(s,x,239,13,13,ACC);text(s,date,x,215,166,13,'Bold');text(s,title,x,272,166,20,'Bold');text(s,body,x,314,158,17)
band(s,'Conteúdos, lives e comunidade gratuitos. Imersão de jul/27 requer continuidade até jun/28 ou além.')

s=new('Uma jornada de relacionamento','07 / Da descoberta ao acompanhamento','Briefing §6; Plano §1 e §9')
journey=[('Atração','Conteúdo, redes e podcast','Alcance • leads'),('Engajamento','Comunidade e lives','Adesão • presença'),('Conversão','Livros, eventos e imersão','Inscrições • matrículas'),('Retenção','Aulas, materiais e suporte','Permanência • satisfação')]
for i,(a,b,c) in enumerate(journey):
 x=42+i*222
 card(s,x,157,210,226,a,b,20);text(s,c,x+18,335,175,14,color=MUTED)
 if i<3:text(s,'→',x+207,250,25,18)
band(s,'Participação voluntária, chamadas coerentes e condições de acesso definidas por Anderson.')

s=new('Metas anuais são hipóteses','08 / Referências para acompanhamento','Briefing §9; Plano §§2 e 5', 'Propostas para aprovação • aquisição orgânica, indicações e anúncios compõem a meta de leads.')
for i,(n,l) in enumerate([('2.400','leads únicos'),('1.000','novas adesões'),('276','peças-base'),('50','lives'),('46','podcasts')]):
 x=42+i*178;rect(s,x,155,164,139,WHITE);text(s,n,x+15,177,140,34,'Serif');text(s,l,x+15,238,140,15)
text(s,'2 eventos  •  200 livros principais  •  100 devocionais\n1 turma de imersão  •  30 matrículas',42,324,876,21)
text(s,'Livros e devocionais: vendidos ou distribuídos.\nParticipação ≥ 80% • retenção ≥ 90% • satisfação ≥ 90%.',42,397,876,16,color=MUTED)
band(s,'Medir a base em dezembro; revisar metas em fevereiro, maio, agosto e novembro.',455)

months=['DEZ/26','JAN/27','FEV/27','MAR/27','ABR/27','MAI/27','JUN/27','JUL/27','AGO/27','SET/27','OUT/27','NOV/27']
priorities=['Implantação e preparação','Lançamento do movimento','Consolidação da comunidade','Crescimento e autoridade','Pré-lançamento do livro','Lançamento do livro principal','Primeiro evento','Primeira turma da imersão','Experiência dos alunos','Devocional','Segundo evento','Consolidação e próximo ciclo']
actions=['Inventário, GHL e jornada testada','Manifesto, podcast e grupo privado','Desafios, enquetes e atendimento','Cortes, indicações e manuscrito','Lista de espera, página e logística','Lançamento, pós-venda e suporte','Inscrições, check-in e fornecedores','Matrícula, acolhimento inicial e acessos','Acompanhar adesão e feedback','Lançamento e série temática','Evento e interesse em futuras ações','Auditoria e continuidade até jun/28']
for start,title in [(0,'Preparar, consolidar e lançar'),(6,'Acompanhar, aprender e continuar')]:
 s=new(title,'09 / Calendário • '+('dez/26 a mai/27' if start==0 else 'jun/27 a nov/27'),'Plano §§2–3', 'Prioridade de cada mês • calendário proposto para aprovação.')
 for j in range(6):
  i=start+j;y=149+j*53
  if j%2==0:rect(s,42,y-5,876,49,WHITE)
  text(s,months[i],55,y+6,100,15,'Bold');text(s,priorities[i],164,y,730,19,'Bold');text(s,actions[i],164,y+25,730,14,color=MUTED)

s=new('Mídia: R$ 8.600 no ciclo','10 / Proposta para aprovação','Plano §4', 'Meta Ads como canal inicial; revisão semanal e aprovação mensal de verba.')
vals=[200,500,500,600,700,1000,1200,1000,500,700,1200,500]
for i,v in enumerate(vals):
 x=48+i*73;h=v/1200*142
 rect(s,x,337-h,48,h,ACC if v==1200 else '949B91')
 text(s,f'{v:,}'.replace(',','.'),x-3,337-h-25,65,13,'Bold');text(s,months[i][:3],x,350,63,12,color=MUTED)
for i,(label,num) in enumerate([('Aquisição','R$ 3.210'),('Engajamento','R$ 1.460'),('Remarketing','R$ 1.700'),('Conversão','R$ 2.230')]):
 x=42+i*222;text(s,label,x,402,210,13,color=MUTED);text(s,num,x,427,210,21,'Bold')
text(s,'Públicos amplos e temas contextuais; sem segmentação por crença ou vulnerabilidade.',42,472,876,12,color=MUTED)

s=new('Operação: R$ 30.050 no cenário base','11 / Orçamento proposto','Plano §8', 'Estimativa anual de desembolso; mídia já está incluída neste total.')
rows=[('Design — proposta original','7.250'),('Possível extensão de design','3.900'),('Mídia paga','8.600'),('Ferramentas, IA e automações','2.400'),('Infraestrutura de dois eventos','4.000'),('Brindes','1.200'),('Audiovisual complementar','1.200'),('Reserva para imprevistos','1.500')]
for i,(label,value) in enumerate(rows):
 y=143+i*34
 if i%2==0:rect(s,42,y-3,876,32,WHITE)
 text(s,label,56,y+2,670,17);text(s,'R$ '+value,759,y+2,150,17,'Bold')
text(s,'Provisões sujeitas a cotação e aprovação. Extensão de design ainda pendente.',42,430,876,13,color=MUTED)
text(s,'Fora do total: MacBook (remuneração de Yvens), impressão/envio de livros e taxas de pagamento.',42,461,876,12,color=MUTED)

s=new('Cenários e ritmo do desembolso','12 / Comparação para decisão','Plano §8: previsão mensal e cenários', 'Nos cenários, os demais custos permanecem constantes; varia a verba de anúncios.')
for i,(a,b,c) in enumerate([('Econômico','R$ 3.600','R$ 25.050'),('Base','R$ 8.600','R$ 30.050'),('Expansão','R$ 18.000','R$ 39.450')]):
 x=42+i*299;rect(s,x,150,278,206,LIGHT if i==1 else WHITE)
 text(s,a,x+19,169,245,21,'Bold');text(s,'Mídia anual',x+19,218,240,14,color=MUTED);text(s,b,x+19,242,240,24,'Serif');text(s,'Operação anual: '+c,x+19,306,243,16,'Bold')
text(s,'Média mensal no base: R$ 2.504,17\nPicos previstos: dezembro R$ 4.625; junho e outubro R$ 4.875 cada.',42,393,876,18)
text(s,'Pagamento ao designer depende de acordo; o fluxo mensal é uma provisão.',42,466,876,13,color=MUTED)

s=new('GoHighLevel como núcleo da operação','13 / Tecnologia e automações','Briefing §8; Plano §7', 'CRM = organização dos contatos e da jornada de relacionamento.')
card(s,42,147,278,263,'Organizar','Inventário e backup dos ativos.\n\nCadastros, interesses declarados, inscrições e matrículas.',19)
card(s,341,147,278,263,'Acompanhar','Boas-vindas, lembretes de live, eventos, aulas e suporte.\n\nAutorização de contato e descadastro.',19)
card(s,640,147,278,263,'Medir e apoiar','Painel de aquisição, participação, retenção e despesas.\n\nChatbot com base aprovada e encaminhamento humano.',19)
band(s,'Testar cada jornada antes de ativar. Questões ministeriais e pessoais seguem para humanos.')

s=new('Pessoas responsáveis por cada frente','14 / Equipe e supervisão','Briefing §8; Plano §6')
for x,y,a,b in [(42,143,'Anderson Gandra','Metodologia, direção ministerial, conteúdo, livros, gravações, lives, aulas e eventos.'),(490,143,'Yvens Arruda','Estratégia, marketing, CRM, tecnologia, campanhas, comunidade, suporte e indicadores.'),(42,304,'Marco Antonio • humano','Identidade oficial, livros, página inicial e materiais conforme proposta; extensão após seis meses a aprovar.'),(490,304,'Agentes de IA','Apoio à produção, calendário, análises, fluxos e respostas operacionais sob supervisão de Yvens.')]:card(s,x,y,428,145,a,b,18)
text(s,'Identidade oficial pendente. Marco Antonio é o designer humano; não é o agente Marco.',42,471,876,12,color=MUTED)

s=new('Rotina semanal e produção com IA','15 / Execução com revisão humana','Plano §6; Painel: lacuna de transcrição')
week=[('SEG','Indicadores, pautas e prioridades'),('TER','Criativos, textos e testes'),('QUA','Distribuição e preparo da live'),('QUI','Campanhas, atendimento e inscrições'),('SEX','Resultados, programação e pendências')]
for i,(a,b) in enumerate(week):
 x=42+i*178;rect(s,x,141,164,128,WHITE);text(s,a,x+13,155,140,15,'Bold');text(s,b,x+13,190,139,16)
text(s,'DO ENCONTRO AO PRÓXIMO CALENDÁRIO',42,295,876,12,'Bold',MUTED)
steps=['Anderson grava','IA transcreve','Rascunhos e cortes','Revisão e aprovação','Programar e medir','Aprender e ajustar']
for i,label in enumerate(steps):
 x=42+(i%3)*299;y=323+(i//3)*61;rect(s,x,y,278,47,LIGHT);text(s,f'{i+1}. '+label,x+12,y+14,257,16)
text(s,'Live: dia a combinar com Anderson. Transcrição e cortes ainda sem responsável dedicado.',42,469,876,12,color=MUTED)

s=new('Aprovar a base para começar','16 / Decisões e próximos passos','Briefing §10; Plano §§9–11; Painel: decisões pendentes')
card(s,42,143,278,248,'Anderson','Briefing e metodologia.\nConteúdo e referências.\nTítulos, preços e bolsas.\nCurrículo e continuidade da imersão.\nAgenda de gravações e lives.',18)
card(s,341,143,278,248,'Yvens e responsáveis','Verba de dezembro.\nCalendário e indicadores.\nAcessos e inventário.\nCapacidade de suporte.\nLogística e fornecedores.',18)
card(s,640,143,278,248,'Marco Antonio','Identidade oficial.\nMateriais e direitos de uso.\nModelos iniciais.\nEscopo de seis meses e possível extensão.',18)
text(s,'Propósito do ciclo: servir pessoas por meio da verdade bíblica,\nda renovação da mente e da vida em comunidade.',42,428,876,22,'Serif')

# Notas de apresentação e fontes completas.
source_dir=OUT.parent/'01 - Documentos base'
for s in slides:
 s['notes'] += ['Documentos lidos integralmente: '+str(source_dir/'Briefing geral v1.0 (nov-2026).md'),str(source_dir/'Plano de ação anual dez-2026 a nov-2027.md'),'O segundo documento é idêntico ao Anexo B do briefing; não foi contado como plano adicional.']

prs=Presentation();prs.slide_width=Inches(13.333333);prs.slide_height=Inches(7.5)
prs.core_properties.title='Projeto Contra-Ataque — briefing e plano anual'
prs.core_properties.subject='Proposta para aprovação • visual provisório'
prs.core_properties.author='Projeto Contra-Ataque'
c=canvas.Canvas(str(OUT/(BASE+'.pdf')),pagesize=(W,H));c.setTitle(prs.core_properties.title);c.setAuthor('Projeto Contra-Ataque')
font_names={'Sans':'DejaVu Sans','Bold':'DejaVu Sans','Serif':'DejaVu Serif'}
for s in slides:
 slide=prs.slides.add_slide(prs.slide_layouts[6])
 for a in s['items']:
  if a['kind']=='rect':
   shape=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,Pt(a['x']),Pt(a['y']),Pt(a['w']),Pt(a['h']));shape.fill.solid();shape.fill.fore_color.rgb=RGBColor.from_string(a['c']);shape.line.fill.background()
   c.setFillColor(HexColor('#'+a['c']));c.rect(a['x'],H-a['y']-a['h'],a['w'],a['h'],stroke=0,fill=1)
  else:
   box=slide.shapes.add_textbox(Pt(a['x']),Pt(a['y']),Pt(a['w']+4),Pt(a['size']*1.5));tf=box.text_frame;tf.word_wrap=False
   tf.margin_left=tf.margin_right=tf.margin_top=tf.margin_bottom=0
   p=tf.paragraphs[0];p.text=a['t'];p.space_before=p.space_after=Pt(0);p.line_spacing=1
   p.font.name=font_names[a['font']];p.font.size=Pt(a['size']);p.font.bold=a['font']=='Bold';p.font.color.rgb=RGBColor.from_string(a['c'])
   c.setFont(a['font'],a['size']);c.setFillColor(HexColor('#'+a['c']));c.drawString(a['x'],H-a['y']-a['size']*.94,a['t'])
 slide.notes_slide.notes_text_frame.text='\n'.join(s['notes'])
 c.showPage()
prs.save(OUT/(BASE+'.pptx'));c.save()
(ROOT/'slides.json').write_text(json.dumps(slides,ensure_ascii=False,indent=2))
print('Gerados',len(slides),'slides.');print('\n'.join(f'{i+1}. {s["title"]}' for i,s in enumerate(slides)))
