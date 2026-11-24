import streamlit as st
import io,json,time
from datetime import datetime
from xml.sax.saxutils import escape
from openpyxl import Workbook
from reportlab.platypus import SimpleDocTemplate,Paragraph,Spacer,Image
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.graphics import renderSVG
from reportlab.graphics.shapes import Drawing, Rect, Circle, String, Line, Polygon

# Cada atividade contém enunciado e, quando necessário, campos específicos.
def q(t,fields=None,options=None): return dict(text=t,fields=fields or ['Resposta'],options=options)
def email(t,to): return q(t+'\nEndereço fictício do destinatário: '+to,['E-mail(s)','Assunto','Texto'])
M=[
('Liderança e postura profissional',20,[q(t) for t in [
'O que significa ser líder para você?', 'Como se apresentaria à equipe no primeiro dia?', 'Como conquistaria respeito sem ser autoritária?', 'Um colaborador experiente desejava ocupar sua posição. Como construiria uma relação profissional com ele?', 'Um colaborador faz piadas em momentos que exigem seriedade. Como conversaria com ele?', 'Um colaborador resiste a mudanças. Como buscaria sua colaboração?', 'Uma colaboradora nova está empolgada e os demais desmotivados. Como envolveria todos?', 'Dois colaboradores discutem na frente de um cliente. Como agiria?', 'Um colaborador transforma suas orientações em piadas diante da equipe. Como se posicionaria?', 'Como manteria proximidade com a equipe sem deixar de cobrar responsabilidades?']]),
('Incentivo e produtividade',15,[q(t) for t in [
'A equipe está desmotivada. Como buscaria entender as causas e melhorar o ambiente?', 'A loja está sem clientes há duas horas. O que você e a equipe poderiam fazer?', 'Um colaborador termina suas tarefas enquanto outro está sobrecarregado. Como organizaria o trabalho?', 'Como incentivaria os colaboradores a ajudarem uns aos outros?', 'Um colaborador diz: Sempre fizemos assim, não precisamos mudar. Como responderia?', 'Como reconheceria um bom desempenho?', 'O Natal está chegando. Que ações proporia para tornar a loja acolhedora e envolver a equipe?', 'Proponha três melhorias sem custo para o ambiente de trabalho.', 'Como incentivaria sugestões de melhorias e acompanharia sua execução?', 'Uma tarefa delegada não foi concluída. Como conversaria com o responsável e evitaria a repetição?']]),
('Vendas e desenvolvimento comercial',25,[q(t) for t in [
'Uma loja que faturava R$ 80 mil por mês atualmente não chega a R$ 20 mil. Quais seriam suas primeiras ações?', 'Por que um cliente escolheria nossa empresa em vez de uma concorrente?', 'Como incentivaria a equipe a vender mais sem criar um ambiente desagradável?', 'Um cliente recebeu uma cotação (proposta de preço) e não retornou. O que faria?', 'Um cliente encontrou um serviço mais barato. Como conduziria a conversa?', 'Como buscaria novos clientes na região?', 'Como recuperaria clientes que deixaram de utilizar nossos serviços?', 'Um colaborador informa preços sem interesse em concluir a venda. Como o orientaria?', 'Quais informações acompanharia diariamente para saber se as vendas estão melhorando?', 'Crie uma ação comercial para divulgar os serviços da loja.', 'Como identificaria os motivos pelos quais clientes não contratam após receber uma cotação?', 'Como envolveria a equipe em metas comerciais e celebraria os resultados?']]),
('Organização, disciplina e padrões',15,[q(t) for t in [
'A empresa proíbe celulares pessoais durante o trabalho e oferece armários individuais. Alguns colaboradores não respeitam a regra. Como agiria?', 'Bolsas, sapatos e objetos pessoais ficam espalhados apesar dos armários individuais. Como resolveria?', 'Após orientação, os pertences voltaram a ficar fora dos armários. Como acompanharia a situação?', 'Um colaborador afirma que uma regra nunca foi cobrada antes. Como responderia?', 'Como garantiria tratamento justo e cumprimento das regras independentemente do tempo de empresa?', 'A copa é compartilhada com os armários e está desorganizada. Como organizaria o espaço?', 'Um colaborador utiliza a copa para dormir, embora seja destinada às refeições e acesso aos armários. Como conversaria respeitando seu intervalo e buscando orientação sobre local adequado de descanso?', 'Restos de alimentos e embalagens ficam na copa. Como envolveria todos na conservação?', 'Colaboradores fazem refeições nas mesas de trabalho apesar de existir copa. Como orientaria?', 'A gestão definiu padrão visual da marca Azul, inclusive para garrafas e objetos expostos. Há itens fora do padrão. Como agiria?', 'Um colaborador está sem uniforme completo, crachá ou calçado de segurança exigido para sua atividade. Como conduziria?', 'Toda segunda-feira a equipe deve conferir materiais e mercadorias aguardando retirada, registrar as informações no aplicativo da empresa e enviar o retorno à gestora, que providencia a reposição. Como organizaria e acompanharia essa rotina?', 'O aplicativo de conferência não foi preenchido na segunda-feira. Como resolveria e comunicaria?', 'Um material está acabando antes da próxima conferência. Como evitaria a falta?', 'Crie uma lista de conferência de abertura e fechamento da loja, incluindo apresentação, limpeza e manutenção dos padrões ensinados pela gestão.']]),
('Atendimento ao cliente',10,[q(t) for t in [
'Um cliente entra enquanto os colaboradores conversam e ninguém o atende. Como agiria?', 'Um colaborador atende sem entusiasmo, responde apenas ao que é perguntado e não apresenta os serviços. Como o orientaria?', 'Um colaborador demonstra impaciência e parece estar fazendo um favor ao cliente. Como conversaria com ele?', 'Como incentivaria atendimento acolhedor e interesse pelas necessidades do cliente?', 'Um cliente saiu sem contratar e o colaborador não demonstrou interesse em concluir a venda. Como conduziria?', 'Como acompanharia a qualidade dos atendimentos presenciais, por telefone, WhatsApp e e-mail?', 'Um cliente está irritado porque sua mercadoria atrasou e você ainda não tem previsão confirmada. Escreva sua resposta como se estivesse falando com ele.', 'Se fosse cliente da loja, o que esperaria encontrar desde a chegada até a finalização do atendimento?']]),
('Comunicação, e-mails e reporte',10,[
email('Encaminhe à gestora a planilha de acompanhamento semanal. Considere que o arquivo já está anexado.','gestora@example.com'),
email('Solicite reposição à gestora: restam 10 etiquetas, 2 rolos de fita e 1 pacote de envelopes.','gestora@example.com'),
email('Um cliente solicitou ontem uma cotação de R$ 350,00 e não confirmou. Escreva um retorno comercial.','cliente@example.com'),
email('Uma empresa da região ainda não conhece nossos serviços de transporte de mercadorias. Apresente os serviços de forma geral e busque uma oportunidade comercial, sem inventar preços ou prazos.','comercial@example.com'),
email('Um cliente reclama da demora no atendimento. Você ainda está verificando o ocorrido. Responda ao cliente.','cliente@example.com'),
email('Alguns colaboradores voltaram a descumprir os padrões de organização após orientação. Relate o ocorrido à gestora e solicite apoio.','gestora@example.com'),
email('Você teve uma ideia para melhorar a apresentação da loja no Natal. Apresente a proposta à gestora e solicite aprovação.','gestora@example.com'),
email('Um cliente frequente não realiza envios há três meses. Escreva um e-mail para retomar o relacionamento.','cliente@example.com'),
q('Quais informações comunicaria diariamente à gestora?'),q('Você cometeu um erro e não sabe como resolvê-lo. Como agiria e comunicaria a situação?'),q('Recebeu um feedback com o qual não concorda. Como reagiria?'),q('Escreva uma mensagem de WhatsApp à gestora sobre o dia: 12 cotações, 4 vendas, um atraso de colaborador, resistência a uma orientação, elogio de cliente e sugestão de melhoria. Informe ações e necessidades de apoio.')]),
('Informática, aprendizado e lógica',3,[
q('A lista indica 10 caixas, mas você encontrou 9. O que faria?',['Justificativa'],['Registraria 10','Conferiria novamente e comunicaria a diferença','Registraria 9 sem comunicar','Aguardaria outra pessoa','Não sei responder']),
q('São 10h. Um relatório vence às 11h, a organização de materiais às 17h e a conferência de uniformes amanhã. Qual priorizaria?',['Justificativa'],['Uniformes','Materiais','Relatório','Não sei responder']),
q('Um cliente precisa pagar R$ 100,00 e já pagou R$ 80,00. Quanto ainda falta pagar?',['Justificativa'],['R$ 10,00','R$ 30,00','R$ 20,00','R$ 80,00','Não sei responder']),
q('Procedimento fictício: o código da mercadoria deve ter 8 dígitos. Se tiver 7, acrescente um zero à esquerda. Registre status PENDENTE e responsável Ana. Você recebeu o código 1234567.',['Código','Status','Responsável']),
q('Baixe a planilha de apoio, abra no Excel e localize o cliente Beta. Informe o código de identificação da mercadoria.'),
q('Baixe ou consulte a mesma planilha de apoio. Quais clientes possuem pagamento pendente?'),
q('Sua gestora solicita uma atividade no computador que você nunca realizou. Como buscaria aprender e concluir?'),
q('Você recebeu documentos, comprovantes e planilhas de clientes. Como organizaria os arquivos no computador?')]),
('Desafio final de liderança',2,[
q('Como seria seu primeiro dia como líder?'),q('Como organizaria a primeira semana para conhecer a equipe e identificar melhorias?'),q('Distribua atendimento, retorno de cotações, prospecção, organização, materiais, pendências e comunicação com a gestão entre os colaboradores da equipe e você. Explique como acompanharia a execução.'),q('Planeje seus primeiros 30 dias.',['Primeiros 15 dias','Objetivos em 30 dias','Acompanhamento dos resultados','Apoio necessário da gestora']),q('A equipe tem hábitos antigos: alguns demonstram entusiasmo, outros fazem piadas ou resistem às mudanças. Como transformaria o ambiente, manteria as regras, incentivaria vendas e reportaria à gestora? Quais pontos fortes e competências a desenvolver você identifica em si?')])]
# Revisão final: cenários distintos, autonomia e observação visual.
M[0][2][8]=q('Durante uma reunião, um colaborador discorda de uma orientação sua e apresenta uma sugestão diferente. Como ouviria a sugestão, decidiria e comunicaria o encaminhamento?')
M[1][2][4]=q('Uma mudança aprovada pela gestora precisa ser implementada nesta semana. Como explicaria o objetivo à equipe, organizaria a implantação e verificaria se funcionou?')
M[1][2][13-10-1]=q('Um colaborador termina suas tarefas enquanto outro está sobrecarregado. Como redistribuiria o trabalho respeitando as responsabilidades e os intervalos?')
M[2][2][7]=q('Uma empresa da região faz envios toda semana. Que perguntas faria para entender suas necessidades antes de apresentar uma proposta comercial?')
M[3][2][2]=q('Observe a ilustração fictícia da copa e dos armários. O que chama sua atenção? O que mudaria e como acompanharia a manutenção do padrão?'); M[3][2][2]['visual']='copa'
M[3][2][4]=q('Observe a ilustração fictícia do balcão de atendimento. O que considera adequado ou inadequado? Quais mudanças faria e como envolveria a equipe?'); M[3][2][4]['visual']='balcao'
M[4][2][3]=q('Um cliente chega pela primeira vez e não conhece os serviços da empresa. Simule como iniciaria a conversa, identificaria sua necessidade e apresentaria os próximos passos, sem inventar condições comerciais.')
M[4][2][4]=q('Um cliente está com pressa e outro precisa de uma explicação detalhada. Como organizaria o atendimento para que ambos se sintam respeitados?')
M[5][2][0]=q('Encaminhe à gestora a planilha de acompanhamento semanal, já anexada. Envie para gestora@example.com e supervisao@example.com, com cópia para administrativo@example.com.',['E-mail(s)','CC','Assunto','Texto'])
M[5][2][5]=q('Alguns colaboradores voltaram a descumprir os padrões de organização após orientação. Relate o ocorrido e solicite apoio. Envie para gestora@example.com, com cópia para supervisao@example.com.',['E-mail(s)','CC','Assunto','Texto'])
M[5][2][8]=q('Você pode reorganizar tarefas da equipe, mas descontos comerciais e compras precisam de autorização da gestora. Um cliente pede desconto e a equipe precisa reorganizar o balcão. O que resolveria diretamente, o que alinharia com a gestora e como reportaria?')
M[7][2][0]=q('No primeiro dia, você ainda não conhece a operação. Como se apresentaria, ouviria a equipe e alinharia com a gestora o que pode assumir imediatamente?')
M[7][2][1]=q('Na primeira semana, como identificaria os pontos de melhoria da loja e estabeleceria uma rotina de acompanhamento com a gestora?')
def visual(kind):
 d=Drawing(480,270)
 def r(x,y,w,h,c,stroke='#64748b'):d.add(Rect(x,y,w,h,fillColor=colors.HexColor(c),strokeColor=colors.HexColor(stroke)))
 def t(x,y,txt):d.add(String(x,y,txt,fontSize=11,fillColor=colors.HexColor('#25364a')))
 r(0,0,480,270,'#e9eef3');r(0,0,480,65,'#cbd5e1')
 if kind=='copa':
  for i in range(4):
   r(20+i*46,70,43,170,'#a8c4db');r(50+i*46,150,4,14,'#475569')
  r(245,95,210,18,'#ffffff');r(255,40,12,55,'#64748b');r(430,40,12,55,'#64748b')
  r(270,113,48,12,'#d9a66b');r(330,113,18,30,'#b45309');r(370,113,30,8,'#eab308')
  r(35,30,55,30,'#7c3f35');r(95,18,36,12,'#334155');r(135,18,36,12,'#334155');t(24,248,'Armários');t(310,150,'Copa')
 else:
  r(45,65,390,90,'#1769aa');r(35,155,410,15,'#ffffff');r(65,170,90,55,'#334155');r(100,160,20,10,'#334155')
  r(175,170,50,9,'#ffffff');r(195,179,55,8,'#f8fafc');r(260,170,22,45,'#dc2626');r(300,170,55,14,'#d9a66b');r(365,170,38,25,'#64748b');r(15,10,55,42,'#996b45');r(75,8,45,35,'#996b45');t(200,235,'Atendimento')
 return d

def visual_png(kind):
 return renderSVG.drawToString(visual(kind))

Q=[(mi,qi,a) for mi,(_,_,qs) in enumerate(M) for qi,a in enumerate(qs)]
VERSION='3.0'
def sheet():
 w=Workbook(); s=w.active;s.title='Clientes';
 for r in [('Código da mercadoria','Cliente','Pagamento'),('01234567','Alfa','Pendente'),('01234568','Beta','Pago'),('01234569','Delta','Pendente'),('01234570','Gama','Pago')]:s.append(r)
 for c in 'ABC':s.column_dimensions[c].width=26
 s.freeze_panes='A2';s.auto_filter.ref=s.dimensions;b=io.BytesIO();w.save(b);return b.getvalue()
def key(mi,qi):return f'{mi+1}.{qi+1}'
def complete(a,r):return all(str(r.get(f,'')).strip() for f in a['fields']) and (not a['options'] or r.get('Alternativa') in a['options'])
def pdf(d):
 b=io.BytesIO(); styles=getSampleStyleSheet();styles['Heading1'].textColor=colors.HexColor('#09284B');styles['Heading2'].textColor=colors.HexColor('#1769AA');styles['BodyText'].leading=15
 def p(t,s='BodyText'):return Paragraph(escape(str(t)).replace('\n','<br/>'),styles[s])
 story=[p('GDS LOGÍSTICA | Avaliação de liderança','Title'),p('Candidata(o): '+d['name']),p('Finalização: '+d['finished_at']),p('Tempo aproximado em sessão: '+str(round(d['elapsed']/60))+' min')]
 for mi,qi,a in Q:
  if qi==0:story.append(p(f'Módulo {mi+1:02d} — {M[mi][0]}','Heading1'))
  story.append(p(key(mi,qi)+' — '+a['text'],'Heading2'))
  if a.get('visual'):story.append(visual(a['visual']))
  if a['options']:story.append(p('Alternativas: '+' | '.join(a['options'])))
  for f,v in d['answers'].get(key(mi,qi),{}).items():story.append(p(f+': '+v))
  story.append(Spacer(1,10))
 def footer(c,doc):c.setFont('Helvetica',9);c.drawString(42,25,'GDS LOGÍSTICA — Avaliação de candidato');c.drawRightString(A4[0]-42,25,str(doc.page))
 SimpleDocTemplate(b,pagesize=A4,topMargin=42,bottomMargin=42,leftMargin=42,rightMargin=42).build(story,onFirstPage=footer,onLaterPages=footer);return b.getvalue()
def restore(raw):
 d=json.loads(raw);assert d['version']==VERSION and isinstance(d['name'],str) and d['name'].strip();assert isinstance(d['answers'],dict)
 for mi,qi,a in Q:
  r=d['answers'].get(key(mi,qi),{});assert isinstance(r,dict) and all(isinstance(v,str) for v in r.values())
 d['index']=max(0,min(len(Q)-1,int(d['index'])));d['elapsed']=max(0,float(d['elapsed']));d['finished']=bool(d.get('finished')) and all(complete(a,d['answers'].get(key(mi,qi),{})) for mi,qi,a in Q);return d

def app():
 st.set_page_config(page_title='GDS | Avaliação de Liderança',layout='centered');st.markdown('<style>h1,h2,h3{color:#1769AA} [data-testid="stHeader"]{background:#09284B} .stButton button[kind="primary"]{background:#1769AA;color:white}</style>',unsafe_allow_html=True)
 st.title('GDS LOGÍSTICA');st.caption('Avaliação de potencial | Líder de Loja')
 if 'data' not in st.session_state:
  st.write('São 80 atividades em oito módulos. Não é necessário conhecer a operação. Responda com suas próprias palavras. Pode usar Excel e calculadora. Não há limite rígido de tempo. Baixe o progresso antes de fechar a página.')
  name=st.text_input('Nome completo')
  if st.button('Iniciar avaliação',disabled=not name.strip(),type='primary'):
   st.session_state.data=dict(version=VERSION,name=name.strip(),answers={},index=0,elapsed=0,finished=False,finished_at='');st.session_state.tick=time.time();st.rerun()
  f=st.file_uploader('Continuar com arquivo de progresso desta versão',type='json')
  if f and st.button('Restaurar progresso'):
   try:st.session_state.data=restore(f.getvalue());st.session_state.tick=time.time();st.rerun()
   except Exception:st.error('Arquivo inválido ou de outra versão.')
  return
 d=st.session_state.data;t=time.time();d['elapsed']+=max(0,t-st.session_state.get('tick',t)) if not d['finished'] else 0;st.session_state.tick=t
 st.write('**Candidato(a):** '+d['name'])
 if d['finished']:
  st.success('Avaliação concluída. Baixe o PDF e encaminhe à gestora.');st.download_button('Baixar PDF completo',pdf(d),'avaliacao_lider_respostas.pdf','application/pdf',type='primary');return
 mi,qi,a=Q[d['index']];k=key(mi,qi);r=d['answers'].setdefault(k,{})
 st.header(f'Módulo {mi+1:02d} — {M[mi][0]}');st.caption(f'Atividade {qi+1} de {len(M[mi][2])} | Questão {k}')
 st.write(a['text'].replace('$', r'\$'))
 if a.get('visual'):st.image(visual_png(a['visual']),caption='Ilustração fictícia para observação')
 if qi==0:st.info('Você pode fazer uma pausa ao final de cada módulo. Baixe o progresso antes de fechar a página.')
 if mi==6 and qi in (4,5):
  st.info('Clique abaixo para baixar a planilha, abra no Excel e mantenha o arquivo aberto para as duas atividades. Depois volte ao aplicativo.');st.download_button('Baixar planilha de apoio',sheet(),'planilha_apoio.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
 if a['options']:
  opts=a['options'];v=r.get('Alternativa');r['Alternativa']=st.radio('Selecione uma alternativa',opts,index=opts.index(v) if v in opts else None,key=k+'alt') or ''
 for f in a['fields']:
  widget=st.text_input if f in ['E-mail(s)','CC','Assunto','Código','Status','Responsável'] else st.text_area
  r[f]=widget(f,value=r.get(f,''),key=k+f)
 n=sum(complete(x,d['answers'].get(key(i,j),{})) for i,j,x in Q);st.progress(n/len(Q),text=f'{n} de {len(Q)} atividades respondidas')
 c1,c2=st.columns(2)
 if c1.button('Anterior',disabled=d['index']==0):d['index']-=1;st.rerun()
 if c2.button('Próxima',disabled=d['index']==len(Q)-1,type='primary'):d['index']+=1;st.rerun()
 pending=[(idx,key(i,j)) for idx,(i,j,x) in enumerate(Q) if not complete(x,d['answers'].get(key(i,j),{}))]
 if pending and st.button('Ir para primeira pendência'):d['index']=pending[0][0];st.rerun()
 st.caption('Salve seu progresso ao terminar cada módulo ou antes de sair. Você poderá retomar pelo arquivo JSON.')
 st.download_button('Baixar progresso',json.dumps(d,ensure_ascii=False,indent=2).encode(),'progresso_lider_final.json','application/json')
 if st.button('Finalizar avaliação',disabled=bool(pending)):
  d['finished']=True;d['finished_at']=datetime.now().strftime('%d/%m/%Y %H:%M');st.rerun()
if __name__=='__main__':app()
