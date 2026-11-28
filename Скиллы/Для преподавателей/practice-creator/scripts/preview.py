import re,html,sys
t=open(sys.argv[1],encoding='utf8').read()
t=re.sub(r'<(tr|p|h1|h2|li)[^>]*>','\n',t); t=re.sub(r'<t[dh][^>]*>',' | ',t); t=re.sub(r'<[^>]+>','',t)
t=html.unescape(t)
a=sys.argv[2] if len(sys.argv)>2 else '4. ЗАДАЧИ С ОБРАЗЦОМ'
i=t.find(a); open('prev.txt','w',encoding='utf8').write(t[i:])
