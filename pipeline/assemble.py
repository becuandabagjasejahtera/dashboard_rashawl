s=open('pipeline/template.html').read()
for k,f in [('__SALES__','sales.json'),('__KAS__','kas.json'),('__LR__','lr.json')]:
    d=open('pipeline/'+f).read().replace('</','<\\/')
    s=s.replace(k,d,1)
open('index.html','w').write(s)
print(len(s))
