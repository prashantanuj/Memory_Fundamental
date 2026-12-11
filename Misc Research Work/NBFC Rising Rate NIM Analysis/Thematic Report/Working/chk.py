import re
s=open('nbfc_report.py',encoding='utf-8').read()
i=s.index('# =============================================================== cover')
exec(s[:i])
print('GRB',GR['B'])
print('GRA',GR['A'])
for k in range(N):
    i=k
    print(f"{NB[i][:26]:26} fl{INP[i][5]*100:4.0f} fb{INP[i][2]*100:4.0f} st{INP[i][3]*100:3.0f} lt{INP[i][4]*100:4.0f} | b28 {SB28[i][6]*100:+5.1f} s28 {SS28[i][6]*100:+5.1f} u {SU28[i][6]*100:+5.1f} | gap {LAD[i][7]*100:+4.0f} | D/E26 {D6[NB[i]]['borr'][3]/D6[NB[i]]['nw'][3]:.1f}")
ch=sorted(range(N),key=lambda i:-(MDt[i][12]-MDt[i][10]))[:6]
print([(SH[i],round(MDt[i][10]/100),round(MDt[i][12]/100)) for i in ch])
