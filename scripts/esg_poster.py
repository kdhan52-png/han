from PIL import Image, ImageDraw, ImageFont
# 배경 base.png(1920x1080, AI 생성 아이소메트릭 그림) 위에 제목·2026년도 배지·번호 카드·CI·AI 워터마크를 합성
# 상세 구현은 로컬 poster3.py 참고 (CI는 공모 포스터에서 크롭)
B="/usr/share/fonts/noto/NotoSansCJK-Bold.ttc"
F=lambda s:ImageFont.truetype(B,s,index=1)
g=Image.open('base.png').convert('RGB');d=ImageDraw.Draw(g)
d.rounded_rectangle([70,40,270,100],30,fill=(255,200,30),outline='white',width=4)
d.text((170,70),'2026년도',font=F(38),fill=(20,25,70),anchor='mm')
d.text((295,52),'생성형 AI로 그린 사학연금 ESG · 환경(E)',font=F(36),fill=(40,70,120))
d.text((70,100),'버려진 현수막의',font=F(86),fill=(235,60,40))
d.text((70,200),'우산 반전 이야기',font=F(86),fill=(235,60,40))
d.text((960,1061),'AI 생성물 | 본 포스터의 이미지는 생성형 AI로 제작되었습니다',font=F(21),fill='white',anchor='mm')
g.save('esg_poster_E.png')
