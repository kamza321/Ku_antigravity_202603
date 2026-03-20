from pptx import Presentation
from pptx.util import Inches, Pt
import os

def create_ppt():
    prs = Presentation()

    # Slide 1: Title Slide
    title_slide_layout = prs.slide_layouts[0]
    slide1 = prs.slides.add_slide(title_slide_layout)
    title1 = slide1.shapes.title
    subtitle1 = slide1.placeholders[1]

    title1.text = "AI와 후각 수용체를 활용한 질병 조기 진단"
    subtitle1.text = "인공지능 기반 바이오 전자 코 기술의 임상적 응용\n\n발표자: [이름]"

    # Slide 2
    blank_slide_layout = prs.slide_layouts[5] # Title Only
    slide2 = prs.slides.add_slide(blank_slide_layout)
    slide2.shapes.title.text = "후각과 질병의 상관관계 (호흡 바이오마커)"

    txBox2 = slide2.shapes.add_textbox(Inches(0.5), Inches(1.5), Inches(4.5), Inches(5))
    tf2 = txBox2.text_frame
    tf2.word_wrap = True
    for text in [
        "• 특정 질환 발생 시 체내 대사 변화로 인한 특유의 극미량 휘발성 유기 화합물(VOCs) 배출",
        "• 암, 파킨슨병, 당뇨 등 중증 질환마다 고유의 '냄새 지문' 형성",
        "• 호흡 및 땀에 섞인 분자 단위 바이오마커 분석의 임상적 중요성 증대"
    ]:
        p = tf2.add_paragraph()
        p.text = text
        p.font.size = Pt(18)
    
    img_path_1 = "/Users/jinmeiling/.gemini/antigravity/brain/96e1466d-8ccd-498d-9d78-410b6cbeef9a/nano_banana_sensor_1_1773969783711.png"
    if os.path.exists(img_path_1):
        slide2.shapes.add_picture(img_path_1, Inches(5), Inches(2), width=Inches(4.5))

    # Slide 3
    slide3 = prs.slides.add_slide(blank_slide_layout)
    slide3.shapes.title.text = "후각 수용체 모델링 (바이오 전자 코)"

    txBox3 = slide3.shapes.add_textbox(Inches(0.5), Inches(1.5), Inches(4.5), Inches(5))
    tf3 = txBox3.text_frame
    tf3.word_wrap = True
    for text in [
        "• 인체의 생물학적 후각 메커니즘을 완벽히 모방한 인공 후각 어레이 시스템 도입",
        "• 표면적을 극대화한 나노 단위의 수용체 결합 플랫폼(시각적 메타포 참조) 설계",
        "• 극미량(ppt 단위)의 단일 타겟 분자를 높은 특이성으로 전기적 신호로 변환"
    ]:
        p = tf3.add_paragraph()
        p.text = text
        p.font.size = Pt(18)

    img_path_2 = "/Users/jinmeiling/.gemini/antigravity/brain/96e1466d-8ccd-498d-9d78-410b6cbeef9a/nano_banana_receptor_2_1773969831971.png"
    if os.path.exists(img_path_2):
        slide3.shapes.add_picture(img_path_2, Inches(5), Inches(2), width=Inches(4.5))

    # Slide 4
    slide4 = prs.slides.add_slide(blank_slide_layout)
    slide4.shapes.title.text = "인공지능(AI) 데이터 패턴 분석"

    txBox4 = slide4.shapes.add_textbox(Inches(0.5), Inches(1.5), Inches(4.5), Inches(5))
    tf4 = txBox4.text_frame
    tf4.word_wrap = True
    for text in [
        "• 다차원 센서에서 생성된 복잡하고 노이즈가 많은 비선형 후각 신호 실시간 수신",
        "• 딥러닝 기반 패턴 인식 알고리즘을 통한 방대한 임상 스펙트럼 데이터베이스 정밀 대조",
        "• 사람의 뇌가 냄새를 식별하는 과정을 AI가 대체하여 진단 정확도를 기하급수적으로 향상"
    ]:
        p = tf4.add_paragraph()
        p.text = text
        p.font.size = Pt(18)

    img_path_3 = "/Users/jinmeiling/.gemini/antigravity/brain/96e1466d-8ccd-498d-9d78-410b6cbeef9a/nano_banana_diagnosis_3_1773969868485.png"
    if os.path.exists(img_path_3):
        slide4.shapes.add_picture(img_path_3, Inches(5), Inches(2), width=Inches(4.5))

    # Slide 5
    slide5 = prs.slides.add_slide(blank_slide_layout)
    slide5.shapes.title.text = "결론 및 맞춤형 예방 의학의 미래"

    txBox5 = slide5.shapes.add_textbox(Inches(0.5), Inches(1.5), Inches(4.5), Inches(5))
    tf5 = text_frame = txBox5.text_frame
    tf5.word_wrap = True
    for text in [
        "• 주삿바늘, 조직 채취가 전혀 필요 없는 비침습적이고 빠르고 정확한 조기 질병 진단 확보",
        "• 스마트폰, 웨어러블 스마트 기기와 연동을 통한 일상 생활에서의 밀착 건강 모니터링",
        "• 질환 징후 사전 감지를 통한 예방 중심의 진정한 개인 맞춤형 의료 서비스 론칭 기대"
    ]:
        p = tf5.add_paragraph()
        p.text = text
        p.font.size = Pt(18)

    img_path_4 = "/Users/jinmeiling/.gemini/antigravity/brain/96e1466d-8ccd-498d-9d78-410b6cbeef9a/nano_banana_abstract_4_1773969907892.png"
    if os.path.exists(img_path_4):
        slide5.shapes.add_picture(img_path_4, Inches(5), Inches(2), width=Inches(4.5))

    prs.save("/Users/jinmeiling/Ku_antigravity_20261/AI_Olfactory_Disease_Diagnosis.pptx")
    print("Presentation saved successfully at /Users/jinmeiling/Ku_antigravity_20261/AI_Olfactory_Disease_Diagnosis.pptx")

if __name__ == '__main__':
    create_ppt()
