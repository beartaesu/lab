# -*- coding: utf-8 -*-
"""
Markdown을 PowerPoint로 변환하는 스크립트
필요 패키지: pip install python-pptx markdown
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
import re

def parse_markdown(md_file):
    """Markdown 파일을 파싱하여 슬라이드 데이터로 변환"""
    with open(md_file, 'r', encoding='utf-8') as f:
        content = f.read()
    
    slides = []
    current_slide = None
    
    lines = content.split('\n')
    i = 0
    
    while i < len(lines):
        line = lines[i].strip()
        
        # H1 제목 (# ) - 타이틀 슬라이드
        if line.startswith('# '):
            if current_slide:
                slides.append(current_slide)
            current_slide = {
                'type': 'title',
                'title': line[2:],
                'content': []
            }
        
        # H2 제목 (## ) - 섹션 슬라이드
        elif line.startswith('## '):
            if current_slide:
                slides.append(current_slide)
            current_slide = {
                'type': 'section',
                'title': line[3:],
                'content': []
            }
        
        # H3 제목 (### ) - 콘텐츠 슬라이드
        elif line.startswith('### '):
            if current_slide:
                slides.append(current_slide)
            current_slide = {
                'type': 'content',
                'title': line[4:],
                'content': []
            }
        
        # 이미지 (![alt](path))
        elif line.startswith('!['):
            match = re.match(r'!\[(.*?)\]\((.*?)\)', line)
            if match and current_slide:
                current_slide['content'].append({
                    'type': 'image',
                    'alt': match.group(1),
                    'path': match.group(2)
                })
        
        # 코드 블록 시작
        elif line.startswith('```'):
            code_lines = []
            i += 1
            while i < len(lines) and not lines[i].strip().startswith('```'):
                code_lines.append(lines[i])
                i += 1
            if current_slide:
                current_slide['content'].append({
                    'type': 'code',
                    'text': '\n'.join(code_lines)
                })
        
        # 불릿 포인트 (- 또는 *)
        elif line.startswith('- ') or line.startswith('* '):
            if current_slide:
                # 볼드 텍스트 처리 (**text**)
                text = line[2:]
                text = re.sub(r'\*\*(.*?)\*\*', r'\1', text)  # 볼드 제거
                current_slide['content'].append({
                    'type': 'bullet',
                    'text': text,
                    'level': 0
                })
        
        # 일반 텍스트
        elif line and not line.startswith('#') and not line.startswith('---'):
            if current_slide:
                current_slide['content'].append({
                    'type': 'text',
                    'text': line
                })
        
        i += 1
    
    if current_slide:
        slides.append(current_slide)
    
    return slides

def create_presentation(slides, output_file):
    """슬라이드 데이터로 PowerPoint 생성"""
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    for slide_data in slides:
        if slide_data['type'] == 'title':
            # 타이틀 슬라이드
            slide_layout = prs.slide_layouts[0]  # Title Slide
            slide = prs.slides.add_slide(slide_layout)
            title = slide.shapes.title
            title.text = slide_data['title']
            
            # 부제목이 있으면 추가
            if slide_data['content']:
                subtitle = slide.placeholders[1]
                subtitle_text = '\n'.join([
                    item['text'] for item in slide_data['content'] 
                    if item.get('type') == 'text'
                ])
                if subtitle_text:
                    subtitle.text = subtitle_text
        
        elif slide_data['type'] == 'section':
            # 섹션 슬라이드 (큰 제목만)
            slide_layout = prs.slide_layouts[2]  # Section Header
            slide = prs.slides.add_slide(slide_layout)
            title = slide.shapes.title
            title.text = slide_data['title']
            
            # 이모지 제거
            title.text = re.sub(r'[^\w\s가-힣]', '', title.text).strip()
        
        elif slide_data['type'] == 'content':
            # 콘텐츠 슬라이드
            slide_layout = prs.slide_layouts[1]  # Title and Content
            slide = prs.slides.add_slide(slide_layout)
            title = slide.shapes.title
            title.text = slide_data['title']
            
            # 콘텐츠 추가
            if slide_data['content']:
                # 텍스트 박스 생성
                left = Inches(0.5)
                top = Inches(1.5)
                width = Inches(9)
                height = Inches(5.5)
                
                txBox = slide.shapes.add_textbox(left, top, width, height)
                tf = txBox.text_frame
                tf.word_wrap = True
                
                for item in slide_data['content']:
                    if item['type'] == 'bullet':
                        p = tf.add_paragraph()
                        p.text = item['text']
                        p.level = item.get('level', 0)
                        p.font.size = Pt(14)
                    
                    elif item['type'] == 'text':
                        p = tf.add_paragraph()
                        p.text = item['text']
                        p.font.size = Pt(12)
                        p.font.italic = True
                        p.font.color.rgb = RGBColor(100, 100, 100)
                    
                    elif item['type'] == 'code':
                        p = tf.add_paragraph()
                        p.text = item['text']
                        p.font.name = 'Consolas'
                        p.font.size = Pt(10)
                        p.font.color.rgb = RGBColor(0, 0, 0)
                    
                    elif item['type'] == 'image':
                        # 이미지 추가 (경로가 유효한 경우)
                        try:
                            img_path = item['path']
                            left = Inches(2)
                            top = Inches(2)
                            slide.shapes.add_picture(img_path, left, top, width=Inches(6))
                        except:
                            # 이미지 로드 실패 시 텍스트로 표시
                            p = tf.add_paragraph()
                            p.text = f"[이미지: {item['alt']}]"
                            p.font.italic = True
    
    prs.save(output_file)
    print(f"✅ PowerPoint 파일이 생성되었습니다: {output_file}")

def main():
    """메인 함수"""
    import sys
    
    if len(sys.argv) < 2:
        print("사용법: python md_to_ppt.py <markdown_file> [output_file]")
        print("예시: python md_to_ppt.py FEATURES.md FEATURES.pptx")
        sys.exit(1)
    
    md_file = sys.argv[1]
    output_file = sys.argv[2] if len(sys.argv) > 2 else md_file.replace('.md', '.pptx')
    
    print(f"📄 Markdown 파일 읽는 중: {md_file}")
    slides = parse_markdown(md_file)
    print(f"📊 총 {len(slides)}개 슬라이드 생성 예정")
    
    print(f"🎨 PowerPoint 생성 중...")
    create_presentation(slides, output_file)

if __name__ == '__main__':
    main()
