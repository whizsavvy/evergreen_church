from pptx import Presentation
from pptx.util import Pt, Cm
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.enum.text import MSO_AUTO_SIZE  # Correct import location for MSO_AUTO_SIZE
from pptx.enum.text import MSO_ANCHOR
import re
import datetime

today = datetime.datetime.now().strftime('%Y-%m-%d')


exec(open("EvergreenSlideMaker/setting.py").read())

hymn_list = ['내 영혼의 그윽히 깊은데서', '크신 내 주님', '주님 약속하신 말씀 위에서', '기대 / 그대 안에서', '주가 일하시네']
def create_presentation(hymn_list=[]):
    prs = Presentation()
    prs.slide_width = Cm(33.867)
    prs.slide_height = Cm(19.05)
    directory = folder_path+"/bible"
    pic_dic = folder_path+"/image/"
    add_image_slide(prs, pic_dic+'2026.png', text='주일 1부 예배')
    add_image_slide(prs, pic_dic+'2026.png', text='주일 2부 예배')

    add_blank_slide(prs)
    add_hymn_slide(prs, hymn_list[0])
    add_hymn_slide(prs, hymn_list[1])
    add_hymn_slide(prs, hymn_list[2])
    # add_image_slide(prs, pic_dic+'신앙고백.png')
    add_image_slide(prs, pic_dic+'2026_신앙고백1.JPG')
    add_image_slide(prs, pic_dic+'2026_신앙고백2.JPG')
    # add_card_slide(prs, input_text= '신앙고백', background_color='000000')
    add_hymn_slide(prs, hymn_list[3])

    add_blank_slide(prs)
   
    add_bible_slide(prs, directory, "사무엘상", "16:1")
    add_subtitle_slide(prs, input_text="내가 한 왕을 보았느니라 (사무엘상 16:1)")
    
    add_subtitle_slide(prs, input_text="1. 하나님은 새 일을 준비하고 계신다")
    add_bible_slide(prs, directory, "사무엘상", "16:1")
    add_subtitle_slide(prs, input_text="내가 그의 아들 중에서 한 왕을 보았느니라")
    add_subtitle_slide(prs, input_text="뿔에 기름을 채워 가지고 가라")
    
    add_subtitle_slide(prs, input_text="2. 하나님께서는 사람의 중심을 보신다")
    add_bible_slide(prs, directory, "사무엘상", "16:6")
    add_bible_slide(prs, directory, "사무엘상", "16:7")
    add_bible_slide(prs, directory, "사도행전", "13:22")
    add_subtitle_slide(prs, input_text="사람은 외모를 보거니와")
    add_bible_slide(prs, directory, "시편", "51:17")
    add_bible_slide(prs, directory, "히브리서", "6:10")
    add_bible_slide(prs, directory, "마태복음", "10:42")
    
    add_subtitle_slide(prs, input_text="3. 하나님께서 부르신 사람에게 성령으로 함께하신다")
    add_bible_slide(prs, directory, "사무엘상", "16:11")
    add_bible_slide(prs, directory, "시편", "78:70", "78:72")
    add_bible_slide(prs, directory, "누가복음", "16:10")
    add_bible_slide(prs, directory, "사무엘상", "16:12")
    add_subtitle_slide(prs, input_text="이가 그니 일어나 기름을 부으라")
    add_bible_slide(prs, directory, "사무엘상", "16:13")
    add_subtitle_slide(prs, input_text="사명은 성령의 능력으로 감당하는 것")
    add_bible_slide(prs, directory, "스가랴", "4:6")
    add_bible_slide(prs, directory, "사도행전", "1:8")

    add_hymn_slide(prs, hymn_list[4])
    
    # add_card_slide(prs, input_text= '성찬')
    # add_hymn_slide(prs,  '나 같은 죄인 살리신')
    add_card_slide(prs, input_text= '통성기도')
    add_card_slide(prs, input_text= '광고')
    # add_card_slide(prs, input_text= '파송기도 및 축복')
    # add_hymn_slide(prs, hymn_list[7])
    add_hymn_slide(prs,  '나의 기도하는 것보다')
    
    add_card_slide(prs, input_text= '축도')

    prs.save(F'2026/{today}_늘푸른교회_.pptx')

create_presentation(hymn_list)
