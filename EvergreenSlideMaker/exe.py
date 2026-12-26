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

hymn_list = ['내 안에 가장 귀한 것', '거룩하신 전능의 주', '내가 늘 의지하는 예수', '주님의 선하심']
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

    # add_image_slide(prs, pic_dic+'신앙고백.png')
    add_image_slide(prs, pic_dic+'2026_신앙고백1.JPG')
    add_image_slide(prs, pic_dic+'2026_신앙고백2.JPG')
    # add_card_slide(prs, input_text= '신앙고백', background_color='000000')
    add_hymn_slide(prs, hymn_list[2])
    add_hymn_slide(prs, hymn_list[3])


    add_blank_slide(prs)
   
    # add_bible_slide(prs, directory, "요한복음", "1:14", "1:18")
    # add_subtitle_slide(prs, input_text="우리 가운데 거하시매 (요한복음 1:14~18)")
    # add_subtitle_slide(prs, input_text="1. 말씀이 육신이 되셨습니다")
    # add_bible_slide(prs, directory, "요한복음", "1:14")
    # add_subtitle_slide(prs, input_text="1) 우리의 삶을 경험하셨습니다")
    # add_bible_slide(prs, directory, "마태복음", "4:2")
    # add_bible_slide(prs, directory, "요한복음", "4:6")
    # add_bible_slide(prs, directory, "마가복음", "4:38")
    # add_bible_slide(prs, directory, "요한복음", "11:35")
    # add_bible_slide(prs, directory, "히브리서", "4:15")
    # add_subtitle_slide(prs, input_text="2) 하나님께서는 우리의 현실 속으로 들어오셨습니다")
    # add_subtitle_slide(prs, input_text="2. 우리 가운데 거하셨습니다")
    # add_subtitle_slide(prs, input_text="1) 우리 가운데 장막을 치신 하나님")
    # add_bible_slide(prs, directory, "출애굽기", "25:8")
    # add_subtitle_slide(prs, input_text="구약의 성막과 성육신하신 예수님")
    # add_subtitle_slide(prs, input_text="2) 예수님께서는 사람들의 삶 속에 거하셨습니다")
    # add_subtitle_slide(prs, input_text="3) 하나님의 함께하심을 어떻게 경험할 수 있을까요?")
    # add_bible_slide(prs, directory, "요한복음", "14:16", "14:17")
    # add_subtitle_slide(prs, input_text="3. 은혜 위에 은혜를 주셨습니다")
    # add_bible_slide(prs, directory, "요한복음", "1:16")
    # add_subtitle_slide(prs, input_text="1) 충만하신 분으로부터 받는 은혜")
    # add_bible_slide(prs, directory, "요한복음", "1:17")    
    # add_subtitle_slide(prs, input_text="2) 은혜는 우리의 과거와 현재를 새롭게 합니다")
    # add_subtitle_slide(prs, input_text="3) 예수님을 통해 하나님을 알게 됩니다")
    # add_bible_slide(prs, directory, "요한복음", "1:18")
    # add_subtitle_slide(prs, input_text="4) 받은 은혜를 흘려 보내는 성탄절")
    # add_bible_slide(prs, directory, "요한복음", "1:11", "1:12")

    # add_hymn_slide(prs,  '나의 하나님')

    
    # add_card_slide(prs, input_text= '성찬')
    # add_hymn_slide(prs,  '나 같은 죄인 살리신')
    add_card_slide(prs, input_text= '통성기도')
    add_card_slide(prs, input_text= '광고')
    # add_card_slide(prs, input_text= '파송기도 및 축복')
    # add_hymn_slide(prs, hymn_list[7])
    add_hymn_slide(prs,  '참 반가운 성도여')
    
    add_card_slide(prs, input_text= '축도')

    prs.save(F'2026/{today}_늘푸른교회_.pptx')

create_presentation(hymn_list)
