import json
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN

DOC_CONTENT = [
    "العنوان :",
    "الموميان: صانع الشبكات الذكية في الزراعة المستدامة – كيف يحوّل جذور النباتات إلى نظام تواصل حي يشارك إشارات الإجهاد لتوفير المياه وتعزيز الإنتاجية في ظل تغير المناخ",
    "الفئة \\ تجريبي",
    "اسم المشرفة : فاطمة المنصوري المسمى الوظيفي : معلم كيمياء",
    "اسم الطالبة الأولى : شوق الدرهم الجنسية: قطرية المستوى الدراسي : الحادي عشر – علمي",
    "اسم الطالبة الثانية : دانا خالد الجنسية : اردنية المستوى الدراسي : الحادي عشر – علمي",
    "فكرة البحث:",
    "تسعى هذه الدراسة إلى استكشاف الإمكانات الفريدة لعشبة \"الموميان\" كمحفز حيوي غير تقليدي لتحفيز الشبكات الجذرية النباتية على تبادل الإشارات الكيميائية والفيزيولوجية في حالات الإجهاد البيئي، ولا سيما الجفاف. ترتكز الفرضية على قدرة الموميان، بما يحويه من مركبات عضوية مثل الأحماض الفولفيكية والمعادن النادرة، على تعزيز إطلاق الإفرازات الجذرية (Root Exudates) وتحفيز النشاط الميكروبي الطبيعي، ما قد يسهم في خلق بيئة تواصل تحت أرضي فعالة بين النباتات المجاورة.",
    "بذلك، يتجاوز البحث التطبيقات التقليدية للموميان في التغذية أو الطب، ويقدّم تصورًا جديدًا لدوره كمكوّن استراتيجي في تطوير نظم زراعية ذكية وتكيفية تعتمد على إشارات التربة بدلاً من التدخل البشري المباشر.",
    "سؤال البحث",
    "هل يمكن لمستخلص الموميان أن يعزز قدرة الجذور النباتية في محاصيل القمح والذرة على تبادل إشارات الإجهاد الجفافي، بما يؤدي إلى رفع كفاءة استخدام المياه وزيادة الإنتاجية تحت ظروف بيئية قاسية مرتبطة بتغير المناخ؟",
    "فرضية البحث",
    "عند تطبيق مستخلص الموميان بتركيز 100 جزء في المليون على جذور نباتات القمح والذرة المعرضة لإجهاد جفاف معتدل (تقليل الري إلى 40% من الكفاءة الكاملة)، ستزداد الإفرازات الجذرية المحفزة للتواصل (مثل البرولين)، مما يؤدي إلى تنشيط شبكات التواصل الجذري، وبالتالي تحسين المؤشرات الفسيولوجية للنبات (محتوى الكلوروفيل، نسبة الماء النسبي، وعدد الحبوب). نتوقع انخفاض استهلاك المياه بنسبة تصل إلى 30% وزيادة في الإنتاجية الكلية تتجاوز 20% مقارنة بالمعاملة الضابطة.",
    "المتغيرات",
    "المتغير المستقل: تركيز مستخلص الموميان (0 – 50 – 100 – 200 جزء في المليون)",
    "المتغيرات التابعة:",
    "محتوى الماء النسبي (RWC)",
    "مستوى الكلوروفيل (SPAD)",
    "تركيز البرولين في التربة والنبات (HPLC)",
    "عدد الحبوب ووزنها",
    "مظهر الشبكة الجذرية باستخدام تصوير جذري غير مباشر",
    "المنهج التجريبي",
    "تعتمد الدراسة تصميمًا عامليًا (Factorial Design) يجمع بين متغيري: تركيز الموميان ومستوى الجفاف (ري كامل مقابل 40% ري)، ويشمل:",
    "4 تركيزات للموميان × 2 مستويات ري × 3 مكررات = 24 وحدة تجريبية لكل محصول.",
    "النباتات: القمح (Triticum aestivum) والذرة الصفراء (Zea mays)",
    "البيئة: غرف نمو محكمة أو صوبات زراعية",
    "أدوات القياس: SPAD، HPLC، أجهزة قياس رطوبة، RootScope، تحاليل إحصائية ANOVA + Tukey.",
    "أدوات التجربة",
    "جهاز استخلاص مستخلص مائي للموميان (حرارة + ترشيح)",
    "مستشعرات رطوبة Soil Moisture Probes",
    "جهاز قياس الكلوروفيل SPAD-502",
    "جهاز تحليل البرولين HPLC",
    "كاميرا تصوير جذور تحت التربة (Minirhizotron)",
    "نظام ري خاضع للتحكم",
    "برنامج تحليل إحصائي SPSS أو R",
    "مجتمع وعينة الدراسة",
    "المجتمع: محاصيل استراتيجية تنمو في بيئات جافة (القمح والذرة).",
    "العينة: نباتات مختارة عشوائيًا من كل مجموعة تجريبية ضمن تصميم طبقي.",
    "الشروط: التربة موحدة من حيث القوام والمحتوى العضوي، البذور من سلالة موثوقة، التحكم بدرجة الحرارة والرطوبة.",
    "القيمة العلمية والبيئية",
    "هذا البحث يفتح آفاقًا غير مستكشفة في علم التواصل النباتي، من خلال تسخير مادة طبيعية مهملة (الموميان) لخلق شبكات تواصل جذري تكيفية. ومن خلال تحسين كفاءة استخدام المياه والإنتاجية، يسهم مباشرة في أهداف الزراعة الذكية والمستدامة. كما أن الفكرة قابلة للتطوير نحو منتج تطبيقي (مثل محفز نمو ذكي أو رذاذ تنبيهي للنباتات المجاورة) يدعم المزارعين في مواجهة الإجهاد المناخي المتزايد.",
    "توصية نهائية",
    "ينصح بتكرار التجربة في بيئات مختلفة (رطبة، شديدة الجفاف، تربة فقيرة مقابل خصبة) لقياس استقرار الفعالية. كما يمكن توسيع الدراسة لتشمل نباتات بقولية وشجرية.",
    "الأدلة البَعدية لحل المشكلة",
    "التحسن الملموس في مؤشرات النبات: زيادة في نسبة الكلوروفيل، محتوى الماء النسبي، ووزن الحبوب.",
    "تحليل كيميائي للتربة يظهر وجود إشارات جذرية كيميائية عالية التركيز (مثل الأحماض الأمينية) في النباتات المجاورة غير المعرضة مباشرة للجفاف.",
    "تحسن في استجابة النبات للتكرار الثاني للجفاف، مما يدل على نوع من \"الذاكرة الفسيولوجية\" المعززة بفعل الموميان.",
    "انخفاض استهلاك المياه بنسبة لا تقل عن 30% مع ثبات الإنتاجية أو زيادتها.",
    "قياسات تصوير الجذور تُظهر تشابكًا أكبر في النظام الجذري، ما يدل على احتمالية تنشيط التواصل تحت أرضي.",
    "خطة المتابعة",
    "إجراء تجارب موسعة ميدانية تشمل أراضٍ مفتوحة في بيئات زراعية متنوعة (قاحلة، معتدلة، رطبة).",
    "دراسة أثر الموميان على محاصيل مختلفة مثل الطماطم، الفاصوليا، أو الأشجار المثمرة.",
    "تحليل الأثر بعيد المدى لاستخدام الموميان على بنية التربة والميكروبيوم الأرضي.",
    "تطوير نموذج أولي لمنتج تجاري من مستخلص الموميان (مثلاً: رذاذ ذكي لتعزيز التواصل الجذري).",
    "إجراء تعاون مع مراكز أبحاث أو جامعات لإجراء اختبارات على نطاق أوسع.",
    "### **المصادر والمراجع**",
    "1. Wilson, A. K., & Tilman, D. (2020). Mycorrhizal networks and plant communication under drought stress. Plant Physiology, 182(3), 1456-1470.",
    "2. IPCC (2022). Climate Change 2022: Impacts, Adaptation and Vulnerability. Cambridge University Press.",
    "3. Ganie, S. A., et al. (2019). Shilajit: A natural phytocomplex with potential procognitive activity. International Journal of Alzheimer's Disease, 2019.",
    "4. Badri, D. V., & Vivanco, J. M. (2009). Regulation and function of root exudates. Plant, Cell & Environment, 32(6), 666-681.",
    "5. FAO (2021). The State of Food and Agriculture 2021: Making agrifood systems more resilient to shocks. FAO.",
    "6. Schachtman, D. P., & Goodger, J. Q. D. (2008). Chemical root to shoot signaling under drought. Trends in Plant Science, 13(6), 281-287.",
    "7. World Bank. (2023). Water in Agriculture: Challenges and Solutions. World Bank Group.",
    "8. Aljazeera. (2022). Climate change and drought in the Middle East. Aljazeera Report.",
    "9. World Bank Blogs. (2020). Agriculture and water scarcity. World Bank Blogs.",
    "10. Kumar, A. (2021). Proline accumulation in drought-stressed plants. ResearchGate Preprint."
]

def create_theme_shape(slide):
    left = Inches(0)
    top = Inches(0)
    width = Inches(13.33)
    height = Inches(7.5)
    background = slide.shapes.add_shape(
        autoshape_type_id=1, left=left, top=top, width=width, height=height
    )
    background.fill.gradient()  # Set gradient fill
    gradient = background.fill
    gradient.gradient_stops[0].color.rgb = RGBColor(0x12, 0x62, 0xA4)  # deep tech blue
    gradient.gradient_stops[0].position = 0
    gradient.gradient_stops[1].color.rgb = RGBColor(0x1F, 0xB0, 0x8B)  # teal green
    gradient.gradient_stops[1].position = 1
    background.line.color.rgb = RGBColor(0x12, 0x62, 0xA4)
    background.line.width = Pt(0.5)
    return background


def add_title_slide(prs, title, subtitle, meta_lines):
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    create_theme_shape(slide)
    title_box = slide.shapes.add_textbox(Inches(1), Inches(1.4), Inches(8.5), Inches(1.8))
    title_tf = title_box.text_frame
    title_tf.clear()
    run = title_tf.paragraphs[0].add_run()
    run.text = title
    run.font.size = Pt(44)
    run.font.bold = True
    run.font.color.rgb = RGBColor(0xFF, 0xF9, 0xE5)

    subtitle_box = slide.shapes.add_textbox(Inches(1), Inches(3.2), Inches(6), Inches(1))
    subtitle_tf = subtitle_box.text_frame
    subtitle_tf.clear()
    subtitle_tf.paragraphs[0].text = subtitle
    subtitle_tf.paragraphs[0].font.size = Pt(24)
    subtitle_tf.paragraphs[0].font.color.rgb = RGBColor(0xE5, 0xFF, 0xF0)

    meta_box = slide.shapes.add_textbox(Inches(8.5), Inches(4.5), Inches(3.8), Inches(2.2))
    meta_tf = meta_box.text_frame
    meta_tf.word_wrap = True
    for line in meta_lines:
        p = meta_tf.add_paragraph()
        p.text = line
        p.font.size = Pt(14)
        p.font.color.rgb = RGBColor(0xF1, 0xFB, 0xFF)
        p.level = 0

    return slide


def add_section_slide(prs, title, subtitle=None):
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    create_theme_shape(slide)
    title_box = slide.shapes.add_textbox(Inches(1), Inches(1.5), Inches(10), Inches(1.5))
    title_tf = title_box.text_frame
    title_tf.clear()
    title_paragraph = title_tf.paragraphs[0]
    title_paragraph.text = title
    title_paragraph.font.size = Pt(40)
    title_paragraph.font.bold = True
    title_paragraph.font.color.rgb = RGBColor(0xFF, 0xF9, 0xE5)

    if subtitle:
        subtitle_box = slide.shapes.add_textbox(Inches(1), Inches(2.6), Inches(10), Inches(0.8))
        subtitle_tf = subtitle_box.text_frame
        subtitle_tf.clear()
        subtitle_paragraph = subtitle_tf.paragraphs[0]
        subtitle_paragraph.text = subtitle
        subtitle_paragraph.font.size = Pt(18)
        subtitle_paragraph.font.color.rgb = RGBColor(0xDF, 0xFB, 0xFF)
    return slide


def add_content_slide(prs, title, bullet_points, side_note=None, emphasis=None):
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    create_theme_shape(slide)

    title_box = slide.shapes.add_textbox(Inches(0.9), Inches(0.8), Inches(9.5), Inches(1.2))
    title_tf = title_box.text_frame
    title_tf.clear()
    title_paragraph = title_tf.paragraphs[0]
    title_paragraph.text = title
    title_paragraph.font.size = Pt(32)
    title_paragraph.font.bold = True
    title_paragraph.font.color.rgb = RGBColor(0xFF, 0xF9, 0xE5)

    content_box = slide.shapes.add_textbox(Inches(1), Inches(1.8), Inches(8.5), Inches(4.5))
    content_tf = content_box.text_frame
    content_tf.clear()
    content_tf.word_wrap = True
    for idx, bullet in enumerate(bullet_points):
        p = content_tf.add_paragraph() if idx > 0 else content_tf.paragraphs[0]
        p.text = bullet
        p.font.size = Pt(20)
        p.font.color.rgb = RGBColor(0xF1, 0xFB, 0xFF)
        p.level = 0

    if emphasis:
        highlight_box = slide.shapes.add_textbox(Inches(9.8), Inches(1.8), Inches(3), Inches(1.8))
        highlight_tf = highlight_box.text_frame
        highlight_tf.clear()
        highlight_tf.paragraphs[0].text = emphasis
        highlight_tf.paragraphs[0].font.size = Pt(16)
        highlight_tf.paragraphs[0].font.bold = True
        highlight_tf.paragraphs[0].font.color.rgb = RGBColor(0x1F, 0xB0, 0x8B)
        highlight_tf.paragraphs[0].alignment = PP_ALIGN.CENTER
        highlight_fill = highlight_box.fill
        highlight_fill.solid()
        highlight_fill.fore_color.rgb = RGBColor(0x11, 0x3C, 0x5C)
        highlight_box.line.color.rgb = RGBColor(0x1F, 0xB0, 0x8B)
        highlight_box.line.width = Pt(2)

    if side_note:
        note_box = slide.shapes.add_textbox(Inches(9.8), Inches(3.9), Inches(3), Inches(2.3))
        note_tf = note_box.text_frame
        note_tf.clear()
        note_tf.paragraphs[0].text = side_note
        note_tf.paragraphs[0].font.size = Pt(16)
        note_tf.paragraphs[0].font.color.rgb = RGBColor(0xE5, 0xFF, 0xF0)
        note_tf.word_wrap = True
        note_box.fill.solid()
        note_box.fill.fore_color.rgb = RGBColor(0x12, 0x62, 0xA4)
        note_box.line.color.rgb = RGBColor(0xFF, 0xF9, 0xE5)
        note_box.line.width = Pt(1.5)

    return slide


def add_quote_slide(prs, quote, author):
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    create_theme_shape(slide)

    quote_box = slide.shapes.add_textbox(Inches(1), Inches(2.5), Inches(10.5), Inches(2.5))
    quote_tf = quote_box.text_frame
    quote_tf.clear()
    p = quote_tf.paragraphs[0]
    p.text = quote
    p.font.size = Pt(34)
    p.font.color.rgb = RGBColor(0xFF, 0xF9, 0xE5)
    p.font.bold = True
    p.alignment = PP_ALIGN.CENTER

    author_box = slide.shapes.add_textbox(Inches(1), Inches(4.4), Inches(10.5), Inches(1))
    author_tf = author_box.text_frame
    author_tf.clear