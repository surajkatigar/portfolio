import os
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak, Image as RLImage, KeepTogether
)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.pdfgen import canvas
from PIL import Image as PILImage
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

PDF_OUTPUT = r'c:\Users\suraj katigar\Desktop\Web_Technology_Assignment_Suraj_Katigar.pdf'
DOCX_OUTPUT = r'c:\Users\suraj katigar\Desktop\Web_Technology_Assignment_Suraj_Katigar.docx'

HOME_IMG = r'c:\Users\suraj katigar\Desktop\projects\assets\screenshots\home.png'
RESUME_IMG = r'c:\Users\suraj katigar\Desktop\projects\assets\screenshots\resume.png'
BIODATA_IMG = r'c:\Users\suraj katigar\Desktop\projects\assets\screenshots\biodata.png'

# Numbered Canvas for exact headers, double borders, and roman/arabic footers
class CustomAssignmentCanvas(canvas.Canvas):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        self.pages = []

    def showPage(self):
        self.pages.append(dict(self.__dict__))
        self._startPage()

    def save(self):
        num_pages = len(self.pages)
        for page_idx, page in enumerate(self.pages):
            self.__dict__.update(page)
            self.draw_decorations(page_idx + 1, num_pages)
            super().showPage()
        super().save()

    def draw_decorations(self, page_num, total_pages):
        self.saveState()
        
        # Header text
        self.setFont("Helvetica-Bold", 10)
        self.drawString(38, 810, "Web Technology Assignment")
        self.drawRightString(557, 810, "JCET, Hubballi")
        
        # Double border box
        self.setLineWidth(1.2)
        self.rect(34, 34, 527, 764, stroke=1, fill=0)
        self.setLineWidth(0.6)
        self.rect(37, 37, 521, 758, stroke=1, fill=0)
        
        # Footer text
        self.setFont("Helvetica", 9)
        if page_num == 1:
            footer_text = "I"
        elif page_num == 2:
            footer_text = "II"
        elif page_num == 3:
            footer_text = "III"
        elif page_num == 4:
            footer_text = "IV"
        else:
            footer_text = f"{page_num - 4} | P a g e"
            
        self.drawRightString(557, 20, footer_text)
        self.restoreState()

def build_pdf():
    doc = SimpleDocTemplate(
        PDF_OUTPUT,
        pagesize=A4,
        leftMargin=48,
        rightMargin=48,
        topMargin=52,
        bottomMargin=48
    )

    styles = getSampleStyleSheet()
    
    # Custom styles
    title_style = ParagraphStyle(
        'DocTitle',
        parent=styles['Normal'],
        fontName='Helvetica-Bold',
        fontSize=12,
        leading=16,
        spaceAfter=14
    )
    
    body_style = ParagraphStyle(
        'DocBody',
        parent=styles['Normal'],
        fontName='Helvetica',
        fontSize=10,
        leading=15,
        alignment=4, # Justified
        spaceAfter=12
    )

    bullet_style = ParagraphStyle(
        'DocBullet',
        parent=styles['Normal'],
        fontName='Helvetica',
        fontSize=9.5,
        leading=14,
        leftIndent=15,
        spaceAfter=6
    )

    caption_style = ParagraphStyle(
        'DocCaption',
        parent=styles['Normal'],
        fontName='Helvetica-Bold',
        fontSize=10,
        leading=14,
        alignment=1, # Centered
        spaceBefore=6,
        spaceAfter=10
    )

    story = []

    # ================= PAGE 1: DECLARATION =================
    story.append(Paragraph("DECLARATION:", title_style))
    story.append(Paragraph('I hereby declare that the project entitled <b>"Design and Development of a Personal Website with Resume and Bio-data"</b> has been developed by me as part of my academic learning and practical experience in the field of web development.', body_style))
    story.append(Paragraph('I further declare that this project has been designed and implemented using HTML5, CSS3 and JavaScript to create a multi-page personal website consisting of Home, Resume and Bio-data sections. The project demonstrates the practical application of front-end web development concepts, including webpage structuring, styling, responsive design, navigation, interactive elements and basic website functionality.', body_style))
    story.append(Paragraph('I also declare that Visual Studio Code has been used as the development environment, Live Server has been utilized for local testing, and GitHub has been used for source code management. The completed website has been deployed using Vercel and GitHub to make it accessible online through a public URL.', body_style))
    story.append(Paragraph('The information and content presented in this project report are true to the best of my knowledge and understanding. I confirm that the project has been completed as part of my academic activities and that the work presented in this report reflects my learning, implementation and efforts during the project development process.', body_style))
    story.append(Paragraph('I understand that the project and its documentation are being submitted for academic evaluation, and I take responsibility for the accuracy and authenticity of the information provided.', body_style))
    
    story.append(Spacer(1, 40))
    sig_data = [
        ["", "<b>Name:</b> Suraj S Katigar"],
        ["", "<b>USN:</b> 2JH25CS422"],
        ["", "<b>Date:</b> 29/11/2026"],
        ["", "<b>Signature:</b> ___________________"]
    ]
    sig_table = Table(sig_data, colWidths=[240, 250])
    sig_table.setStyle(TableStyle([
        ('FONTNAME', (0,0), (-1,-1), 'Helvetica'),
        ('FONTSIZE', (0,0), (-1,-1), 10),
        ('BOTTOMPADDING', (0,0), (-1,-1), 6),
    ]))
    story.append(sig_table)
    story.append(PageBreak())

    # ================= PAGE 2: ACKNOWLEDGEMENT =================
    story.append(Paragraph("ACKNOWLEDGEMENT:", title_style))
    story.append(Paragraph('I would like to express my sincere gratitude to my college and the Department of Computer Science and Engineering for providing me with the opportunity and necessary facilities to undertake and complete this project entitled <b>"Design and Development of a Personal Website with Resume and Bio-data"</b> as part of my academic learning.', body_style))
    story.append(Paragraph('I am deeply thankful to the management and teaching faculty of the institution for creating a supportive learning environment and encouraging students to gain practical knowledge through technical projects. Their guidance and academic support have helped me understand the concepts involved in web development and apply them during the implementation of this project.', body_style))
    story.append(Paragraph('I would like to extend my heartfelt thanks to my project guide <b>Prof. Shilpa B Hosagoudra</b> and faculty members for their valuable suggestions, continuous encouragement and guidance throughout the development process. Their feedback and recommendations helped me improve the design, functionality and overall presentation of the website.', body_style))
    story.append(Paragraph('I am also grateful to the Department of Computer Science and Engineering for providing access to the necessary resources and learning opportunities required to explore technologies such as HTML5, CSS3 and JavaScript. This project has helped me strengthen my understanding of front-end development, responsive webpage design, website testing and deployment using Vercel and GitHub.', body_style))
    story.append(Paragraph('I would also like to thank my friends and classmates for their helpful suggestions, discussions and assistance during the planning and development stages of the project. Their encouragement and feedback contributed to improving the overall quality of the work.', body_style))
    story.append(Paragraph('Finally, I express my sincere gratitude to my parents and everyone who directly or indirectly supported and motivated me throughout the completion of this project. Their encouragement and support played an important role in successfully completing this academic work.', body_style))
    story.append(PageBreak())

    # ================= PAGE 3: ABSTRACT =================
    story.append(Paragraph("ABSTRACT:", title_style))
    story.append(Paragraph('The Personal Website entitled <b>"Design and Development of a Personal Website with Resume and Bio-data"</b> is a multi-page web application developed using HTML5, CSS3 and JavaScript to present an individual\'s personal, educational and professional information in a well-organized, attractive and easily accessible manner. The primary objective of this project is to create a professional online platform that provides visitors, recruiters and other interested individuals with information about the person\'s background, technical knowledge, educational qualifications, projects, achievements and career interests.', body_style))
    story.append(Paragraph('The website consists of three main webpages: Home, Resume and Bio-data. The Home page serves as the main landing page and provides a brief personal introduction along with a profile photograph, academic quick facts and navigation links to other sections. The Resume page presents educational qualifications, technical skills, programming languages and web technologies, projects, achievements, hobbies and other professional details in a structured format. The Bio-data page provides personal information, contact details, languages known, hobbies, declaration and signature details in an organized manner.', body_style))
    story.append(Paragraph('The website follows a modern Navy–Blue–Teal colour theme with both Light and Dark mode support, which provides a clean, attractive and consistent visual appearance across all webpages. HTML5 is used to develop the basic structure and content, while CSS3 is responsible for page layouts, styling, responsive design, colour combinations, hover effects and theme variables. JavaScript is implemented to provide interactive theme toggling functionality, persist user preferences and enhance the overall user experience.', body_style))
    story.append(Paragraph('Visual Studio Code is used as the development environment, and Live Server is used for local testing and verification. GitHub is utilized for source code management and version control, while Vercel is used to deploy and host the website online, making it accessible through a public URL.', body_style))
    story.append(Paragraph('This project provides practical exposure to front-end web development and helps in understanding webpage structuring, responsive user interface design, interactive functionality, website testing, source code management and web hosting. Overall, the Personal Website serves as a digital representation of an individual\'s profile and provides a simple and effective way to showcase personal and professional information.', body_style))
    story.append(PageBreak())

    # ================= PAGE 4: TABLE OF CONTENTS =================
    story.append(Paragraph("<b><u>TABLE OF CONTENTS</u></b>", ParagraphStyle('CenteredTitle', parent=title_style, alignment=1)))
    story.append(Spacer(1, 10))

    toc_data = [
        ["<b>Sl.No.</b>", "<b>Topic</b>", "<b>Page No.</b>"],
        ["1", "Introduction ....................................................................................................", "1"],
        ["2", "Objectives .......................................................................................................", "1"],
        ["3", "Technologies Used .........................................................................................", "1"],
        ["4", "Website structure and Modules ...................................................................", "2"],
        ["4.1", "  Home Page ................................................................................................", "2"],
        ["4.2", "  Resume Page .............................................................................................", "2"],
        ["4.3", "  Bio-data Page ............................................................................................", "2"],
        ["5", "Design and Implementation ..........................................................................", "3"],
        ["6", "Website Deployment ....................................................................................", "3"],
        ["7", "Output .............................................................................................................", "4"],
        ["8", "Website Screenshots .....................................................................................", "4"],
        ["9", "Advantages ....................................................................................................", "6"],
        ["", "Conclusion ......................................................................................................", "6"],
        ["", "Future Enhancements ..................................................................................", "6"]
    ]

    toc_table = Table(toc_data, colWidths=[45, 395, 55])
    toc_table.setStyle(TableStyle([
        ('FONTNAME', (0,0), (-1,-1), 'Helvetica'),
        ('FONTSIZE', (0,0), (-1,-1), 10),
        ('BOTTOMPADDING', (0,0), (-1,-1), 8),
        ('TOPPADDING', (0,0), (-1,-1), 5),
        ('ALIGN', (0,0), (0,-1), 'LEFT'),
        ('ALIGN', (2,0), (2,-1), 'CENTER'),
    ]))
    story.append(toc_table)
    story.append(PageBreak())

    # ================= PAGE 5 (1 | Page): INTRO, OBJECTIVES, TECH USED =================
    story.append(Paragraph("<b>1. INTRODUCTION:</b>", title_style))
    story.append(Paragraph("A Personal Website is a web-based platform developed to present an individual's personal information, educational qualifications, technical skills, projects and achievements in a structured manner.", body_style))
    story.append(Paragraph("The main purpose of this project is to create a simple, attractive and user-friendly website that acts as an online profile. It allows visitors, recruiters and other interested people to access the individual's information through different sections of the website.", body_style))
    story.append(Paragraph("The website is developed using HTML5, CSS3 and JavaScript. It consists of separate pages for Home, Resume and Bio-data, with a consistent Navy–Blue–Teal colour theme supporting both Light and Dark modes. The website is hosted using Vercel and GitHub, making it accessible through a public URL.", body_style))
    
    story.append(Spacer(1, 4))
    story.append(Paragraph("<b>2. OBJECTIVES:</b>", title_style))
    story.append(Paragraph("• To develop a personal website using HTML5, CSS3 and JavaScript.", bullet_style))
    story.append(Paragraph("• To present personal and educational information systematically.", bullet_style))
    story.append(Paragraph("• To display technical skills, projects and achievements.", bullet_style))
    story.append(Paragraph("• To create separate webpages for Resume and Bio-data.", bullet_style))
    story.append(Paragraph("• To implement easy navigation and theme switching across different webpages.", bullet_style))
    story.append(Paragraph("• To deploy the website online using Vercel and GitHub.", bullet_style))

    story.append(Spacer(1, 4))
    story.append(Paragraph("<b>3. TECHNOLOGIES USED:</b>", title_style))
    tech_data = [
        ["Technology", "Purpose"],
        ["HTML5", "Creating the structure and content of webpages"],
        ["CSS3", "Designing layouts, colours, fonts and themes"],
        ["JavaScript", "Adding interactive light/dark theme toggle"],
        ["Visual Studio Code", "Writing and editing source code"],
        ["Live Server", "Running and testing the website locally"],
        ["GitHub", "Storing and managing project source files"],
        ["Vercel", "Hosting and deploying the website with instant updates"]
    ]
    tech_table = Table(tech_data, colWidths=[150, 345])
    tech_table.setStyle(TableStyle([
        ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
        ('FONTNAME', (0,1), (-1,-1), 'Helvetica'),
        ('FONTSIZE', (0,0), (-1,-1), 9.5),
        ('GRID', (0,0), (-1,-1), 1, colors.HexColor('#333333')),
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#f0f4f8')),
        ('TOPPADDING', (0,0), (-1,-1), 5),
        ('BOTTOMPADDING', (0,0), (-1,-1), 5),
        ('LEFTPADDING', (0,0), (-1,-1), 8),
    ]))
    story.append(tech_table)
    story.append(PageBreak())

    # ================= PAGE 6 (2 | Page): MODULES =================
    story.append(Paragraph("<b>4. WEBSITE STRUCTURE AND MODULES:</b>", title_style))
    story.append(Paragraph("<b>4.1 HOME PAGE:</b>", ParagraphStyle('SubH', parent=title_style, fontSize=11, spaceAfter=6)))
    story.append(Paragraph("The Home page acts as the main landing page of the website. It provides a brief introduction and allows visitors to navigate to other sections.", body_style))
    story.append(Paragraph("➤ Personal profile photograph.", bullet_style))
    story.append(Paragraph("➤ Name and professional introduction (Suraj S Katigar).", bullet_style))
    story.append(Paragraph("➤ Short personal description and academic quick facts (5th Sem, 80.2%, 2027 graduation).", bullet_style))
    story.append(Paragraph("➤ Navigation links to Resume and Bio-data.", bullet_style))
    story.append(Paragraph("➤ Light and Dark mode theme toggle button.", bullet_style))
    story.append(Paragraph("➤ Interactive buttons and visual elements.", bullet_style))

    story.append(Spacer(1, 6))
    story.append(Paragraph("<b>4.2 RESUME PAGE:</b>", ParagraphStyle('SubH2', parent=title_style, fontSize=11, spaceAfter=6)))
    story.append(Paragraph("The Resume page presents the individual's educational and professional profile in a structured format.", body_style))
    story.append(Paragraph("➤ Personal Information (Name, USN: 2JH25CS422, Email, Phone, Location).", bullet_style))
    story.append(Paragraph("➤ Career Objective.", bullet_style))
    story.append(Paragraph("➤ Educational Qualifications (B.E., Diploma, SSLC).", bullet_style))
    story.append(Paragraph("➤ Technical Skills (Full Stack Development, Software Engineering, Database Management).", bullet_style))
    story.append(Paragraph("➤ Programming Languages & Web Technologies (C, Python, HTML, CSS, JavaScript, SQL/MySQL).", bullet_style))
    story.append(Paragraph("➤ Projects (Budget Allocation System, SwapSkill, Personal Portfolio Website).", bullet_style))
    story.append(Paragraph("➤ Achievements (85% in Diploma CSE, 80.2% in B.E., coding competitions).", bullet_style))
    story.append(Paragraph("➤ Hobbies (Sports, Dancing, Singing, Traveling, Trekking, Gaming).", bullet_style))

    story.append(Spacer(1, 6))
    story.append(Paragraph("<b>4.3 BIO-DATA PAGE:</b>", ParagraphStyle('SubH3', parent=title_style, fontSize=11, spaceAfter=6)))
    story.append(Paragraph("The Bio-data page displays personal and academic information in an organized format.", body_style))
    story.append(Paragraph("➤ Personal Information (Name: Suraj S Katigar, USN: 2JH25CS422, Date of Birth: 29/10/2005).", bullet_style))
    story.append(Paragraph("➤ Contact Details (Email: katigarsuraj29@gmail.com, Phone: 9108076058).", bullet_style))
    story.append(Paragraph("➤ Languages Known (English, Kannada, Hindi).", bullet_style))
    story.append(Paragraph("➤ Hobbies (Sports, Dancing, Singing, Traveling, Trekking, Gaming).", bullet_style))
    story.append(Paragraph("➤ Declaration.", bullet_style))
    story.append(Paragraph("➤ Place and Signature section (Hubli, Suraj S Katigar).", bullet_style))
    story.append(PageBreak())

    # ================= PAGE 7 (3 | Page): DESIGN & DEPLOYMENT =================
    story.append(Paragraph("<b>5. DESIGN AND IMPLEMENTATION:</b>", title_style))
    story.append(Paragraph("The website is designed using a modern Navy–Blue–Teal colour combination with Light and Dark theme support to provide a clean and professional appearance.", body_style))
    story.append(Paragraph("The three main colours are used as follows:", body_style))
    story.append(Paragraph("◆ <b>Deep Navy:</b> Provides strong visual contrast for headings, primary buttons, table headers and footer.", bullet_style))
    story.append(Paragraph("◆ <b>Royal Blue:</b> Highlights hyperlinks, active navigation states and professional role subtitles.", bullet_style))
    story.append(Paragraph("◆ <b>Teal & Slate Surface:</b> Adds accent emphasis to badges and borders while ensuring crisp readability for text content.", bullet_style))
    
    story.append(Spacer(1, 4))
    story.append(Paragraph("HTML5 is used to create the structure of the webpages. CSS3 is used for styling, responsive layouts, hover effects, CSS custom properties and consistent page design across Light and Dark modes.", body_style))
    story.append(Paragraph("JavaScript is used to implement interactive Light/Dark theme toggling and persist the user's selected theme across pages using localStorage.", body_style))
    story.append(Paragraph("Separate HTML files are maintained for each webpage, while common CSS and JavaScript files are used to maintain consistency and simplify website maintenance.", body_style))

    story.append(Spacer(1, 6))
    story.append(Paragraph("<b>6. WEBSITE DEPLOYMENT:</b>", title_style))
    story.append(Paragraph("The website is deployed using Vercel, a state-of-the-art static website hosting and cloud deployment platform.", body_style))
    story.append(Paragraph("➤ The deployment process involves:", bullet_style))
    story.append(Paragraph("   ○ Creating a clean project repository on GitHub.", bullet_style))
    story.append(Paragraph("   ○ Uploading all HTML, CSS, JavaScript and image files.", bullet_style))
    story.append(Paragraph("   ○ Connecting the project repository to Vercel.", bullet_style))
    story.append(Paragraph("   ○ Choosing the main branch and root directory as the publishing source.", bullet_style))
    story.append(Paragraph("   ○ Automated continuous deployment triggered on every push.", bullet_style))
    story.append(Paragraph("   ○ Accessing the website through the generated public URL.", bullet_style))

    story.append(Spacer(1, 8))
    links_data = [
        ["<b>GitHub Repository:</b>"],
        ["<u>https://github.com/surajkatigar/portfolio</u>"],
        ["<b>Published Website Link:</b>"],
        ["<u>https://projects-orcin-zeta.vercel.app/</u>"]
    ]
    links_table = Table(links_data, colWidths=[495])
    links_table.setStyle(TableStyle([
        ('FONTNAME', (0,0), (-1,-1), 'Helvetica'),
        ('FONTSIZE', (0,0), (-1,-1), 10),
        ('TEXTCOLOR', (0,1), (0,1), colors.HexColor('#0044cc')),
        ('TEXTCOLOR', (0,3), (0,3), colors.HexColor('#0044cc')),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
    ]))
    story.append(links_table)
    story.append(PageBreak())

    # ================= PAGE 8 (4 | Page): OUTPUT & FIGURE 8.1 =================
    story.append(Paragraph("<b>7. OUTPUT:</b>", title_style))
    story.append(Paragraph("The final application successfully provides:", body_style))
    story.append(Paragraph("✔ A Home page with personal introduction, quick facts and profile photograph.", bullet_style))
    story.append(Paragraph("✔ A Resume page containing educational and professional details.", bullet_style))
    story.append(Paragraph("✔ A Bio-data page displaying personal information and declaration.", bullet_style))
    story.append(Paragraph("✔ Easy navigation between all three webpages.", bullet_style))
    story.append(Paragraph("✔ Consistent Navy–Blue–Teal styling with Light and Dark mode support.", bullet_style))
    story.append(Paragraph("✔ Public accessibility through Vercel and GitHub.", bullet_style))
    story.append(Paragraph("✔ Responsive layout that adapts to different screen sizes and devices.", bullet_style))
    story.append(Paragraph("✔ User-friendly interface with clean design and organized content.", bullet_style))
    story.append(Paragraph("✔ Interactive Light/Dark theme toggle and navigation elements using JavaScript.", bullet_style))
    story.append(Paragraph("✔ Successfully tested webpages using Live Server before deployment.", bullet_style))

    story.append(Spacer(1, 6))
    story.append(Paragraph("<b>8. WEBSITE SCREENSHOTS:</b>", title_style))
    story.append(Paragraph("The following screenshots illustrate the final output of the developed Personal Website. They provide a visual representation of the Home, Resume and Bio-data pages, highlighting the website's layout, design, navigation and implemented functionalities.", body_style))

    story.append(Spacer(1, 6))
    # Home image
    home_w = 480
    home_h = 480 * (447 / 1024)
    story.append(RLImage(HOME_IMG, width=home_w, height=home_h))
    story.append(Paragraph("Figure 8.1: Home Page Output", caption_style))
    story.append(PageBreak())

    # ================= PAGE 9 (5 | Page): FIGURE 8.2 & 8.3 =================
    # Resume and Biodata images side by side or stacked cleanly
    # Both images: Resume (510x957), Biodata (1021x967)
    # Stacking them: height ~ 320 each fits 700 pt
    res_h = 320
    res_w = res_h * (510 / 957)
    
    bio_h = 320
    bio_w = bio_h * (1021 / 967)

    # Let's place them vertically or in a nice table
    img_table_data = [
        [RLImage(RESUME_IMG, width=220, height=220 * (957 / 510)), RLImage(BIODATA_IMG, width=245, height=245 * (967 / 1021))],
        [Paragraph("Figure 8.2: Resume Page Output", caption_style), Paragraph("Figure 8.3: Bio-data Page Output", caption_style)]
    ]
    img_table = Table(img_table_data, colWidths=[245, 250])
    img_table.setStyle(TableStyle([
        ('ALIGN', (0,0), (-1,-1), 'CENTER'),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('TOPPADDING', (0,0), (-1,-1), 10),
        ('BOTTOMPADDING', (0,0), (-1,-1), 10),
    ]))
    story.append(Spacer(1, 10))
    story.append(img_table)
    story.append(PageBreak())

    # ================= PAGE 10 (6 | Page): ADVANTAGES, CONCLUSION, ENHANCEMENTS =================
    story.append(Paragraph("<b>9. ADVANTAGES:</b>", title_style))
    story.append(Paragraph("◆ Creates a professional online identity.", bullet_style))
    story.append(Paragraph("◆ Makes personal and academic information easily accessible.", bullet_style))
    story.append(Paragraph("◆ Organizes information into separate webpages.", bullet_style))
    story.append(Paragraph("◆ Can be accessed through a web browser from different devices.", bullet_style))
    story.append(Paragraph("◆ Provides a user-friendly interface with simple navigation.", bullet_style))
    story.append(Paragraph("◆ Offers public access through Vercel without requiring a separate hosting server.", bullet_style))

    story.append(Spacer(1, 10))
    story.append(Paragraph("<b>CONCLUSION:</b>", title_style))
    story.append(Paragraph("The Personal Website was successfully designed and developed using HTML5, CSS3 and JavaScript. It provides an organized presentation of personal, educational and professional information through three separate webpages: Home, Resume and Bio-data.", body_style))
    story.append(Paragraph("The project provided practical experience in front-end development, responsive design, website testing, source code management using GitHub and deployment through Vercel.", body_style))
    story.append(Paragraph("Overall, the project strengthened web development skills and established a foundation for incorporating additional features and technologies in the future.", body_style))

    story.append(Spacer(1, 10))
    story.append(Paragraph("<b>FUTURE ENHANCEMENTS:</b>", title_style))
    story.append(Paragraph("The website can be further enhanced by incorporating additional features and technologies, such as:", body_style))
    story.append(Paragraph("■ <b>User Interaction:</b> Add a contact form and direct social media links.", bullet_style))
    story.append(Paragraph("■ <b>Content Enhancement:</b> Include more projects, achievements and certifications.", bullet_style))
    story.append(Paragraph("■ <b>Design Improvements:</b> Introduce better animations, themes and responsive layouts.", bullet_style))
    story.append(Paragraph("■ <b>Backend Integration:</b> Connect a database and implement dynamic content management.", bullet_style))
    story.append(Paragraph("■ <b>Performance and Security:</b> Improve loading speed, visitor analytics and data security.", bullet_style))
    story.append(Spacer(1, 6))
    story.append(Paragraph("These improvements can make the website more interactive, efficient and suitable as a professional online portfolio.", body_style))

    doc.build(story, canvasmaker=CustomAssignmentCanvas)
    print("PDF build successful:", PDF_OUTPUT)

def build_docx():
    doc = Document()
    
    # Set standard A4 margins
    sections = doc.sections
    for section in sections:
        section.top_margin = Inches(0.75)
        section.bottom_margin = Inches(0.75)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)

    def add_custom_heading(text):
        p = doc.add_paragraph()
        run = p.add_run(text)
        run.bold = True
        run.font.size = Pt(12)
        run.font.name = 'Calibri'
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(6)
        return p

    def add_p(text, bold_prefix=None):
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.line_spacing = 1.15
        if bold_prefix:
            r1 = p.add_run(bold_prefix)
            r1.bold = True
            r1.font.name = 'Calibri'
            r1.font.size = Pt(11)
        r2 = p.add_run(text)
        r2.font.name = 'Calibri'
        r2.font.size = Pt(11)
        return p

    # --- Page 1: Declaration ---
    add_custom_heading("DECLARATION:")
    add_p('I hereby declare that the project entitled "Design and Development of a Personal Website with Resume and Bio-data" has been developed by me as part of my academic learning and practical experience in the field of web development.')
    add_p('I further declare that this project has been designed and implemented using HTML5, CSS3 and JavaScript to create a multi-page personal website consisting of Home, Resume and Bio-data sections. The project demonstrates the practical application of front-end web development concepts, including webpage structuring, styling, responsive design, navigation, interactive elements and basic website functionality.')
    add_p('I also declare that Visual Studio Code has been used as the development environment, Live Server has been utilized for local testing, and GitHub has been used for source code management. The completed website has been deployed using Vercel and GitHub to make it accessible online through a public URL.')
    add_p('The information and content presented in this project report are true to the best of my knowledge and understanding. I confirm that the project has been completed as part of my academic activities and that the work presented in this report reflects my learning, implementation and efforts during the project development process.')
    add_p('I understand that the project and its documentation are being submitted for academic evaluation, and I take responsibility for the accuracy and authenticity of the information provided.')
    
    doc.add_paragraph()
    sig_p = doc.add_paragraph()
    sig_p.paragraph_format.left_indent = Inches(3.5)
    sig_p.paragraph_format.space_after = Pt(4)
    sig_p.add_run("Name: Suraj S Katigar\nUSN: 2JH25CS422\nDate: 29/11/2026\nSignature: ___________________")
    doc.add_page_break()

    # --- Page 2: Acknowledgement ---
    add_custom_heading("ACKNOWLEDGEMENT:")
    add_p('I would like to express my sincere gratitude to my college and the Department of Computer Science and Engineering for providing me with the opportunity and necessary facilities to undertake and complete this project entitled "Design and Development of a Personal Website with Resume and Bio-data" as part of my academic learning.')
    add_p('I am deeply thankful to the management and teaching faculty of the institution for creating a supportive learning environment and encouraging students to gain practical knowledge through technical projects. Their guidance and academic support have helped me understand the concepts involved in web development and apply them during the implementation of this project.')
    add_p('I would like to extend my heartfelt thanks to my project guide Prof. Shilpa B Hosagoudra and faculty members for their valuable suggestions, continuous encouragement and guidance throughout the development process. Their feedback and recommendations helped me improve the design, functionality and overall presentation of the website.')
    add_p('I am also grateful to the Department of Computer Science and Engineering for providing access to the necessary resources and learning opportunities required to explore technologies such as HTML5, CSS3 and JavaScript. This project has helped me strengthen my understanding of front-end development, responsive webpage design, website testing and deployment using Vercel and GitHub.')
    add_p('I would also like to thank my friends and classmates for their helpful suggestions, discussions and assistance during the planning and development stages of the project. Their encouragement and feedback contributed to improving the overall quality of the work.')
    add_p('Finally, I express my sincere gratitude to my parents and everyone who directly or indirectly supported and motivated me throughout the completion of this project. Their encouragement and support played an important role in successfully completing this academic work.')
    doc.add_page_break()

    # --- Page 3: Abstract ---
    add_custom_heading("ABSTRACT:")
    add_p('The Personal Website entitled "Design and Development of a Personal Website with Resume and Bio-data" is a multi-page web application developed using HTML5, CSS3 and JavaScript to present an individual\'s personal, educational and professional information in a well-organized, attractive and easily accessible manner. The primary objective of this project is to create a professional online platform that provides visitors, recruiters and other interested individuals with information about the person\'s background, technical knowledge, educational qualifications, projects, achievements and career interests.')
    add_p('The website consists of three main webpages: Home, Resume and Bio-data. The Home page serves as the main landing page and provides a brief personal introduction along with a profile photograph, academic quick facts and navigation links to other sections. The Resume page presents educational qualifications, technical skills, programming languages and web technologies, projects, achievements, hobbies and other professional details in a structured format. The Bio-data page provides personal information, contact details, languages known, hobbies, declaration and signature details in an organized manner.')
    add_p('The website follows a modern Navy–Blue–Teal colour theme with both Light and Dark mode support, which provides a clean, attractive and consistent visual appearance across all webpages. HTML5 is used to develop the basic structure and content, while CSS3 is responsible for page layouts, styling, responsive design, colour combinations, hover effects and theme variables. JavaScript is implemented to provide interactive theme toggling functionality, persist user preferences and enhance the overall user experience.')
    add_p('Visual Studio Code is used as the development environment, and Live Server is used for local testing and verification. GitHub is utilized for source code management and version control, while Vercel is used to deploy and host the website online, making it accessible through a public URL.')
    add_p('This project provides practical exposure to front-end web development and helps in understanding webpage structuring, responsive user interface design, interactive functionality, website testing, source code management and web hosting. Overall, the Personal Website serves as a digital representation of an individual\'s profile and provides a simple and effective way to showcase personal and professional information.')
    doc.add_page_break()

    # --- Page 4: Table of Contents ---
    p_toc = doc.add_paragraph()
    r = p_toc.add_run("TABLE OF CONTENTS")
    r.bold = True
    r.underline = True
    p_toc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_toc.paragraph_format.space_after = Pt(14)

    toc_items = [
        ("1", "Introduction", "1"),
        ("2", "Objectives", "1"),
        ("3", "Technologies Used", "1"),
        ("4", "Website structure and Modules", "2"),
        ("4.1", "Home Page", "2"),
        ("4.2", "Resume Page", "2"),
        ("4.3", "Bio-data Page", "2"),
        ("5", "Design and Implementation", "3"),
        ("6", "Website Deployment", "3"),
        ("7", "Output", "4"),
        ("8", "Website Screenshots", "4"),
        ("9", "Advantages", "6"),
        ("", "Conclusion", "6"),
        ("", "Future Enhancements", "6"),
    ]
    t = doc.add_table(rows=1, cols=3)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = t.rows[0].cells
    hdr[0].paragraphs[0].add_run("Sl.No.").bold = True
    hdr[1].paragraphs[0].add_run("Topic").bold = True
    hdr[2].paragraphs[0].add_run("Page No.").bold = True
    for sl, topic, pg in toc_items:
        row = t.add_row().cells
        row[0].paragraphs[0].add_run(sl)
        row[1].paragraphs[0].add_run(topic)
        row[2].paragraphs[0].add_run(pg)
    doc.add_page_break()

    # --- Page 5: 1, 2, 3 ---
    add_custom_heading("1. INTRODUCTION:")
    add_p("A Personal Website is a web-based platform developed to present an individual's personal information, educational qualifications, technical skills, projects and achievements in a structured manner.")
    add_p("The main purpose of this project is to create a simple, attractive and user-friendly website that acts as an online profile. It allows visitors, recruiters and other interested people to access the individual's information through different sections of the website.")
    add_p("The website is developed using HTML5, CSS3 and JavaScript. It consists of separate pages for Home, Resume and Bio-data, with a consistent Navy–Blue–Teal colour theme supporting both Light and Dark modes. The website is hosted using Vercel and GitHub, making it accessible through a public URL.")

    add_custom_heading("2. OBJECTIVES:")
    for obj in [
        "To develop a personal website using HTML5, CSS3 and JavaScript.",
        "To present personal and educational information systematically.",
        "To display technical skills, projects and achievements.",
        "To create separate webpages for Resume and Bio-data.",
        "To implement easy navigation and theme switching across different webpages.",
        "To deploy the website online using Vercel and GitHub."
    ]:
        p = doc.add_paragraph(style='List Bullet')
        p.add_run(obj)
        p.paragraph_format.space_after = Pt(3)

    add_custom_heading("3. TECHNOLOGIES USED:")
    t_tech = doc.add_table(rows=1, cols=2)
    t_tech.style = 'Table Grid'
    t_tech.alignment = WD_TABLE_ALIGNMENT.CENTER
    h = t_tech.rows[0].cells
    h[0].paragraphs[0].add_run("Technology").bold = True
    h[1].paragraphs[0].add_run("Purpose").bold = True
    for tech, purp in [
        ("HTML5", "Creating the structure and content of webpages"),
        ("CSS3", "Designing layouts, colours, fonts and themes"),
        ("JavaScript", "Adding interactive light/dark theme toggle"),
        ("Visual Studio Code", "Writing and editing source code"),
        ("Live Server", "Running and testing the website locally"),
        ("GitHub", "Storing and managing project source files"),
        ("Vercel", "Hosting and deploying the website with instant updates")
    ]:
        r = t_tech.add_row().cells
        r[0].paragraphs[0].add_run(tech)
        r[1].paragraphs[0].add_run(purp)
    doc.add_page_break()

    # --- Page 6: 4 Modules ---
    add_custom_heading("4. WEBSITE STRUCTURE AND MODULES:")
    add_p("The Home page acts as the main landing page of the website. It provides a brief introduction and allows visitors to navigate to other sections.", bold_prefix="4.1 HOME PAGE: ")
    for item in [
        "Personal profile photograph.",
        "Name and professional introduction (Suraj S Katigar).",
        "Short personal description and academic quick facts (5th Sem, 80.2%, 2027 graduation).",
        "Navigation links to Resume and Bio-data.",
        "Light and Dark mode theme toggle button.",
        "Interactive buttons and visual elements."
    ]:
        p = doc.add_paragraph(style='List Bullet')
        p.add_run(item)
        p.paragraph_format.space_after = Pt(2)

    add_p("The Resume page presents the individual's educational and professional profile in a structured format.", bold_prefix="4.2 RESUME PAGE: ")
    for item in [
        "Personal Information (Name, USN: 2JH25CS422, Email, Phone, Location).",
        "Career Objective.",
        "Educational Qualifications (B.E., Diploma, SSLC).",
        "Technical Skills (Full Stack Development, Software Engineering, Database Management).",
        "Programming Languages & Web Technologies (C, Python, HTML, CSS, JavaScript, SQL/MySQL).",
        "Projects (Budget Allocation System, SwapSkill, Personal Portfolio Website).",
        "Achievements (85% in Diploma CSE, 80.2% in B.E., coding competitions).",
        "Hobbies (Sports, Dancing, Singing, Traveling, Trekking, Gaming)."
    ]:
        p = doc.add_paragraph(style='List Bullet')
        p.add_run(item)
        p.paragraph_format.space_after = Pt(2)

    add_p("The Bio-data page displays personal and academic information in an organized format.", bold_prefix="4.3 BIO-DATA PAGE: ")
    for item in [
        "Personal Information (Name: Suraj S Katigar, USN: 2JH25CS422, Date of Birth: 29/10/2005).",
        "Contact Details (Email: katigarsuraj29@gmail.com, Phone: 9108076058).",
        "Languages Known (English, Kannada, Hindi).",
        "Hobbies (Sports, Dancing, Singing, Traveling, Trekking, Gaming).",
        "Declaration.",
        "Place and Signature section (Hubli, Suraj S Katigar)."
    ]:
        p = doc.add_paragraph(style='List Bullet')
        p.add_run(item)
        p.paragraph_format.space_after = Pt(2)
    doc.add_page_break()

    # --- Page 7: 5 & 6 ---
    add_custom_heading("5. DESIGN AND IMPLEMENTATION:")
    add_p("The website is designed using a modern Navy–Blue–Teal colour combination with Light and Dark theme support to provide a clean and professional appearance.")
    add_p("The three main colours are used as follows:")
    for c, desc in [
        ("Deep Navy: ", "Provides strong visual contrast for headings, primary buttons, table headers and footer."),
        ("Royal Blue: ", "Highlights hyperlinks, active navigation states and professional role subtitles."),
        ("Teal & Slate Surface: ", "Adds accent emphasis to badges and borders while ensuring crisp readability for text content.")
    ]:
        p = doc.add_paragraph(style='List Bullet')
        p.add_run(c).bold = True
        p.add_run(desc)
        p.paragraph_format.space_after = Pt(2)

    add_p("HTML5 is used to create the structure of the webpages. CSS3 is used for styling, responsive layouts, hover effects, CSS custom properties and consistent page design across Light and Dark modes.")
    add_p("JavaScript is used to implement interactive Light/Dark theme toggling and persist the user's selected theme across pages using localStorage.")
    add_p("Separate HTML files are maintained for each webpage, while common CSS and JavaScript files are used to maintain consistency and simplify website maintenance.")

    add_custom_heading("6. WEBSITE DEPLOYMENT:")
    add_p("The website is deployed using Vercel, a state-of-the-art static website hosting and cloud deployment platform.")
    add_p("The deployment process involves:")
    for step in [
        "Creating a clean project repository on GitHub.",
        "Uploading all HTML, CSS, JavaScript and image files.",
        "Connecting the project repository to Vercel.",
        "Choosing the main branch and root directory as the publishing source.",
        "Automated continuous deployment triggered on every push.",
        "Accessing the website through the generated public URL."
    ]:
        p = doc.add_paragraph(style='List Bullet')
        p.add_run(step)
        p.paragraph_format.space_after = Pt(2)

    p_repo = doc.add_paragraph()
    p_repo.add_run("GitHub Repository:\n").bold = True
    p_repo.add_run("https://github.com/surajkatigar/portfolio\n\n")
    p_repo.add_run("Published Website Link:\n").bold = True
    p_repo.add_run("https://projects-orcin-zeta.vercel.app/")
    doc.add_page_break()

    # --- Page 8: 7 Output & Screenshots ---
    add_custom_heading("7. OUTPUT:")
    add_p("The final application successfully provides:")
    for out in [
        "A Home page with personal introduction, quick facts and profile photograph.",
        "A Resume page containing educational and professional details.",
        "A Bio-data page displaying personal information and declaration.",
        "Easy navigation between all three webpages.",
        "Consistent Navy–Blue–Teal styling with Light and Dark mode support.",
        "Public accessibility through Vercel and GitHub.",
        "Responsive layout that adapts to different screen sizes and devices.",
        "User-friendly interface with clean design and organized content.",
        "Interactive Light/Dark theme toggle and navigation elements using JavaScript.",
        "Successfully tested webpages using Live Server before deployment."
    ]:
        p = doc.add_paragraph(style='List Bullet')
        p.add_run("✔ " + out)
        p.paragraph_format.space_after = Pt(2)

    add_custom_heading("8. WEBSITE SCREENSHOTS:")
    add_p("The following screenshots illustrate the final output of the developed Personal Website. They provide a visual representation of the Home, Resume and Bio-data pages, highlighting the website's layout, design, navigation and implemented functionalities.")

    doc.add_picture(HOME_IMG, width=Inches(6.2))
    p_cap1 = doc.add_paragraph("Figure 8.1: Home Page Output")
    p_cap1.runs[0].bold = True
    p_cap1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_page_break()

    # --- Page 9: Resume & Biodata screenshots ---
    t_sc = doc.add_table(rows=1, cols=2)
    t_sc.alignment = WD_TABLE_ALIGNMENT.CENTER
    c1, c2 = t_sc.rows[0].cells
    c1.paragraphs[0].add_run().add_picture(RESUME_IMG, width=Inches(3.0))
    p_c1 = c1.add_paragraph("Figure 8.2: Resume Page Output")
    p_c1.runs[0].bold = True
    p_c1.alignment = WD_ALIGN_PARAGRAPH.CENTER

    c2.paragraphs[0].add_run().add_picture(BIODATA_IMG, width=Inches(3.0))
    p_c2 = c2.add_paragraph("Figure 8.3: Bio-data Page Output")
    p_c2.runs[0].bold = True
    p_c2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_page_break()

    # --- Page 10: Advantages, Conclusion, Future ---
    add_custom_heading("9. ADVANTAGES:")
    for adv in [
        "Creates a professional online identity.",
        "Makes personal and academic information easily accessible.",
        "Organizes information into separate webpages.",
        "Can be accessed through a web browser from different devices.",
        "Provides a user-friendly interface with simple navigation.",
        "Offers public access through Vercel without requiring a separate hosting server."
    ]:
        p = doc.add_paragraph(style='List Bullet')
        p.add_run(adv)
        p.paragraph_format.space_after = Pt(2)

    add_custom_heading("CONCLUSION:")
    add_p("The Personal Website was successfully designed and developed using HTML5, CSS3 and JavaScript. It provides an organized presentation of personal, educational and professional information through three separate webpages: Home, Resume and Bio-data.")
    add_p("The project provided practical experience in front-end development, responsive design, website testing, source code management using GitHub and deployment through Vercel.")
    add_p("Overall, the project strengthened web development skills and established a foundation for incorporating additional features and technologies in the future.")

    add_custom_heading("FUTURE ENHANCEMENTS:")
    add_p("The website can be further enhanced by incorporating additional features and technologies, such as:")
    for f in [
        ("User Interaction: ", "Add a contact form and direct social media links."),
        ("Content Enhancement: ", "Include more projects, achievements and certifications."),
        ("Design Improvements: ", "Introduce better animations, themes and responsive layouts."),
        ("Backend Integration: ", "Connect a database and implement dynamic content management."),
        ("Performance and Security: ", "Improve loading speed, visitor analytics and data security.")
    ]:
        p = doc.add_paragraph(style='List Bullet')
        p.add_run(f[0]).bold = True
        p.add_run(f[1])
        p.paragraph_format.space_after = Pt(2)
    add_p("These improvements can make the website more interactive, efficient and suitable as a professional online portfolio.")

    doc.save(DOCX_OUTPUT)
    print("DOCX build successful:", DOCX_OUTPUT)

if __name__ == '__main__':
    build_pdf()
    build_docx()
