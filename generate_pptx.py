from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN

def create_presentation():
    prs = Presentation()

    # Slide 1: Title Slide
    slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(slide_layout)
    title = slide.shapes.title
    subtitle = slide.placeholders[1]

    title.text = "Engineering Webook.com:\nNavigating the Challenges of a Ticketing Platform"
    subtitle.text = "Presented by Ali Husain Sorathiya\nSenior Software Engineer / Engineering Lead"

    # Slide 2: About Ali Husain Sorathiya
    slide_layout = prs.slide_layouts[1]
    slide = prs.slides.add_slide(slide_layout)
    slide.shapes.title.text = "About Ali Husain Sorathiya"
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "Senior Software Engineer / Engineering Lead"
    p = tf.add_paragraph()
    p.text = "• Specialized in building scalable, high-concurrency systems."
    p = tf.add_paragraph()
    p.text = "• Expert in Node.js, Microservices, and Cloud Architecture (AWS)."
    p = tf.add_paragraph()
    p.text = "• Proven track record in the ticketing and entertainment industry."

    # Slide 3: Webook.com Overview
    slide = prs.slides.add_slide(slide_layout)
    slide.shapes.title.text = "Webook.com Overview"
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "Saudi Arabia's Premier Event & Ticketing Platform"
    p = tf.add_paragraph()
    p.text = "• Official partner for Riyadh Season and other major events."
    p = tf.add_paragraph()
    p.text = "• A central hub for concerts, sports, and lifestyle activities."
    p = tf.add_paragraph()
    p.text = "• Focus on delivering a seamless and 'fun' user experience."

    # Slide 4: Engineering Challenges
    slide = prs.slides.add_slide(slide_layout)
    slide.shapes.title.text = "The Challenge: Scaling for 'Flash Traffic'"
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "Ticketing presents unique engineering hurdles:"
    p = tf.add_paragraph()
    p.text = "• Massive concurrency during event launches (flash sales)."
    p = tf.add_paragraph()
    p.text = "• Real-time inventory synchronization across millions of users."
    p = tf.add_paragraph()
    p.text = "• Preventing overbooking while maintaining system performance."

    # Slide 5: Architectural Solutions
    slide = prs.slides.add_slide(slide_layout)
    slide.shapes.title.text = "Solutions & Architecture"
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "Modern Tech Stack for Reliability:"
    p = tf.add_paragraph()
    p.text = "• Distributed Locking: Ensuring single-seat ownership during selection."
    p = tf.add_paragraph()
    p.text = "• Microservices: Decoupled services for high availability."
    p = tf.add_paragraph()
    p.text = "• AWS Infrastructure: Leveraging Kubernetes (EKS) for auto-scaling."

    # Slide 6: Collaboration with UX
    slide = prs.slides.add_slide(slide_layout)
    slide.shapes.title.text = "Driving Impact through UX Collaboration"
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "Partnered with UXBERT for Usability Testing:"
    p = tf.add_paragraph()
    p.text = "• Improved stadium seating interface for better clarity."
    p = tf.add_paragraph()
    p.text = "• Consistent pricing and event details across the platform."
    p = tf.add_paragraph()
    p.text = "• Enhanced search and filtering to streamline the booking flow."

    # Slide 7: Results & Achievements
    slide = prs.slides.add_slide(slide_layout)
    slide.shapes.title.text = "Impact & Results"
    content = slide.placeholders[1]
    tf = content.text_frame
    tf.text = "Measuring Success:"
    p = tf.add_paragraph()
    p.text = "• 24 key usability opportunities identified and addressed."
    p = tf.add_paragraph()
    p.text = "• Significant increase in user engagement and conversion rates."
    p = tf.add_paragraph()
    p.text = "• Successfully handled peak Riyadh Season traffic without downtime."

    # Slide 8: Thank You
    slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(slide_layout)
    slide.shapes.title.text = "Thank You!"
    slide.placeholders[1].text = "Ali Husain Sorathiya\nlinkedin.com/in/alihusainsorathiya\ngithub.com/alihusainsorathiya"

    prs.save('Webook_Case_Study_Ali_Husain_Sorathiya.pptx')
    print("Presentation created successfully: Webook_Case_Study_Ali_Husain_Sorathiya.pptx")

if __name__ == "__main__":
    create_presentation()
