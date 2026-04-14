import re
import os
import pickle
from flask import Flask, render_template, request
from PyPDF2 import PdfReader
from docx import Document

app = Flask(__name__, template_folder=os.path.join(os.getcwd(), 'templates'))


quiz_bank = {

"INFORMATION-TECHNOLOGY":[
{"question":"Which language is used for frontend development?","options":["Python","JavaScript","C++","Java"],"answer":"JavaScript","topic":"Frontend"},
{"question":"Which framework builds UI?","options":["React","Flask","Django","Spring"],"answer":"React","topic":"Frontend"},
{"question":"Which tool manages version control?","options":["Git","Docker","Linux","Node"],"answer":"Git","topic":"Tools"},
{"question":"Which markup language structures web pages?","options":["HTML","CSS","Python","SQL"],"answer":"HTML","topic":"HTML"},
{"question":"Which language is mainly used for styling web pages?","options":["CSS","Java","C++","Python"],"answer":"CSS","topic":"CSS"},
{"question":"Which JavaScript library is used for UI components?","options":["React","NumPy","Flask","Django"],"answer":"React","topic":"Frontend"},
{"question":"Which protocol secures websites?","options":["HTTPS","FTP","SMTP","SSH"],"answer":"HTTPS","topic":"Networking"},
{"question":"Which tool automates builds and CI/CD pipelines?","options":["Jenkins","Git","Linux","Docker"],"answer":"Jenkins","topic":"DevOps"}
],

"BUSINESS-DEVELOPMENT":[
{"question":"Which activity helps grow a business?","options":["Marketing","Coding","Cooking","Painting"],"answer":"Marketing","topic":"Business"},
{"question":"Which platform is used for professional networking?","options":["LinkedIn","Instagram","Snapchat","TikTok"],"answer":"LinkedIn","topic":"Networking"},
{"question":"Which skill helps close deals?","options":["Negotiation","Drawing","Cooking","Debugging"],"answer":"Negotiation","topic":"Sales"},
{"question":"Which strategy identifies new business opportunities?","options":["Market Analysis","Debugging","Coding","Testing"],"answer":"Market Analysis","topic":"Business"},
{"question":"Which tool tracks sales leads?","options":["CRM","Excel","AutoCAD","Photoshop"],"answer":"CRM","topic":"Sales"},
{"question":"Which metric measures marketing success?","options":["Conversion Rate","Compile Time","CPU Usage","Memory"],"answer":"Conversion Rate","topic":"Marketing"},
{"question":"Which concept studies customer needs?","options":["Customer Research","Debugging","Deployment","Compilation"],"answer":"Customer Research","topic":"Business"},
{"question":"Which activity promotes products online?","options":["Digital Marketing","Coding","Drawing","Testing"],"answer":"Digital Marketing","topic":"Marketing"}
],

"ADVOCATE":[
{"question":"Who represents clients in court?","options":["Advocate","Doctor","Engineer","Teacher"],"answer":"Advocate","topic":"Law"},
{"question":"Which law deals with crimes?","options":["Criminal Law","Civil Law","Corporate Law","Family Law"],"answer":"Criminal Law","topic":"Law"},
{"question":"Which document starts a legal case?","options":["Petition","Invoice","Receipt","Memo"],"answer":"Petition","topic":"Law"},
{"question":"Which strategy identifies new business opportunities?","options":["Market Analysis","Debugging","Coding","Testing"],"answer":"Market Analysis","topic":"Business"},
{"question":"Which tool tracks sales leads?","options":["CRM","Excel","AutoCAD","Photoshop"],"answer":"CRM","topic":"Sales"},
{"question":"Which metric measures marketing success?","options":["Conversion Rate","Compile Time","CPU Usage","Memory"],"answer":"Conversion Rate","topic":"Marketing"},
{"question":"Which concept studies customer needs?","options":["Customer Research","Debugging","Deployment","Compilation"],"answer":"Customer Research","topic":"Business"},
{"question":"Which activity promotes products online?","options":["Digital Marketing","Coding","Drawing","Testing"],"answer":"Digital Marketing","topic":"Marketing"}

],

"CHEF":[
{"question":"Which tool is essential for cooking?","options":["Knife","Laptop","Router","Printer"],"answer":"Knife","topic":"Cooking"},
{"question":"Which cuisine originates from Italy?","options":["Pasta","Sushi","Biryani","Tacos"],"answer":"Pasta","topic":"Cuisine"},
{"question":"Which ingredient is used for baking?","options":["Flour","Rice","Salt","Oil"],"answer":"Flour","topic":"Cooking"},
{"question":"Which law governs contracts?","options":["Contract Law","Civil Law","Criminal Law","Corporate Law"],"answer":"Contract Law","topic":"Law"},
{"question":"Which court is the highest in India?","options":["Supreme Court","High Court","District Court","Civil Court"],"answer":"Supreme Court","topic":"Law"},
{"question":"Which legal document records agreements?","options":["Contract","Invoice","Receipt","Memo"],"answer":"Contract","topic":"Law"},
{"question":"Which term means a legal dispute?","options":["Litigation","Compilation","Debugging","Deployment"],"answer":"Litigation","topic":"Law"},
{"question":"Which law protects creative works?","options":["Copyright Law","Criminal Law","Tax Law","Civil Law"],"answer":"Copyright Law","topic":"Law"}
],

"ENGINEERING":[
{"question":"Which branch deals with machines?","options":["Mechanical","Civil","Chemical","Electrical"],"answer":"Mechanical","topic":"Engineering"},
{"question":"Which software is used for design?","options":["AutoCAD","Excel","Word","PowerPoint"],"answer":"AutoCAD","topic":"Tools"},
{"question":"Which engineer designs buildings?","options":["Civil","Mechanical","Electrical","Chemical"],"answer":"Civil","topic":"Engineering"},
{"question":"Which cooking method uses dry heat in an oven?","options":["Baking","Boiling","Frying","Steaming"],"answer":"Baking","topic":"Cooking"},
{"question":"Which ingredient thickens sauces?","options":["Cornstarch","Salt","Sugar","Oil"],"answer":"Cornstarch","topic":"Cooking"},
{"question":"Which cuisine uses sushi?","options":["Japanese","Italian","Indian","Mexican"],"answer":"Japanese","topic":"Cuisine"},
{"question":"Which technique cooks food quickly in oil?","options":["Frying","Boiling","Steaming","Roasting"],"answer":"Frying","topic":"Cooking"},
{"question":"Which kitchen tool blends ingredients?","options":["Blender","Knife","Spoon","Fork"],"answer":"Blender","topic":"Cooking"}
],

"ACCOUNTANT":[
{"question":"Which book records financial transactions?","options":["Ledger","Invoice","Memo","Report"],"answer":"Ledger","topic":"Accounting"},
{"question":"Which software is used for accounting?","options":["Tally","Photoshop","Unity","React"],"answer":"Tally","topic":"Tools"},
{"question":"Which statement shows company profit?","options":["Income Statement","Invoice","Memo","Report"],"answer":"Income Statement","topic":"Accounting"}
],

"FINANCE":[
{"question":"Which market trades company shares?","options":["Stock Market","Retail Market","Farm Market","Local Market"],"answer":"Stock Market","topic":"Finance"},
{"question":"Which institution regulates Indian banks?","options":["RBI","SBI","ICICI","Axis"],"answer":"RBI","topic":"Finance"},
{"question":"Which term means profit from investment?","options":["Return","Debt","Loss","Expense"],"answer":"Return","topic":"Finance"}
],

"FITNESS":[
{"question":"Which nutrient builds muscles?","options":["Protein","Carbohydrates","Fat","Sugar"],"answer":"Protein","topic":"Nutrition"},
{"question":"Which activity improves flexibility?","options":["Yoga","Running","Cycling","Swimming"],"answer":"Yoga","topic":"Fitness"},
{"question":"Which exercise improves heart health?","options":["Cardio","Coding","Painting","Cooking"],"answer":"Cardio","topic":"Fitness"}
],

"AVIATION":[
{"question":"Who flies an aircraft?","options":["Pilot","Engineer","Driver","Chef"],"answer":"Pilot","topic":"Aviation"},
{"question":"Which system detects aircraft distance?","options":["Radar","Bluetooth","WiFi","USB"],"answer":"Radar","topic":"Technology"},
{"question":"Which part helps aircraft lift?","options":["Wings","Engine","Wheel","Tail"],"answer":"Wings","topic":"Aviation"}
],

"SALES":[
{"question":"Which skill helps convince customers?","options":["Communication","Cooking","Coding","Drawing"],"answer":"Communication","topic":"Sales"},
{"question":"Which system tracks customers?","options":["CRM","SQL","TensorFlow","Git"],"answer":"CRM","topic":"Sales"},
{"question":"Which activity generates revenue?","options":["Selling","Testing","Debugging","Drawing"],"answer":"Selling","topic":"Sales"}
],

"BANKING":[
{"question":"What does ATM stand for?","options":["Automated Teller Machine","Automatic Transfer Mode","Account Transfer Machine","Auto Transaction Machine"],"answer":"Automated Teller Machine","topic":"Banking"},
{"question":"Which card withdraws money from ATM?","options":["Debit Card","Credit Card","ID Card","SIM Card"],"answer":"Debit Card","topic":"Banking"},
{"question":"Which bank regulates India?","options":["RBI","SBI","ICICI","HDFC"],"answer":"RBI","topic":"Banking"},
{"question":"Which engineering deals with electronics?","options":["Electronics Engineering","Civil","Mechanical","Chemical"],"answer":"Electronics Engineering","topic":"Engineering"},
{"question":"Which tool designs circuits?","options":["Multisim","Excel","Word","PowerPoint"],"answer":"Multisim","topic":"Tools"},
{"question":"Which law relates voltage, current and resistance?","options":["Ohm's Law","Newton's Law","Hooke's Law","Boyle's Law"],"answer":"Ohm's Law","topic":"Physics"},
{"question":"Which process converts raw materials into products?","options":["Manufacturing","Compilation","Debugging","Deployment"],"answer":"Manufacturing","topic":"Engineering"},
{"question":"Which system controls machines automatically?","options":["Automation","Compilation","Debugging","Testing"],"answer":"Automation","topic":"Engineering"}
],

"HEALTHCARE":[
{"question":"Who diagnoses diseases?","options":["Doctor","Engineer","Teacher","Lawyer"],"answer":"Doctor","topic":"Healthcare"},
{"question":"Which device records heart activity?","options":["ECG","Printer","Router","Scanner"],"answer":"ECG","topic":"Healthcare"},
{"question":"Which vitamin comes from sunlight?","options":["Vitamin D","Vitamin A","Vitamin B","Vitamin C"],"answer":"Vitamin D","topic":"Health"}
],

"CONSULTANT":[
{"question":"What does a consultant provide?","options":["Expert Advice","Coding","Cooking","Driving"],"answer":"Expert Advice","topic":"Consulting"},
{"question":"Which skill is essential for consulting?","options":["Problem Solving","Painting","Cooking","Debugging"],"answer":"Problem Solving","topic":"Consulting"},
{"question":"Which activity analyzes business performance?","options":["Business Analysis","Cooking","Painting","Driving"],"answer":"Business Analysis","topic":"Consulting"}
],

"CONSTRUCTION":[
{"question":"Which material is used for building structures?","options":["Concrete","Plastic","Rubber","Paper"],"answer":"Concrete","topic":"Construction"},
{"question":"Who designs building plans?","options":["Architect","Chef","Teacher","Doctor"],"answer":"Architect","topic":"Construction"},
{"question":"Which machine lifts heavy materials?","options":["Crane","Printer","Router","Laptop"],"answer":"Crane","topic":"Construction"}
],

"PUBLIC-RELATIONS":[
{"question":"Which activity builds brand image?","options":["Public Relations","Coding","Testing","Drawing"],"answer":"Public Relations","topic":"PR"},
{"question":"Which skill is important in PR?","options":["Communication","Cooking","Painting","Debugging"],"answer":"Communication","topic":"PR"},
{"question":"Which platform spreads public announcements?","options":["Media","Compiler","Debugger","Router"],"answer":"Media","topic":"PR"}
],

"HR":[
{"question":"What does HR stand for?","options":["Human Resources","High Risk","Human Research","High Resources"],"answer":"Human Resources","topic":"HR"},
{"question":"Which process hires employees?","options":["Recruitment","Debugging","Deployment","Compilation"],"answer":"Recruitment","topic":"HR"},
{"question":"Which activity improves employee skills?","options":["Training","Testing","Coding","Cooking"],"answer":"Training","topic":"HR"}
],

"DESIGNER":[
{"question":"Which tool is used for UI design?","options":["Figma","Python","SQL","TensorFlow"],"answer":"Figma","topic":"Design"},
{"question":"Which software edits images?","options":["Photoshop","Excel","PowerPoint","Word"],"answer":"Photoshop","topic":"Design"},
{"question":"Which principle improves visual clarity?","options":["Contrast","Compile","Loop","Function"],"answer":"Contrast","topic":"Design"},
{"question":"Which method encourages student interaction?","options":["Discussion","Compilation","Debugging","Deployment"],"answer":"Discussion","topic":"Education"},
{"question":"Which tool supports online learning?","options":["Google Classroom","Excel","Photoshop","AutoCAD"],"answer":"Google Classroom","topic":"Teaching"},
{"question":"Which process checks student progress?","options":["Assessment","Debugging","Compilation","Deployment"],"answer":"Assessment","topic":"Education"},
{"question":"Which skill explains complex topics clearly?","options":["Communication","Coding","Drawing","Cooking"],"answer":"Communication","topic":"Teaching"},
{"question":"Which document outlines course topics?","options":["Syllabus","Invoice","Receipt","Memo"],"answer":"Syllabus","topic":"Education"}
],

"ARTS":[
{"question":"Which activity expresses creativity visually?","options":["Painting","Coding","Testing","Debugging"],"answer":"Painting","topic":"Arts"},
{"question":"Which tool is used for sketching?","options":["Pencil","Router","Keyboard","Mouse"],"answer":"Pencil","topic":"Arts"},
{"question":"Which art form uses colors on canvas?","options":["Painting","Music","Dance","Drama"],"answer":"Painting","topic":"Arts"}
],

"TEACHER":[
{"question":"Which skill helps effective teaching?","options":["Communication","Coding","Cooking","Drawing"],"answer":"Communication","topic":"Education"},
{"question":"Which tool presents lessons visually?","options":["PowerPoint","Photoshop","AutoCAD","Unity"],"answer":"PowerPoint","topic":"Teaching"},
{"question":"Which activity tests knowledge?","options":["Examination","Debugging","Compilation","Deployment"],"answer":"Examination","topic":"Education"},
{"question":"Which method encourages student interaction?","options":["Discussion","Compilation","Debugging","Deployment"],"answer":"Discussion","topic":"Education"},
{"question":"Which tool supports online learning?","options":["Google Classroom","Excel","Photoshop","AutoCAD"],"answer":"Google Classroom","topic":"Teaching"},
{"question":"Which process checks student progress?","options":["Assessment","Debugging","Compilation","Deployment"],"answer":"Assessment","topic":"Education"},
{"question":"Which skill explains complex topics clearly?","options":["Communication","Coding","Drawing","Cooking"],"answer":"Communication","topic":"Teaching"},
{"question":"Which document outlines course topics?","options":["Syllabus","Invoice","Receipt","Memo"],"answer":"Syllabus","topic":"Education"}
],

"APPAREL":[
{"question":"Which tool is used in fashion design?","options":["Sewing Machine","Router","Printer","Laptop"],"answer":"Sewing Machine","topic":"Fashion"},
{"question":"Which material is used for clothing?","options":["Fabric","Steel","Glass","Plastic"],"answer":"Fabric","topic":"Fashion"},
{"question":"Which process creates garments?","options":["Stitching","Debugging","Compilation","Deployment"],"answer":"Stitching","topic":"Fashion"}
],

"DIGITAL-MEDIA":[
{"question":"Which platform shares videos online?","options":["YouTube","Excel","Word","PowerPoint"],"answer":"YouTube","topic":"Media"},
{"question":"Which skill edits videos?","options":["Video Editing","Cooking","Coding","Testing"],"answer":"Video Editing","topic":"Media"},
{"question":"Which software edits images?","options":["Photoshop","Tally","MySQL","AutoCAD"],"answer":"Photoshop","topic":"Media"}
],

"AGRICULTURE":[
{"question":"Which tool helps farmers plough land?","options":["Tractor","Laptop","Router","Printer"],"answer":"Tractor","topic":"Agriculture"},
{"question":"Which process grows crops?","options":["Farming","Coding","Debugging","Compilation"],"answer":"Farming","topic":"Agriculture"},
{"question":"Which nutrient helps plants grow?","options":["Fertilizer","Oil","Sugar","Salt"],"answer":"Fertilizer","topic":"Agriculture"}
],

"AUTOMOBILE":[
{"question":"Which engine type uses petrol?","options":["Petrol Engine","Steam Engine","Water Engine","Electric Engine"],"answer":"Petrol Engine","topic":"Automobile"},
{"question":"Which component powers a vehicle?","options":["Engine","Door","Seat","Mirror"],"answer":"Engine","topic":"Automobile"},
{"question":"Which fuel powers electric cars?","options":["Electricity","Petrol","Diesel","Gas"],"answer":"Electricity","topic":"Automobile"}
],

"BPO":[
{"question":"What does BPO stand for?","options":["Business Process Outsourcing","Bank Process Office","Business Product Operation","Business Process Office"],"answer":"Business Process Outsourcing","topic":"BPO"},
{"question":"Which skill is important in BPO jobs?","options":["Communication","Coding","Painting","Cooking"],"answer":"Communication","topic":"BPO"},
{"question":"Which tool handles customer calls?","options":["Call Center Software","SQL","TensorFlow","Git"],"answer":"Call Center Software","topic":"BPO"}
]

}

course_recommendations = {

"INFORMATION-TECHNOLOGY":[
"Full Stack Web Development - Coursera",
"JavaScript Complete Guide - Udemy",
"React Developer Course - Meta",
],

"BUSINESS-DEVELOPMENT":[
"Business Strategy Fundamentals",
"Sales Training Masterclass",
"Marketing Management",
],

"ADVOCATE":[
"Introduction to Corporate Law",
"Criminal Law Fundamentals",
"Legal Writing and Research",
],

"CHEF":[
"Professional Cooking Course",
"Food Safety Certification",
"International Cuisine Masterclass",
],

"ENGINEERING":[
"Engineering Mechanics",
"AutoCAD Design Course",
"Industrial Safety Engineering",
],

"ACCOUNTANT":[
"Tally ERP Accounting Course",
"Financial Accounting Fundamentals",
"Taxation and GST Course",
],

"FINANCE":[
"Financial Markets - Yale University",
"Investment Banking Fundamentals",
"Personal Finance Management",
],

"FITNESS":[
"Certified Fitness Trainer Program",
"Sports Nutrition Certification",
"Yoga Instructor Training",
],

"AVIATION":[
"Commercial Pilot Ground Training",
"Aviation Management",
"Airline Operations Course",
],

"SALES":[
"Professional Sales Training",
"Customer Relationship Management",
"Negotiation Skills for Sales",
],

"BANKING":[
"Banking Operations Course",
"Investment Banking Fundamentals",
"Financial Risk Management",
],

"HEALTHCARE":[
"Healthcare Management",
"Medical Coding and Billing",
"Public Health Fundamentals",
],

"CONSULTANT":[
"Business Consulting Foundations",
"Management Consulting Toolkit",
"Strategic Planning for Consultants",
],

"CONSTRUCTION":[
"Construction Project Management",
"Civil Engineering Design",
"Building Materials and Methods",
],

"PUBLIC-RELATIONS":[
"Public Relations Strategy",
"Corporate Communication",
"Media Relations Training",
],

"HR":[
"Human Resource Management",
"Employee Engagement Training",
"HR Analytics",
],

"DESIGNER":[
"UI/UX Design Specialization",
"Graphic Design Masterclass",
"Adobe Creative Suite Training",
],

"ARTS":[
"Fine Arts Foundations",
"Creative Drawing Techniques",
"Painting and Illustration",
],

"TEACHER":[
"Teaching Methodology",
"Educational Psychology",
"Classroom Management",
],

"APPAREL":[
"Fashion Design Fundamentals",
"Garment Construction",
"Textile Design Course",
],

"DIGITAL-MEDIA":[
"Digital Media Production",
"Video Editing Masterclass",
"Content Creation for Social Media",
],

"AGRICULTURE":[
"Modern Farming Techniques",
"Agricultural Business Management",
"Organic Farming Certification",
],

"AUTOMOBILE":[
"Automobile Engineering Basics",
"Vehicle Maintenance Training",
"Automotive Design Principles",
],

"BPO":[
"BPO Operations Management",
"Customer Service Excellence",
"Call Center Training",
]

}

MODEL_DIR = os.path.join(os.getcwd(), 'models')
model_paths = {
    'rf_categorization': os.path.join(MODEL_DIR, 'rf_classifier_categorization_original.pkl'),
    'tfidf_categorization': os.path.join(MODEL_DIR, 'tfidf_vectorizer_categorization_original.pkl'),
    'rf_job': os.path.join(MODEL_DIR, 'rf_classifier_job_recommendation.pkl'),
    'tfidf_job': os.path.join(MODEL_DIR, 'tfidf_vectorizer_job_recommendation.pkl'),
}

rf_classifier_categorization = None
tfidf_vectorizer_categorization = None
rf_classifier_job_recommendation = None
tfidf_vectorizer_job_recommendation = None

try:
    if os.path.exists(model_paths['rf_categorization']):
        with open(model_paths['rf_categorization'], 'rb') as f:
            rf_classifier_categorization = pickle.load(f)
    if os.path.exists(model_paths['tfidf_categorization']):
        with open(model_paths['tfidf_categorization'], 'rb') as f:
            tfidf_vectorizer_categorization = pickle.load(f)
    if os.path.exists(model_paths['rf_job']):
        with open(model_paths['rf_job'], 'rb') as f:
            rf_classifier_job_recommendation = pickle.load(f)
    if os.path.exists(model_paths['tfidf_job']):
        with open(model_paths['tfidf_job'], 'rb') as f:
            tfidf_vectorizer_job_recommendation = pickle.load(f)

    print("✅ Models loaded. ")
except Exception as e:
    print("❌ Error loading models:", e)


# ======================================================
# Text Extraction Functions
# ======================================================
def pdf_to_text(path):
    """Extract text from PDF file path"""
    try:
        reader = PdfReader(path)
        text = ''
        for page in reader.pages:
            page_text = page.extract_text()
            if page_text:
                text += page_text + '\n'
        return text
    except Exception as e:
        print("❌ PDF extraction error:", e)
        return ""


def txt_to_text(path):
    """Read text from .txt path"""
    try:
        with open(path, 'rb') as f:
            raw = f.read()
            return raw.decode('utf-8', errors='ignore')
    except Exception as e:
        print("❌ TXT extraction error:", e)
        return ""


def docx_to_text(path):
    try:
        doc = Document(path)
        full_text = []
        for para in doc.paragraphs:
            if para.text:
                full_text.append(para.text)
        return '\n'.join(full_text)
    except Exception as e:
        print("❌ DOCX extraction error:", e)
        return ""


def doc_to_text(path):

    try:
        import textract
        text = textract.process(path)
        return text.decode('utf-8', errors='ignore')
    except Exception as e:
        print("⚠️ .doc extraction: textract not available or failed:", e)
        # As a fallback, return empty string so user can be informed.
        return ""


# ======================================================
# Text Cleaning and Prediction
# ======================================================
def cleanResume(txt):
    cleanText = re.sub(r'http\S+\s?', ' ', txt)
    cleanText = re.sub(r'\b(RT|cc)\b', ' ', cleanText)
    cleanText = re.sub(r'#\S+\s?', ' ', cleanText)
    cleanText = re.sub(r'@\S+', '  ', cleanText)
    cleanText = re.sub(r'[%s]' % re.escape("""!"#$%&'()*+,-./:;<=>?@[\]^_`{|}~"""), ' ', cleanText)
    cleanText = re.sub(r'[^\x00-\x7f]', ' ', cleanText)
    cleanText = re.sub(r'\s+', ' ', cleanText)
    return cleanText.strip()


def extract_contact_number_from_resume(text):
    contact_number = None

    # Use regex pattern to find a potential contact number
    pattern = r"\b(?:\+?\d{1,3}[-.\s]?)?\(?\d{3}\)?[-.\s]?\d{3}[-.\s]?\d{4}\b"
    match = re.search(pattern, text)
    if match:
        contact_number = match.group()

    return contact_number

def extract_email_from_resume(text):
    email = None

    # Use regex pattern to find a potential email address
    pattern = r"\b[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}\b"
    match = re.search(pattern, text)
    if match:
        email = match.group()

    return email

def extract_skills_from_resume(text):
    skills_List = [
    'Python', 'Data Analysis', 'Machine Learning', 'Communication', 'Project Management', 'Deep Learning', 'SQL', 'Tableau',
    'Java', 'C++', 'JavaScript', 'HTML', 'CSS', 'React', 'Angular', 'Node.js', 'MongoDB', 'Express.js', 'Git',
    'Research', 'Statistics', 'Quantitative Analysis', 'Qualitative Analysis', 'SPSS', 'R', 'Data Visualization', 'Matplotlib',
    'Seaborn', 'Plotly', 'Pandas', 'Numpy', 'Scikit-learn', 'TensorFlow', 'Keras', 'PyTorch', 'NLTK', 'Text Mining',
    'Natural Language Processing', 'Computer Vision', 'Image Processing', 'OCR', 'Speech Recognition', 'Recommendation Systems',
    'Collaborative Filtering', 'Content-Based Filtering', 'Reinforcement Learning', 'Neural Networks', 'Convolutional Neural Networks',
    'Recurrent Neural Networks', 'Generative Adversarial Networks', 'XGBoost', 'Random Forest', 'Decision Trees', 'Support Vector Machines',
    'Linear Regression', 'Logistic Regression', 'K-Means Clustering', 'Hierarchical Clustering', 'DBSCAN', 'Association Rule Learning',
    'Apache Hadoop', 'Apache Spark', 'MapReduce', 'Hive', 'HBase', 'Apache Kafka', 'Data Warehousing', 'ETL', 'Big Data Analytics',
    'Cloud Computing', 'Amazon Web Services (AWS)', 'Microsoft Azure', 'Google Cloud Platform (GCP)', 'Docker', 'Kubernetes', 'Linux',
    'Shell Scripting', 'Cybersecurity', 'Network Security', 'Penetration Testing', 'Firewalls', 'Encryption', 'Malware Analysis',
    'Digital Forensics', 'CI/CD', 'DevOps', 'Agile Methodology', 'Scrum', 'Kanban', 'Continuous Integration', 'Continuous Deployment',
    'Software Development', 'Web Development', 'Mobile Development', 'Backend Development', 'Frontend Development', 'Full-Stack Development',
    'UI/UX Design', 'Responsive Design', 'Wireframing', 'Prototyping', 'User Testing', 'Adobe Creative Suite', 'Photoshop', 'Illustrator',
    'InDesign', 'Figma', 'Sketch', 'Zeplin', 'InVision', 'Product Management', 'Market Research', 'Customer Development', 'Lean Startup',
    'Business Development', 'Sales', 'Marketing', 'Content Marketing', 'Social Media Marketing', 'Email Marketing', 'SEO', 'SEM', 'PPC',
    'Google Analytics', 'Facebook Ads', 'LinkedIn Ads', 'Lead Generation', 'Customer Relationship Management (CRM)', 'Salesforce',
    'HubSpot', 'Zendesk', 'Intercom', 'Customer Support', 'Technical Support', 'Troubleshooting', 'Ticketing Systems', 'ServiceNow',
    'ITIL', 'Quality Assurance', 'Manual Testing', 'Automated Testing', 'Selenium', 'JUnit', 'Load Testing', 'Performance Testing',
    'Regression Testing', 'Black Box Testing', 'White Box Testing', 'API Testing', 'Mobile Testing', 'Usability Testing', 'Accessibility Testing',
    'Cross-Browser Testing', 'Agile Testing', 'User Acceptance Testing', 'Software Documentation', 'Technical Writing', 'Copywriting',
    'Editing', 'Proofreading', 'Content Management Systems (CMS)', 'WordPress', 'Joomla', 'Drupal', 'Magento', 'Shopify', 'E-commerce',
    'Payment Gateways', 'Inventory Management', 'Supply Chain Management', 'Logistics', 'Procurement', 'ERP Systems', 'SAP', 'Oracle',
    'Microsoft Dynamics', 'Tableau', 'Power BI', 'QlikView', 'Looker', 'Data Warehousing', 'ETL', 'Data Engineering', 'Data Governance',
    'Data Quality', 'Master Data Management', 'Predictive Analytics', 'Prescriptive Analytics', 'Descriptive Analytics', 'Business Intelligence',
    'Dashboarding', 'Reporting', 'Data Mining', 'Web Scraping', 'API Integration', 'RESTful APIs', 'GraphQL', 'SOAP', 'Microservices',
    'Serverless Architecture', 'Lambda Functions', 'Event-Driven Architecture', 'Message Queues', 'GraphQL', 'Socket.io', 'WebSockets'
'Ruby', 'Ruby on Rails', 'PHP', 'Symfony', 'Laravel', 'CakePHP', 'Zend Framework', 'ASP.NET', 'C#', 'VB.NET', 'ASP.NET MVC', 'Entity Framework',
    'Spring', 'Hibernate', 'Struts', 'Kotlin', 'Swift', 'Objective-C', 'iOS Development', 'Android Development', 'Flutter', 'React Native', 'Ionic',
    'Mobile UI/UX Design', 'Material Design', 'SwiftUI', 'RxJava', 'RxSwift', 'Django', 'Flask', 'FastAPI', 'Falcon', 'Tornado', 'WebSockets',
    'GraphQL', 'RESTful Web Services', 'SOAP', 'Microservices Architecture', 'Serverless Computing', 'AWS Lambda', 'Google Cloud Functions',
    'Azure Functions', 'Server Administration', 'System Administration', 'Network Administration', 'Database Administration', 'MySQL', 'PostgreSQL',
    'SQLite', 'Microsoft SQL Server', 'Oracle Database', 'NoSQL', 'MongoDB', 'Cassandra', 'Redis', 'Elasticsearch', 'Firebase', 'Google Analytics',
    'Google Tag Manager', 'Adobe Analytics', 'Marketing Automation', 'Customer Data Platforms', 'Segment', 'Salesforce Marketing Cloud', 'HubSpot CRM',
    'Zapier', 'IFTTT', 'Workflow Automation', 'Robotic Process Automation (RPA)', 'UI Automation', 'Natural Language Generation (NLG)',
    'Virtual Reality (VR)', 'Augmented Reality (AR)', 'Mixed Reality (MR)', 'Unity', 'Unreal Engine', '3D Modeling', 'Animation', 'Motion Graphics',
    'Game Design', 'Game Development', 'Level Design', 'Unity3D', 'Unreal Engine 4', 'Blender', 'Maya', 'Adobe After Effects', 'Adobe Premiere Pro',
    'Final Cut Pro', 'Video Editing', 'Audio Editing', 'Sound Design', 'Music Production', 'Digital Marketing', 'Content Strategy', 'Conversion Rate Optimization (CRO)',
    'A/B Testing', 'Customer Experience (CX)', 'User Experience (UX)', 'User Interface (UI)', 'Persona Development', 'User Journey Mapping', 'Information Architecture (IA)',
    'Wireframing', 'Prototyping', 'Usability Testing', 'Accessibility Compliance', 'Internationalization (I18n)', 'Localization (L10n)', 'Voice User Interface (VUI)',
    'Chatbots', 'Natural Language Understanding (NLU)', 'Speech Synthesis', 'Emotion Detection', 'Sentiment Analysis', 'Image Recognition', 'Object Detection',
    'Facial Recognition', 'Gesture Recognition', 'Document Recognition', 'Fraud Detection', 'Cyber Threat Intelligence', 'Security Information and Event Management (SIEM)',
    'Vulnerability Assessment', 'Incident Response', 'Forensic Analysis', 'Security Operations Center (SOC)', 'Identity and Access Management (IAM)', 'Single Sign-On (SSO)',
    'Multi-Factor Authentication (MFA)', 'Blockchain', 'Cryptocurrency', 'Decentralized Finance (DeFi)', 'Smart Contracts', 'Web3', 'Non-Fungible Tokens (NFTs)'
]
    skills=[]
    for skill in  skills_List:
        pattern = r"\b{}\b".format(re.escape(skill))
        match = re.search(pattern, text, re.IGNORECASE)
        if match:
            skills.append(skill)

    return skills



def extract_education_from_resume(text):
    education = []

    # List of education keywords to match against
    education_keywords = [
        'Computer Science', 'Information Technology', 'Software Engineering', 'Electrical Engineering', 'Mechanical Engineering', 'Civil Engineering',
        'Chemical Engineering', 'Biomedical Engineering', 'Aerospace Engineering', 'Nuclear Engineering', 'Industrial Engineering', 'Systems Engineering',
        'Environmental Engineering', 'Petroleum Engineering', 'Geological Engineering', 'Marine Engineering', 'Robotics Engineering', 'Biotechnology',
        'Biochemistry', 'Microbiology', 'Genetics', 'Molecular Biology', 'Bioinformatics', 'Neuroscience', 'Biophysics', 'Biostatistics', 'Pharmacology',
        'Physiology', 'Anatomy', 'Pathology', 'Immunology', 'Epidemiology', 'Public Health', 'Health Administration', 'Nursing', 'Medicine', 'Dentistry',
        'Pharmacy', 'Veterinary Medicine', 'Medical Technology', 'Radiography', 'Physical Therapy', 'Occupational Therapy', 'Speech Therapy', 'Nutrition',
        'Sports Science', 'Kinesiology', 'Exercise Physiology', 'Sports Medicine', 'Rehabilitation Science', 'Psychology', 'Counseling', 'Social Work',
        'Sociology', 'Anthropology', 'Criminal Justice', 'Political Science', 'International Relations', 'Economics', 'Finance', 'Accounting', 'Business Administration',
        'Management', 'Marketing', 'Entrepreneurship', 'Hospitality Management', 'Tourism Management', 'Supply Chain Management', 'Logistics Management',
        'Operations Management', 'Human Resource Management', 'Organizational Behavior', 'Project Management', 'Quality Management', 'Risk Management',
        'Strategic Management', 'Public Administration', 'Urban Planning', 'Architecture', 'Interior Design', 'Landscape Architecture', 'Fine Arts',
        'Visual Arts', 'Graphic Design', 'Fashion Design', 'Industrial Design', 'Product Design', 'Animation', 'Film Studies', 'Media Studies',
        'Communication Studies', 'Journalism', 'Broadcasting', 'Creative Writing', 'English Literature', 'Linguistics', 'Translation Studies',
        'Foreign Languages', 'Modern Languages', 'Classical Studies', 'History', 'Archaeology', 'Philosophy', 'Theology', 'Religious Studies',
        'Ethics', 'Education', 'Early Childhood Education', 'Elementary Education', 'Secondary Education', 'Special Education', 'Higher Education',
        'Adult Education', 'Distance Education', 'Online Education', 'Instructional Design', 'Curriculum Development'
        'Library Science', 'Information Science', 'Computer Engineering', 'Software Development', 'Cybersecurity', 'Information Security',
        'Network Engineering', 'Data Science', 'Data Analytics', 'Business Analytics', 'Operations Research', 'Decision Sciences',
        'Human-Computer Interaction', 'User Experience Design', 'User Interface Design', 'Digital Marketing', 'Content Strategy',
        'Brand Management', 'Public Relations', 'Corporate Communications', 'Media Production', 'Digital Media', 'Web Development',
        'Mobile App Development', 'Game Development', 'Virtual Reality', 'Augmented Reality', 'Blockchain Technology', 'Cryptocurrency',
        'Digital Forensics', 'Forensic Science', 'Criminalistics', 'Crime Scene Investigation', 'Emergency Management', 'Fire Science',
        'Environmental Science', 'Climate Science', 'Meteorology', 'Geography', 'Geomatics', 'Remote Sensing', 'Geoinformatics',
        'Cartography', 'GIS (Geographic Information Systems)', 'Environmental Management', 'Sustainability Studies', 'Renewable Energy',
        'Green Technology', 'Ecology', 'Conservation Biology', 'Wildlife Biology', 'Zoology']

    for keyword in education_keywords:
        pattern = r"(?i)\b{}\b".format(re.escape(keyword))
        match = re.search(pattern, text)
        if match:
            education.append(match.group())

    return education

def extract_name_from_resume(text):
    name = None

    # Use regex pattern to find a potential name (e.g., "John Doe")
    pattern = r"(\b[A-Z][a-z]+\b)\s(\b[A-Z][a-z]+\b)"
    match = re.search(pattern, text)
    if match:
        name = match.group()

    return name


def predict_category(resume_text):
    if rf_classifier_categorization is None or tfidf_vectorizer_categorization is None:
        return "Model not loaded"
    resume_text = cleanResume(resume_text)
    resume_tfidf = tfidf_vectorizer_categorization.transform([resume_text])
    predicted_category = rf_classifier_categorization.predict(resume_tfidf)[0]
    return predicted_category


def job_recommendation(resume_text):
    if rf_classifier_job_recommendation is None or tfidf_vectorizer_job_recommendation is None:
        return "Model not loaded"
    resume_text = cleanResume(resume_text)
    resume_tfidf = tfidf_vectorizer_job_recommendation.transform([resume_text])
    recommended_job = rf_classifier_job_recommendation.predict(resume_tfidf)[0]
    return recommended_job


# ======================================================
# Flask Routes
# ======================================================
@app.route('/')
def home():
    return render_template('resume.html')


@app.route("/pred", methods=['POST'])
def pred():
    if 'resume' not in request.files:
        return render_template('resume.html', message="No file uploaded!", message_type='error')

    file = request.files['resume']
    filename = file.filename

    if filename == '':
        return render_template('resume.html', message="No file selected!", message_type='error')

    ext = os.path.splitext(filename)[1].lower()

    # Save temporarily
    os.makedirs("temp", exist_ok=True)
    temp_path = os.path.join("temp", filename)
    file.save(temp_path)

    text = ""
    try:
        if ext == ".pdf":
            text = pdf_to_text(temp_path)
        elif ext == ".txt":
            text = txt_to_text(temp_path)
        elif ext == ".docx":
            text = docx_to_text(temp_path)
        elif ext == ".doc":
            text = doc_to_text(temp_path)
        else:
            return render_template('resume.html', message="Invalid file format. Please upload a PDF, TXT, or Word file.", message_type='error')
    finally:
        # cleanup
        try:
            if os.path.exists(temp_path):
                os.remove(temp_path)
        except Exception:
            pass

    if not text or not text.strip():
        return render_template('resume.html', message="Could not extract text. Try a different file or convert to PDF/DOCX.", message_type='error')


    predicted_category = predict_category(text)
    recommended_job = job_recommendation(text)
    phone = extract_contact_number_from_resume(text)
    email = extract_email_from_resume(text)

    extracted_skills = extract_skills_from_resume(text)
    extracted_education = extract_education_from_resume(text)
    name = extract_name_from_resume(text)

    return render_template('resume.html', predicted_category=predicted_category, recommended_job=recommended_job,
                           phone=phone, name=name, email=email, extracted_skills=extracted_skills,
                           extracted_education=extracted_education)

@app.route("/quiz", methods=["POST"])
def quiz():

    category = request.form["category"]

    if category not in quiz_bank:
        category = "INFORMATION-TECHNOLOGY"

    questions = quiz_bank[category][:5]

    return render_template(
        "quiz.html",
        questions=questions,
        category=category
    )


@app.route("/submit_quiz", methods=["POST"])
def submit_quiz():

    score = 0
    topic_scores = {}

    for i in range(1,6):

        user = request.form.get(f"q{i}")
        correct = request.form.get(f"ans{i}")
        topic = request.form.get(f"topic{i}")

        # Fix missing topic values
        if topic is None or topic.strip() == "":
            topic = "General"

        # Initialize topic counter
        if topic not in topic_scores:
            topic_scores[topic] = 0

        # Check answer
        if user == correct:
            score += 1
            topic_scores[topic] += 1

    # Clean dictionary (remove None keys if any)
    topic_scores = {str(k): int(v) for k, v in topic_scores.items() if k is not None}

    category = request.form.get("category")

    if category not in course_recommendations:
        category = "INFORMATION-TECHNOLOGY"

    courses = course_recommendations[category]

    return render_template(
        "analysis.html",
        score=score,
        topic_scores=topic_scores,
        courses=courses
    )


if __name__ == '__main__':
    app.run(debug=True, host='127.0.0.1', port=7000)
