import { GoogleGenAI, Type } from "@google/genai";
import { Document, Packer, Paragraph, TextRun } from "docx";

const ai = new GoogleGenAI({ apiKey: process.env.API_KEY });

// Define complete translations
const translations = {
    en: {
        // Meta
        pageTitle: "FindExpert.ir | University-Industry Bridge",
        brandNameMain: "FindExpert",
        brandNameSub: "FindExpert.ir",
        footerText: "© 2025 FindExpert.ir - All rights reserved.",
        
        // Navigation
        navDashboard: "Dashboard",
        
        // Home Hero
        heroTitle: "Strengthening University-Industry Links",
        heroSubtitle: "Weak university-industry connection is a challenge. We bridge this gap with AI tools.",
        heroBtnStart: "Get Started",
        heroBtnReports: "View Reports",
        
        // Stats
        stat1Label: "Faculty Members",
        stat2Label: "Industry Participation",
        stat3Label: "Growth Potential",
        
        // Value Props
        sectionWhy: "Why FindExpert?",
        value1Title: "Bridge the Gap",
        value1Desc: "By creating a centralized platform, we remove bureaucratic barriers and provide direct industry access to universities.",
        value2Title: "Accelerate Innovation",
        value2Desc: "Our AI tools help researchers turn ideas into practical projects faster.",
        value3Title: "Global Standard",
        value3Desc: "Benchmarking successful global models like UK and Finland to localize progress.",
        
        // Tools Section
        toolsSectionTitle: "Smart Tools",
        reportsSectionTitle: "Reports & Documents",
        
        // Tool Accordions
        accordionUniTitle: "University Directory",
        accordion2Title: "Grant Finder",
        accordion3Title: "RFP Finder",
        accordion1Title: "Proposal Assistant",
        accordion6Title: "AI Video Generator",
        
        // Tool Forms & Placeholders
        // Uni
        uniToolFormTitle: "Search University Information",
        uniToolFormSubtitle: "Find detailed information about Iranian universities.",
        uniFormLabelName: "University Name / Field",
        uniFormPlaceholderName: "e.g., University of Tehran",
        findUniButton: "Get Info",
        placeholderUni: "University details will appear here.",
        
        // Grant
        tool2FormTitle: "Find Environmental Grants",
        tool2FormSubtitle: "Describe your project to find relevant funding opportunities.",
        grantFormLabelTopic: "Project Area / Topic",
        grantFormLabelDescription: "Project Description",
        findGrantsButton: "Find Grants",
        placeholderGrant: "Results appear here.",
        
        // RFP
        tool3FormTitle: "Find RFPs",
        tool3FormSubtitle: "Find collaboration opportunities.",
        rfpFormLabelTopic: "Expertise / Topic",
        rfpFormPlaceholderTopic: "e.g., Waste Management AI",
        rfpFormLabelDescription: "Description",
        findRfpsButton: "Find RFPs",
        placeholderRfp: "Results appear here.",
        
        // Proposal
        tool1FormTitle: "Draft Proposal",
        formLabelDocType: "Section",
        formLabelTopic: "Title",
        formLabelDescription: "Overview",
        generateButton: "Draft",
        copyButton: "Copy",
        placeholderGenerator: "Draft will appear here.",
        
        // Video
        videoToolFormTitle: "Create Video",
        videoFormLabelScenario: "Scenario",
        generateVideoButton: "Generate",
        placeholderVideo: "Video appears here.",
        
        // Buttons
        clearButton: "Clear",
        
        // Report Cards
        reportCard1Title: "Game Theory Analysis",
        reportCard2Title: "Business Plan",
        reportCard3Title: "Investor Pitch Deck",
        reportCard4Title: "Project Proposal",
        linkDocument: "Doc",
        linkSlides: "Slides",
        
        // Report Generator Modal
        reportGenTitle_game_theory: "Game Theory Analysis Generator",
        reportGenTitle_business_plan: "Business Plan Generator",
        reportGenTitle_pitch_deck: "Pitch Deck Content Generator",
        reportGenTitle_project_proposal: "Project Proposal Generator",
        reportGenInputPlaceholder: "Describe your scenario, business idea, or project details here...",
        reportGenBtn: "Generate Document",
        
        // Dashboard
        profileName: "User",
        profileRole: "Researcher",
        statGenerated: "Generated",
        statSaved: "Saved",
        editProfileBtn: "Edit Profile",
        shortcutsTitle: "Shortcuts",
        activityHistoryTitle: "Recent Activity",
        clearHistoryBtn: "Clear History",
        noActivity: "No recent activity found.",
        historyItemGenerated: "Generated content",
        historyItemViewed: "Viewed",
        toolAcademic: "Academic Assistant",
        toolGrant: "Grant Finder",
        toolRfp: "RFP Finder",
        toolUni: "University Directory",
        toolVideo: "Video Generator",
        toolReport: "Report Generator",
        
        // Academic Assistant (Gatsby)
        academicToolFormTitle: "Academic Research Assistant",
        academicToolFormSubtitle: "AI tools to assist in various stages of academic research.",
        academicFormLabelTask: "I need help with:",
        academicOption1: "Idea Generation",
        academicOption2: "Paper Drafting",
        academicOption3: "Patent Drafting",
        academicOption4: "Systematic Review",
        academicFormLabelTopic: "Research Topic",
        academicPlaceholderTopic: "e.g., Deep Learning in Medical Imaging",
        academicFormLabelDetails: "Context / Details",
        academicPlaceholderDetails: "Describe specific focus, available data, or key assumptions...",
        generateAcademicButton: "Get Guidance",
        placeholderAcademic: "Your research assistant results will appear here.",
        
        // Chatbot & Search
        chatbotTitle: "AI Assistant",
        chatPlaceholder: "Ask a question...",
        "searchModal.title": "AI Search",
        "searchModal.placeholder": "Describe what you want to do...",
        
        // Gatsby Page
        gatsbyHeroTitle: "AI Assistant for Scientific Research",
        gatsbyHeroSubtitle: "From idea generation to publication, do everything faster and better with AI.",
        gatsbyHeroBtnStart: "Start for Free",
        gatsbyHeroBtnDemo: "View Demo",
        gatsbyQuickTestTitle: "Quick Test: Enter your research topic",
        gatsbyQuickTestPlaceholder: "e.g., Deep Learning in Medicine",
        gatsbyQuickTestBtn: "Generate Ideas",
        gatsbyQuickTestNote: "Or scroll down for full demo",
        
        featuresTitle: "Powerful Features for Researchers & Innovators",
        featuresSubtitle: "Comprehensive tools to accelerate your research process",
        feature1Title: "Innovative Idea Generation",
        feature1Desc: "Identify research gaps and propose innovative solutions",
        feature2Title: "Scientific Paper Writing",
        feature2Desc: "Generate full papers with references, charts, and equations",
        feature3Title: "Patent Drafting",
        feature3Desc: "Comprehensive patent documents in 11 languages",
        feature4Title: "Systematic Review",
        feature4Desc: "Automated analysis and synthesis of research literature",
        
        processTitle: "Manage your research process with simple clicks",
        processSubtitle: "Three simple paths to start with Gatsby",
        processTabInnovator: "Gatsby Innovator",
        processTabAuthor: "Gatsby Author",
        processTabReviewer: "Gatsby Reviewer",
        processInnovatorDesc: "Let Gatsby Innovator generate original ideas before working on research papers or patent drafts.",
        processStep1Title: "Enter Research Topic",
        processStep2Title: "Problem Analysis",
        processStep3Title: "Solution Generation",
        processStep4Title: "Paper/Patent Output",
        processAuthorDesc: "Gatsby Author helps you structure, draft, and cite your scientific papers with precision.",
        processAuthorStep1: "Outline Generation",
        processAuthorStep2: "Drafting Content",
        processAuthorStep3: "Citation Management",
        processAuthorStep4: "Formatting & Polish",
        processReviewerDesc: "Gatsby Reviewer scans your documents for errors, logical fallacies, and potential improvements.",
        processReviewerStep1: "Upload Document",
        processReviewerStep2: "AI Analysis",
        processReviewerStep3: "Improvement Suggestions",
        processReviewerStep4: "Final Verification",

        pricingTitle: "Plans that match your needs",
        pricingSubtitle: "Transparent pricing. Cancel anytime. Unlimited monthly use.",
        planFreeTitle: "Free",
        periodAlways: "/forever",
        planFreeFeature1: "5 Research Ideas/mo",
        planFreeFeature2: "2 Scientific Papers/mo",
        planFreeFeature3: "Access to Basic AI Models",
        planSubscribe: "Subscribe",
        
        planProTitle: "Professional",
        periodMo: "/mo",
        planProFeature1: "Unlimited Research Ideas",
        planProFeature2: "Unlimited Scientific Papers",
        planProFeature3: "Patent Drafting",
        planProFeature4: "Access to Advanced AI Models",
        
        planEntTitle: "Enterprise",
        planEntPrice: "Contact Us",
        planEntFeature1: "All Professional Features",
        planEntFeature2: "Team Management",
        planEntFeature3: "Dedicated API",
        planContactUs: "Contact Us",

        pricingAlertFree: "You selected the Free plan. Enjoy your trial!",
        pricingAlertPro: "You selected the Professional plan. Redirecting to payment...",
        pricingAlertEnt: "Thank you for your interest. Our sales team will contact you shortly.",

        faqTitle: "Frequently Asked Questions",
        faq1Q: "How does Gatsby work?",
        faq1A: "Gatsby uses advanced AI models to analyze data and generate scientific content. Our algorithms are trained on millions of scientific papers.",
        faq2Q: "Are generated papers publishable?",
        faq2A: "Yes, but we recommend having them reviewed by a human expert before submission to ensure scientific accuracy and adherence to journal standards.",
        faq3Q: "Do you support Persian?",
        faq3A: "Yes, Gatsby fully supports Persian for both input and output and is optimized for Persian scientific texts.",

        // Export Buttons
        downloadWord: "Download Word",
        downloadPdf: "Download PDF",
        sendEmail: "Send Email",

        // Errors
        errorToolAcademic: "AI Error: Could not generate academic advice. Please check your topic and try again.",
        errorToolUni: "AI Error: Could not retrieve university data. Please try a different name.",
        errorToolGrant: "AI Error: Could not find grants. Please verify your topic.",
        errorToolRfp: "AI Error: Could not find RFPs. Please verify your topic.",
        errorToolVideo: "AI Error: Video generation failed. Please try a simpler prompt.",
        errorToolContent: "AI Error: Could not generate content. Please try again.",
        errorToolTracker: "AI Error: Could not generate goals. Please try again.",
        errorToolAdopt: "AI Error: Could not generate adoption plan.",
        errorToolReport: "AI Error: Could not generate report.",
        errorGeneric: "An unexpected error occurred.",
        errorBadRequest: "Bad Request: Please check your input.",
        errorServer: "Server Error: The AI service is currently unavailable.",
        trackerStartDateError: "Please select a start date first.",
    },
    fa: {
        // Meta
        pageTitle: "FindExpert.ir | پل ارتباطی دانشگاه و صنعت",
        brandNameMain: "فایند اکسپرت",
        brandNameSub: "FindExpert.ir",
        footerText: "© 2025 FindExpert.ir - کلیه حقوق محفوظ است.",
        
        // Navigation
        navDashboard: "داشبورد",
        
        // Home Hero
        heroTitle: "تقویت ارتباط دانشگاه و صنعت",
        heroSubtitle: "ارتباط ضعیف دانشگاه و صنعت یک چالش است. ما با ابزارهای هوش مصنوعی این شکاف را پر می‌کنیم.",
        heroBtnStart: "شروع کنید",
        heroBtnReports: "مشاهده گزارشات",
        
        // Stats
        stat1Label: "اعضای هیئت علمی",
        stat2Label: "مشارکت در صنعت",
        stat3Label: "پتانسیل رشد",
        
        // Value Props
        sectionWhy: "چرا فایند اکسپرت؟",
        value1Title: "رفع شکاف ارتباطی",
        value1Desc: "با ایجاد یک پلتفرم متمرکز، موانع بوروکراتیک را حذف کرده و دسترسی مستقیم صنعت به دانشگاه را فراهم می‌کنیم.",
        value2Title: "شتاب‌دهی به نوآوری",
        value2Desc: "ابزارهای هوش مصنوعی ما به پژوهشگران کمک می‌کند تا سریع‌تر ایده‌ها را به پروژه‌های عملی تبدیل کنند.",
        value3Title: "استاندارد جهانی",
        value3Desc: "الگوبرداری از موفق‌ترین مدل‌های جهانی مانند انگلستان و فنلاند برای بومی‌سازی پیشرفت.",
        
        // Tools Section
        toolsSectionTitle: "ابزارهای هوشمند",
        reportsSectionTitle: "گزارشات و اسناد پروژه",
        
        // Tool Accordions
        accordionUniTitle: "دایرکتوری دانشگاه‌های ایران",
        accordion2Title: "یابنده کمک هزینه",
        accordion3Title: "فراخوان یاب",
        accordion1Title: "دستیار پروپوزال",
        accordion6Title: "تولید ویدیو با هوش مصنوعی",
        
        // Tool Forms
        // Uni
        uniToolFormTitle: "جستجوی اطلاعات دانشگاه",
        uniToolFormSubtitle: "یافتن اطلاعات دقیق درباره دانشگاه‌های ایران.",
        uniFormLabelName: "نام دانشگاه / رشته",
        uniFormPlaceholderName: "مثال: دانشگاه تهران",
        findUniButton: "دریافت اطلاعات",
        placeholderUni: "جزئیات دانشگاه در اینجا نمایش داده می‌شود.",
        
        // Grant
        tool2FormTitle: "یابنده گرنت‌های محیط زیستی",
        tool2FormSubtitle: "پروژه خود را شرح دهید تا فرصت‌های تامین مالی مرتبط را بیابید.",
        grantFormLabelTopic: "حوزه پروژه / موضوع",
        grantFormLabelDescription: "توضیحات پروژه",
        findGrantsButton: "یافتن گرنت‌ها",
        placeholderGrant: "نتایج در اینجا نمایش داده می‌شود.",
        
        // RFP
        tool3FormTitle: "یافتن فراخوان‌ها (RFP)",
        tool3FormSubtitle: "یافتن فرصت‌های همکاری.",
        rfpFormLabelTopic: "تخصص / موضوع",
        rfpFormPlaceholderTopic: "مثال: هوش مصنوعی در مدیریت پسماند",
        rfpFormLabelDescription: "توضیحات",
        findRfpsButton: "یافتن فراخوان‌ها",
        placeholderRfp: "نتایج در اینجا نمایش داده می‌شود.",
        
        // Proposal
        tool1FormTitle: "پیش‌نویس پروپوزال",
        formLabelDocType: "بخش",
        formLabelTopic: "عنوان",
        formLabelDescription: "بررسی اجمالی",
        generateButton: "تولید پیش‌نویس",
        copyButton: "کپی",
        placeholderGenerator: "پیش‌نویس در اینجا نمایش داده می‌شود.",
        
        // Video
        videoToolFormTitle: "ساخت ویدیو",
        videoFormLabelScenario: "سناریو",
        generateVideoButton: "تولید",
        placeholderVideo: "ویدیو در اینجا نمایش داده می‌شود.",
        
        // Buttons
        clearButton: "پاک کردن",
        
        // Report Cards
        reportCard1Title: "تحلیل نظریه بازی‌ها",
        reportCard2Title: "طرح کسب و کار (Business Plan)",
        reportCard3Title: "ارائه سرمایه‌گذار (Pitch Deck)",
        reportCard4Title: "پروپوزال پروژه",
        linkDocument: "سند",
        linkSlides: "اسلاید",
        
        // Report Generator Modal
        reportGenTitle_game_theory: "تولیدکننده تحلیل نظریه بازی‌ها",
        reportGenTitle_business_plan: "تولیدکننده طرح کسب و کار",
        reportGenTitle_pitch_deck: "تولیدکننده محتوای ارائه سرمایه‌گذار",
        reportGenTitle_project_proposal: "تولیدکننده پروپوزال پروژه",
        reportGenInputPlaceholder: "سناریو، ایده کسب و کار یا جزئیات پروژه خود را اینجا بنویسید...",
        reportGenBtn: "تولید سند",

        // Dashboard
        profileName: "کاربر",
        profileRole: "پژوهشگر",
        statGenerated: "تولید شده",
        statSaved: "ذخیره شده",
        editProfileBtn: "ویرایش پروفایل",
        shortcutsTitle: "میانبرها",
        activityHistoryTitle: "فعالیت‌های اخیر",
        clearHistoryBtn: "پاک کردن تاریخچه",
        noActivity: "هیچ فعالیت اخیر یافت نشد.",
        historyItemGenerated: "محتوای تولید شده",
        historyItemViewed: "مشاهده شده",
        toolAcademic: "دستیار دانشگاهی",
        toolGrant: "یابنده گرنت",
        toolRfp: "فراخوان یاب",
        toolUni: "دایرکتوری دانشگاه",
        toolVideo: "تولید ویدیو",
        toolReport: "تولید سند",
        
        // Academic Assistant (Gatsby)
        academicToolFormTitle: "دستیار پژوهش دانشگاهی",
        academicToolFormSubtitle: "ابزارهای هوش مصنوعی برای کمک در مراحل مختلف پژوهش دانشگاهی.",
        academicFormLabelTask: "من نیاز به کمک دارم در:",
        academicOption1: "تولید ایده‌های تحقیقاتی نوآورانه",
        academicOption2: "نگارش مقالات علمی",
        academicOption3: "تهیه اسناد ثبت اختراع",
        academicOption4: "مرور سیستماتیک و متاآنالیز",
        academicFormLabelTopic: "موضوع پژوهش",
        academicPlaceholderTopic: "مثال: کاربرد یادگیری عمیق در تصویربرداری پزشکی",
        academicFormLabelDetails: "زمینه / جزئیات",
        academicPlaceholderDetails: "تمرکز خاص، داده‌های موجود یا فرضیات کلیدی خود را شرح دهید...",
        generateAcademicButton: "دریافت راهنمایی",
        placeholderAcademic: "نتایج دستیار پژوهشی شما در اینجا نمایش داده می‌شود.",
        
        // Chatbot & Search
        chatbotTitle: "دستیار هوشمند",
        chatPlaceholder: "سوالی بپرسید...",
        "searchModal.title": "جستجوی هوشمند",
        "searchModal.placeholder": "توضیح دهید چه کاری می‌خواهید انجام دهید...",
        
        // Gatsby Page
        gatsbyHeroTitle: "دستیار هوش مصنوعی برای تحقیقات علمی",
        gatsbyHeroSubtitle: "از تولید ایده تا انتشار مقاله، همه چیز را با هوش مصنوعی سریع‌تر و بهتر انجام دهید",
        gatsbyHeroBtnStart: "شروع رایگان",
        gatsbyHeroBtnDemo: "مشاهده دمو",
        gatsbyQuickTestTitle: "تست سریع: موضوع تحقیق خود را وارد کنید",
        gatsbyQuickTestPlaceholder: "مثال: یادگیری عمیق در پزشکی",
        gatsbyQuickTestBtn: "تولید ایده‌ها",
        gatsbyQuickTestNote: "یا برای دموی کامل به پایین بروید",
        
        featuresTitle: "ویژگی‌های قدرتمند برای محققان و نوآوران",
        featuresSubtitle: "ابزارهای جامع برای تسریع فرآیند تحقیق شما",
        feature1Title: "تولید ایده‌های تحقیقاتی نوآورانه",
        feature1Desc: "شکاف‌های تحقیقاتی را شناسایی کرده و راه‌حل‌های نوآورانه ارائه دهید",
        feature2Title: "نگارش مقالات علمی",
        feature2Desc: "مقالات کامل با منابع، نمودارها و معادلات تولید کنید",
        feature3Title: "تهیه اسناد ثبت اختراع",
        feature3Desc: "اسناد ثبت اختراع جامع به 11 زبان مختلف",
        feature4Title: "مرور سیستماتیک و متاآنالیز",
        feature4Desc: "تحلیل و ترکیب ادبیات تحقیقاتی به صورت خودکار",
        
        processTitle: "فرآیند تحقیق خود را با کلیک‌های ساده مدیریت کنید",
        processSubtitle: "سه مسیر ساده برای شروع کار با گتسبی",
        processTabInnovator: "مبتکر گتسبی",
        processTabAuthor: "نویسنده گتسبی",
        processTabReviewer: "بازبین گتسبی",
        processInnovatorDesc: "اجازه دهید مبتکر گتسبی قبل از شروع کار بر روی مقالات تحقیقاتی یا پیش‌نویس ثبت اختراع، ایده‌های اصیل تولید کند.",
        processStep1Title: "موضوع تحقیق خود را وارد کنید",
        processStep2Title: "تحلیل مسئله و حل مشکل",
        processStep3Title: "تولید و پیاده‌سازی راه‌حل",
        processStep4Title: "تولید مقاله یا ثبت اختراع",
        processAuthorDesc: "نویسنده گتسبی به شما کمک می‌کند تا مقالات علمی خود را با دقت ساختاردهی، نگارش و استناددهی کنید.",
        processAuthorStep1: "تولید ساختار کلی",
        processAuthorStep2: "نگارش محتوا",
        processAuthorStep3: "مدیریت استنادات",
        processAuthorStep4: "قالب‌بندی و ویرایش نهایی",
        processReviewerDesc: "بازبین گتسبی اسناد شما را برای یافتن خطاها، مغالطات منطقی و بهبودهای احتمالی اسکن می‌کند.",
        processReviewerStep1: "بارگذاری سند",
        processReviewerStep2: "تحلیل هوش مصنوعی",
        processReviewerStep3: "پیشنهادات بهبود",
        processReviewerStep4: "تایید نهایی",

        pricingTitle: "برنامه‌هایی که با نیازهای شما مطابقت دارد",
        pricingSubtitle: "قیمت‌گذاری شفاف بدون هزینه‌های پنهان. لغو در هر زمان. استفاده نامحدود ماهانه.",
        planFreeTitle: "رایگان",
        periodAlways: "/همیشه",
        planFreeFeature1: "5 ایده تحقیقاتی در ماه",
        planFreeFeature2: "2 مقاله علمی در ماه",
        planFreeFeature3: "دسترسی به مدل‌های پایه AI",
        planSubscribe: "اشتراک",
        
        planProTitle: "حرفه‌ای",
        periodMo: "/ماهانه",
        planProFeature1: "ایده‌های تحقیقاتی نامحدود",
        planProFeature2: "مقالات علمی نامحدود",
        planProFeature3: "نگارش اسناد اختراع",
        planProFeature4: "دسترسی به مدل‌های پیشرفته AI",
        
        planEntTitle: "سازمانی",
        planEntPrice: "تماس بگیرید",
        planEntFeature1: "تمام امکانات حرفه‌ای",
        planEntFeature2: "مدیریت تیمی",
        planEntFeature3: "API اختصاصی",
        planContactUs: "تماس با ما",

        pricingAlertFree: "شما طرح رایگان را انتخاب کردید. از دوره آزمایشی لذت ببرید!",
        pricingAlertPro: "شما طرح حرفه‌ای را انتخاب کردید. در حال انتقال به درگاه پرداخت...",
        pricingAlertEnt: "با تشکر از علاقه شما. تیم فروش ما به زودی با شما تماس خواهد گرفت.",

        faqTitle: "سوالات متداول",
        faq1Q: "گتسبی چگونه کار می‌کند؟",
        faq1A: "گتسبی از مدل‌های پیشرفته هوش مصنوعی برای تحلیل داده‌ها و تولید محتوای علمی استفاده می‌کند. الگوریتم‌های ما با میلیون‌ها مقاله علمی آموزش دیده‌اند.",
        faq2Q: "آیا مقالات تولید شده قابل انتشار هستند؟",
        faq2A: "بله، اما پیشنهاد می‌شود همیشه قبل از ارسال، توسط یک متخصص انسانی بازبینی شوند تا از دقت علمی و مطابقت با استانداردهای مجله اطمینان حاصل شود.",
        faq3Q: "آیا از زبان فارسی پشتیبانی می‌کنید؟" ,
        faq3A: "بله، گتسبی به طور کامل از زبان فارسی برای ورودی و خروجی پشتیبانی می‌کند و برای متون علمی فارسی بهینه شده است.",
        
        // Export Buttons
        downloadWord: "دریافت ورد (Word)",
        downloadPdf: "دریافت پی‌دی‌اف (PDF)",
        sendEmail: "ارسال به ایمیل",

        // Errors
        errorToolAcademic: "خطای هوش مصنوعی: امکان تولید مشاوره دانشگاهی وجود نداشت. لطفا موضوع را بررسی کنید.",
        errorToolUni: "خطای هوش مصنوعی: امکان بازیابی اطلاعات دانشگاه وجود نداشت.",
        errorToolGrant: "خطای هوش مصنوعی: گرنتی یافت نشد. لطفا موضوع را تغییر دهید.",
        errorToolRfp: "خطای هوش مصنوعی: فراخوانی یافت نشد. لطفا موضوع را تغییر دهید.",
        errorToolVideo: "خطای هوش مصنوعی: تولید ویدیو شکست خورد.",
        errorToolContent: "خطای هوش مصنوعی: تولید محتوا انجام نشد.",
        errorToolTracker: "خطای هوش مصنوعی: تولید اهداف انجام نشد.",
        errorToolAdopt: "خطای هوش مصنوعی: برنامه پذیرش تولید نشد.",
        errorToolReport: "خطای هوش مصنوعی: تولید گزارش انجام نشد.",
        errorGeneric: "یک خطای غیرمنتظره رخ داد.",
        errorBadRequest: "درخواست نامعتبر: لطفا ورودی خود را بررسی کنید.",
        errorServer: "خطای سرور: سرویس هوش مصنوعی در حال حاضر در دسترس نیست.",
        trackerStartDateError: "لطفا ابتدا تاریخ شروع را انتخاب کنید.",
    }
};

let currentLang = 'fa';

class LanguageHandler {
    constructor() {
        this.init();
    }

    init() {
        const btnFa = document.getElementById('lang-fa');
        const btnEn = document.getElementById('lang-en');

        if (btnFa && btnEn) {
            btnFa.addEventListener('click', () => this.setLanguage('fa'));
            btnEn.addEventListener('click', () => this.setLanguage('en'));
        }
        
        // Initial set
        this.updateUI();
    }

    setLanguage(lang: 'fa' | 'en') {
        currentLang = lang;
        document.body.className = `lang-${lang}`;
        document.documentElement.dir = lang === 'fa' ? 'rtl' : 'ltr';
        document.documentElement.lang = lang;
        
        // Update Active Button
        document.querySelectorAll('.lang-switcher button').forEach(b => b.classList.remove('active'));
        document.getElementById(`lang-${lang}`)?.classList.add('active');

        this.updateUI();
        
        // Dispatch event for other components if needed
        document.dispatchEvent(new CustomEvent('languageChanged', { detail: { lang } }));
    }

    updateUI() {
        const elements = document.querySelectorAll('[data-key]');
        elements.forEach(el => {
            const key = el.getAttribute('data-key');
            if (key && translations[currentLang][key]) {
                el.textContent = translations[currentLang][key];
            }
        });

        const placeholders = document.querySelectorAll('[data-key-placeholder]');
        placeholders.forEach(el => {
            const key = el.getAttribute('data-key-placeholder');
            if (key && translations[currentLang][key]) {
                (el as HTMLInputElement).placeholder = translations[currentLang][key];
            }
        });
    }
}

// Initialize when DOM is loaded or immediately if already loaded
function initApp() {
    new LanguageHandler();
    new GoalTracker();
    new NavigationHandler();
    new AcademicResearchAssistant();
    new QuickTestHandler();
    new UserDashboard();
    new LegacyTools();
    new GatsbyPageHandler();
    new ReportGenerator();
    new ToolsHandler();
}

if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', initApp);
} else {
    initApp();
}

class ToolsHandler {
    modalOverlay: HTMLElement | null;
    modalContainer: HTMLElement | null;
    modalTitle: HTMLElement | null;
    closeBtn: HTMLElement | null;

    constructor() {
        this.modalOverlay = document.getElementById('tool-modal-overlay');
        this.modalContainer = document.getElementById('tool-modal-container');
        this.modalTitle = document.getElementById('tool-modal-title');
        this.closeBtn = document.getElementById('tool-modal-close-btn');
        
        this.init();
    }

    init() {
        // Handle "Book" clicks
        document.querySelectorAll('.book-card').forEach(card => {
            card.addEventListener('click', () => {
                const toolId = card.getAttribute('data-tool-id');
                if (toolId) this.openTool(toolId);
            });
        });

        // Handle Dropdown and Mobile Menu clicks
        document.querySelectorAll('.tool-link, .mobile-tool-link').forEach(link => {
            link.addEventListener('click', (e) => {
                e.preventDefault();
                const toolId = link.getAttribute('data-tool-id');
                // Ensure we are on Home page if not already (though tools section is on home)
                if (toolId) {
                    this.openTool(toolId);
                    
                    // Close mobile menu if open
                    const mobileMenu = document.getElementById('mobile-menu');
                    const overlay = document.getElementById('mobile-menu-overlay');
                    if (mobileMenu && overlay) {
                        mobileMenu.classList.remove('open');
                        overlay.classList.remove('open');
                    }
                }
            });
        });

        if (this.closeBtn) {
            this.closeBtn.addEventListener('click', () => this.closeModal());
        }

        if (this.modalOverlay) {
            this.modalOverlay.addEventListener('click', (e) => {
                if (e.target === this.modalOverlay) this.closeModal();
            });
        }
    }

    openTool(toolId: string) {
        if (!this.modalOverlay) return;

        // Hide all tools first
        document.querySelectorAll('.tool-content').forEach(el => el.classList.add('hidden'));

        // Show specific tool
        const toolContent = document.getElementById(`tool-view-${toolId}`);
        if (toolContent) {
            toolContent.classList.remove('hidden');
            
            // Set title
            const titleMap = {
                'uni': 'accordionUniTitle',
                'grant': 'accordion2Title',
                'rfp': 'accordion3Title',
                'proposal': 'accordion1Title',
                'video': 'accordion6Title'
            };
            const titleKey = titleMap[toolId];
            if (titleKey && this.modalTitle) {
                this.modalTitle.textContent = translations[currentLang][titleKey];
            }

            this.modalOverlay.classList.remove('hidden');
        }
    }

    closeModal() {
        if (this.modalOverlay) {
            this.modalOverlay.classList.add('hidden');
        }
    }
}

class GatsbyPageHandler {
    constructor() {
        this.initTabs();
        this.initPricing();
        this.initFaq();
        
        // Re-render tabs on language change
        document.addEventListener('languageChanged', () => {
            const activeTab = document.querySelector('.gatsby-tab-btn.active');
            if (activeTab) {
                const type = activeTab.getAttribute('data-tab');
                this.updateSteps(type || 'innovator');
            }
        });
    }

    initTabs() {
        const tabs = document.querySelectorAll('.gatsby-tab-btn');
        tabs.forEach(tab => {
            tab.addEventListener('click', () => {
                // Remove active class from all
                tabs.forEach(t => {
                    t.classList.remove('active');
                    t.classList.remove('gatsby-btn-primary');
                    t.classList.add('btn-outline');
                });
                
                // Add active to clicked
                tab.classList.add('active');
                tab.classList.remove('btn-outline');
                tab.classList.add('gatsby-btn-primary');
                
                const type = tab.getAttribute('data-tab');
                if (type) {
                    this.updateSteps(type);
                }
            });
        });
    }

    updateSteps(type: string) {
        const descEl = document.getElementById('process-description');
        const container = document.querySelector('.steps-grid');
        
        if (!container) return;

        let stepsData = [];
        let description = "";

        if (type === 'innovator') {
            description = translations[currentLang].processInnovatorDesc;
            stepsData = [
                { color: '#0284c7', bg: '#f0f9ff', text: translations[currentLang].processStep1Title },
                { color: '#a855f7', bg: '#fdf4ff', text: translations[currentLang].processStep2Title },
                { color: '#6366f1', bg: '#eef2ff', text: translations[currentLang].processStep3Title },
                { color: '#db2777', bg: '#fdf2f8', text: translations[currentLang].processStep4Title }
            ];
        } else if (type === 'author') {
            description = translations[currentLang].processAuthorDesc;
            stepsData = [
                { color: '#0284c7', bg: '#f0f9ff', text: translations[currentLang].processAuthorStep1 },
                { color: '#a855f7', bg: '#fdf4ff', text: translations[currentLang].processAuthorStep2 },
                { color: '#6366f1', bg: '#eef2ff', text: translations[currentLang].processAuthorStep3 },
                { color: '#db2777', bg: '#fdf2f8', text: translations[currentLang].processAuthorStep4 }
            ];
        } else if (type === 'reviewer') {
            description = translations[currentLang].processReviewerDesc;
            stepsData = [
                { color: '#0284c7', bg: '#f0f9ff', text: translations[currentLang].processReviewerStep1 },
                { color: '#a855f7', bg: '#fdf4ff', text: translations[currentLang].processReviewerStep2 },
                { color: '#6366f1', bg: '#eef2ff', text: translations[currentLang].processReviewerStep3 },
                { color: '#db2777', bg: '#fdf2f8', text: translations[currentLang].processReviewerStep4 }
            ];
        }

        if (descEl) descEl.textContent = description;

        container.innerHTML = stepsData.map((step, index) => `
            <div style="padding: 1.5rem; background: ${step.bg}; border-radius: 8px;">
                <div style="font-weight: 700; font-size: 1.5rem; color: ${step.color}; margin-bottom: 0.5rem;">${index + 1}</div>
                <p style="font-weight: 500;">${step.text}</p>
            </div>
        `).join('');
    }

    initPricing() {
        document.querySelectorAll('.pricing-btn').forEach(btn => {
            btn.addEventListener('click', (e) => {
                const plan = (e.currentTarget as HTMLElement).getAttribute('data-plan');
                let message = "";
                if (plan === 'free') message = translations[currentLang].pricingAlertFree;
                else if (plan === 'pro') message = translations[currentLang].pricingAlertPro;
                else if (plan === 'enterprise') message = translations[currentLang].pricingAlertEnt;
                
                if (message) alert(message);
            });
        });
    }

    initFaq() {
        document.querySelectorAll('.faq-card').forEach(card => {
            card.addEventListener('click', () => {
                const isActive = card.classList.contains('active');
                
                // Optional: Close others
                document.querySelectorAll('.faq-card').forEach(c => {
                    c.classList.remove('active');
                    const ans = c.querySelector('.faq-answer') as HTMLElement;
                    if (ans) ans.style.maxHeight = '0';
                });

                if (!isActive) {
                    card.classList.add('active');
                    const answer = card.querySelector('.faq-answer') as HTMLElement;
                    if (answer) {
                        answer.style.maxHeight = answer.scrollHeight + 'px';
                    }
                }
            });
        });
    }
}

class HistoryManager {
    static STORAGE_KEY = 'findexpert_history';

    static addEntry(tool: string, title: string, type: 'generated' | 'viewed' = 'generated') {
        const entry = {
            id: Date.now(),
            tool,
            title,
            type,
            date: new Date().toISOString()
        };
        
        const history = this.getHistory();
        history.unshift(entry);
        
        // Limit history to 50 items
        if (history.length > 50) {
            history.pop();
        }
        
        localStorage.setItem(this.STORAGE_KEY, JSON.stringify(history));
        
        // Notify dashboard to update if it exists
        document.dispatchEvent(new CustomEvent('historyUpdated'));
    }

    static getHistory() {
        try {
            const data = localStorage.getItem(this.STORAGE_KEY);
            return data ? JSON.parse(data) : [];
        } catch (e) {
            console.error("Error reading history", e);
            return [];
        }
    }

    static clearHistory() {
        localStorage.removeItem(this.STORAGE_KEY);
        document.dispatchEvent(new CustomEvent('historyUpdated'));
    }

    static getStats() {
        const history = this.getHistory();
        return {
            total: history.length,
            generated: history.filter((h: any) => h.type === 'generated').length,
            saved: 0 // Placeholder for saved items feature
        };
    }
}

class NavigationHandler {
    mobileMenuBtn: HTMLElement | null;
    mobileMenu: HTMLElement | null;
    mobileMenuOverlay: HTMLElement | null;
    navLinks: NodeListOf<HTMLAnchorElement>;
    pageHome: HTMLElement | null;
    pageGatsby: HTMLElement | null;
    pageDashboard: HTMLElement | null;

    constructor() {
        this.mobileMenuBtn = document.getElementById('mobile-menu-btn');
        this.mobileMenu = document.getElementById('mobile-menu');
        this.mobileMenuOverlay = document.getElementById('mobile-menu-overlay');
        this.navLinks = document.querySelectorAll('.nav-link:not(.tool-link):not(.mobile-tool-link)');
        this.pageHome = document.getElementById('page-home');
        this.pageGatsby = document.getElementById('page-gatsby');
        this.pageDashboard = document.getElementById('page-dashboard');

        this.initMobileMenu();
        this.initPageNavigation();
        this.initAccordionLogic();
    }

    initMobileMenu() {
        if (this.mobileMenuBtn && this.mobileMenu && this.mobileMenuOverlay) {
            this.mobileMenuBtn.addEventListener('click', () => this.toggleMenu());
            this.mobileMenuOverlay.addEventListener('click', () => this.closeMenu());
            
            // Close menu when a link is clicked
            this.mobileMenu.querySelectorAll('.mobile-link').forEach(link => {
                link.addEventListener('click', () => this.closeMenu());
            });
        }
    }

    toggleMenu() {
        this.mobileMenu?.classList.toggle('open');
        this.mobileMenuOverlay?.classList.toggle('open');
    }

    closeMenu() {
        this.mobileMenu?.classList.remove('open');
        this.mobileMenuOverlay?.classList.remove('open');
    }

    initPageNavigation() {
        this.navLinks.forEach(link => {
            link.addEventListener('click', (e) => {
                const target = link.getAttribute('data-target');
                if (target) {
                    e.preventDefault();
                    this.switchPage(target);
                    // Update active state
                    this.navLinks.forEach(l => l.classList.remove('active'));
                    // Set active for both desktop and mobile links pointing to this target
                    document.querySelectorAll(`.nav-link[data-target="${target}"]`).forEach(l => l.classList.add('active'));
                }
            });
        });
    }

    switchPage(targetId: string) {
        // Hide all pages first
        if (this.pageHome) this.pageHome.classList.add('hidden');
        if (this.pageGatsby) this.pageGatsby.classList.add('hidden');
        if (this.pageDashboard) this.pageDashboard.classList.add('hidden');

        // Show target page
        if (targetId === 'home' && this.pageHome) {
            this.pageHome.classList.remove('hidden');
        } else if (targetId === 'gatsby' && this.pageGatsby) {
            this.pageGatsby.classList.remove('hidden');
        } else if (targetId === 'dashboard' && this.pageDashboard) {
            this.pageDashboard.classList.remove('hidden');
            // Trigger dashboard refresh
            document.dispatchEvent(new CustomEvent('historyUpdated'));
        }
        
        window.scrollTo(0, 0);
    }

    initAccordionLogic() {
        const accordions = document.querySelectorAll('.tool-accordion');
        accordions.forEach(acc => {
            const header = acc.querySelector('.accordion-header');
            const content = acc.querySelector('.accordion-content') as HTMLElement;
            
            if (header && content) {
                header.addEventListener('click', () => {
                    const isActive = acc.classList.contains('active');
                    
                    // Close all
                    accordions.forEach(otherAcc => {
                        otherAcc.classList.remove('active');
                        const otherContent = otherAcc.querySelector('.accordion-content') as HTMLElement;
                        if(otherContent) otherContent.style.maxHeight = '0';
                    });

                    // Open clicked if wasn't open
                    if (!isActive) {
                        acc.classList.add('active');
                        content.style.maxHeight = content.scrollHeight + "px";
                    }
                });
            }
        });
    }
}

class UserDashboard {
    historyList: HTMLElement | null;
    statGenerated: HTMLElement | null;
    statSaved: HTMLElement | null;
    clearBtn: HTMLElement | null;

    constructor() {
        this.historyList = document.getElementById('dashboard-history-list');
        this.statGenerated = document.getElementById('stat-generated');
        this.statSaved = document.getElementById('stat-saved');
        this.clearBtn = document.getElementById('clear-history-btn');

        if (this.clearBtn) {
            this.clearBtn.addEventListener('click', () => {
                if (confirm('Are you sure you want to clear your history?')) {
                    HistoryManager.clearHistory();
                }
            });
        }

        document.addEventListener('historyUpdated', () => this.render());
        document.addEventListener('languageChanged', () => this.render());
        this.render();
    }

    render() {
        this.updateStats();
        this.renderHistory();
    }

    updateStats() {
        const stats = HistoryManager.getStats();
        if (this.statGenerated) this.statGenerated.textContent = stats.generated.toString();
        if (this.statSaved) this.statSaved.textContent = stats.saved.toString();
    }

    renderHistory() {
        if (!this.historyList) return;

        const history = HistoryManager.getHistory();
        
        if (history.length === 0) {
            this.historyList.innerHTML = `<div class="placeholder-text"><p>${translations[currentLang].noActivity}</p></div>`;
            return;
        }

        this.historyList.innerHTML = history.map((item: any) => {
            const date = new Date(item.date).toLocaleDateString(currentLang === 'fa' ? 'fa-IR' : 'en-US');
            const toolKey = this.getToolKey(item.tool);
            const toolName = translations[currentLang][toolKey] || item.tool;
            const tagColor = this.getTagColor(item.tool);

            return `
            <div class="history-item">
                <div class="history-content">
                    <span class="tag ${tagColor}">${toolName}</span>
                    <h4>${item.title}</h4>
                    <p>${translations[currentLang].historyItemGenerated}</p>
                </div>
                <div class="history-meta">
                    ${date}
                </div>
            </div>
            `;
        }).join('');
    }

    getToolKey(toolName: string) {
        if (toolName.includes('Academic')) return 'toolAcademic';
        if (toolName.includes('Grant')) return 'toolGrant';
        if (toolName.includes('RFP')) return 'toolRfp';
        if (toolName.includes('University')) return 'toolUni';
        if (toolName.includes('Video')) return 'toolVideo';
        if (toolName.includes('Report')) return 'toolReport';
        return toolName;
    }

    getTagColor(toolName: string) {
        if (toolName.includes('Academic')) return 'purple';
        if (toolName.includes('Grant') || toolName.includes('RFP')) return 'green';
        if (toolName.includes('Report')) return 'blue';
        return 'blue';
    }
}

class QuickTestHandler {
    btn: HTMLButtonElement | null;
    input: HTMLInputElement | null;

    constructor() {
        this.btn = document.getElementById('quick-test-btn') as HTMLButtonElement;
        this.input = document.getElementById('quick-test-input') as HTMLInputElement;
        
        if (this.btn) {
            this.btn.addEventListener('click', () => this.handleQuickTest());
        }
    }

    handleQuickTest() {
        const topic = this.input?.value;
        if (topic) {
            // Find the academic form
            const academicTopicInput = document.getElementById('academicTopic') as HTMLInputElement;
            const academicFormSection = document.getElementById('live-demo');
            
            // Ensure we switch to Gatsby page first
            const navHandler = new NavigationHandler(); // Simple instantiation to access switch logic, ideally singleton
            document.getElementById('page-home')?.classList.add('hidden');
            document.getElementById('page-gatsby')?.classList.remove('hidden');
            
            if (academicTopicInput && academicFormSection) {
                // Scroll to section
                setTimeout(() => {
                    academicFormSection.scrollIntoView({ behavior: 'smooth' });
                    // Pre-fill input
                    academicTopicInput.value = topic;
                    // Optional: Highlight the input
                    academicTopicInput.focus();
                    academicTopicInput.style.borderColor = '#ee9b00';
                    setTimeout(() => academicTopicInput.style.borderColor = '', 2000);
                }, 100);
            }
        }
    }
}

class AcademicResearchAssistant {
    form: HTMLFormElement | null;
    generateBtn: HTMLButtonElement | null;
    clearBtn: HTMLButtonElement | null;
    outputContainer: HTMLElement | null;
    errorDisplay: HTMLElement | null;

    constructor() {
        this.form = document.getElementById('academic-form') as HTMLFormElement;
        this.generateBtn = document.getElementById('generateAcademicBtn') as HTMLButtonElement;
        this.clearBtn = document.getElementById('clearAcademicBtn') as HTMLButtonElement;
        this.outputContainer = document.getElementById('academic-report-container');
        this.errorDisplay = document.getElementById('academicErrorDisplay');

        if (this.form) {
            this.form.addEventListener('submit', (e) => this.handleSubmit(e));
        }
        if (this.clearBtn) {
            this.clearBtn.addEventListener('click', () => this.clear());
        }
        
        this.setupExampleTags();
    }

    setupExampleTags() {
        document.querySelectorAll('.example-tag-btn').forEach(btn => {
            btn.addEventListener('click', (e) => {
                const targetId = (e.currentTarget as HTMLElement).getAttribute('data-target');
                const text = (e.currentTarget as HTMLElement).textContent;
                if (targetId && text) {
                    const input = document.getElementById(targetId) as HTMLInputElement | HTMLTextAreaElement;
                    if (input) input.value = text;
                }
            });
        });
    }

    async handleSubmit(e: Event) {
        e.preventDefault();
        
        const taskSelect = document.getElementById('academicTask') as HTMLSelectElement;
        const topicInput = document.getElementById('academicTopic') as HTMLInputElement;
        const detailsInput = document.getElementById('academicDetails') as HTMLTextAreaElement;

        if (!topicInput.value) {
            alert('لطفاً موضوع پژوهش را وارد کنید.');
            return;
        }

        this.setLoading(true);
        this.hideError();

        try {
            const task = taskSelect.value;
            const topic = topicInput.value;
            const details = detailsInput.value;

            let prompt = "";
            let systemInstruction = "You are an expert academic research assistant. Provide high-quality, structured, and scholarly output in Persian (unless requested otherwise).";

            switch (task) {
                case 'idea_generation':
                    prompt = `Generate 5 innovative research ideas for the topic: "${topic}". 
                    Context: ${details}.
                    For each idea, provide:
                    1. Title
                    2. Problem Statement
                    3. Methodology (Brief)
                    4. Expected Contribution`;
                    break;
                case 'paper_drafting':
                    prompt = `Draft an abstract and outline for a research paper on: "${topic}".
                    Context: ${details}.
                    Include:
                    - Title
                    - Abstract (200-300 words)
                    - Outline with key sections (Introduction, Lit Review, Methodology, Results, Discussion).`;
                    break;
                case 'patent_drafting':
                    prompt = `Draft a preliminary patent application summary for: "${topic}".
                    Context: ${details}.
                    Include:
                    - Title of Invention
                    - Field of Invention
                    - Background of the Invention (Problems with prior art)
                    - Summary of the Invention (The solution)
                    - Brief Description of Drawings (Hypothetical)`;
                    break;
                case 'systematic_review':
                    prompt = `Create a protocol for a systematic review on: "${topic}".
                    Context: ${details}.
                    Include:
                    - Research Question (PICO format if applicable)
                    - Search Strategy (Keywords, Databases)
                    - Inclusion/Exclusion Criteria
                    - Data Extraction Plan`;
                    break;
            }

            const response = await ai.models.generateContent({
                model: 'gemini-2.5-flash',
                contents: prompt,
                config: {
                    systemInstruction: systemInstruction,
                    responseMimeType: 'text/plain'
                }
            });

            if (response.text) {
                this.renderOutput(response.text);
                // Save to history
                HistoryManager.addEntry('Academic Assistant', topic);
            } else {
                throw new Error("No response generated");
            }

        } catch (error) {
            console.error(error);
            this.showError('errorToolAcademic');
        } finally {
            this.setLoading(false);
        }
    }

    renderOutput(text: string) {
        if (this.outputContainer) {
            // Simple markdown-like parsing for bold text
            const formattedText = text
                .replace(/\*\*(.*?)\*\*/g, '<strong>$1</strong>')
                .replace(/\n/g, '<br>');
            this.outputContainer.innerHTML = formattedText;
        }
    }

    setLoading(loading: boolean) {
        if (this.generateBtn) {
            this.generateBtn.disabled = loading;
            this.generateBtn.innerHTML = loading ? '<div class="spinner"></div>' : translations[currentLang].generateAcademicButton;
        }
    }

    showError(key: string) {
        if (this.errorDisplay) {
            this.errorDisplay.style.display = 'block';
            this.errorDisplay.textContent = translations[currentLang][key] || key;
        }
    }

    hideError() {
        if (this.errorDisplay) {
            this.errorDisplay.style.display = 'none';
        }
    }

    clear() {
        (document.getElementById('academicTopic') as HTMLInputElement).value = '';
        (document.getElementById('academicDetails') as HTMLTextAreaElement).value = '';
        if (this.outputContainer) {
            this.outputContainer.innerHTML = `<div class="placeholder-text"><svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="currentColor"><path d="M12 3L1 9l11 6 9-4.91V17h2V9M5 13.18v4L12 21l7-3.82v-4L12 17l-7-3.82z"/></svg><span>${translations[currentLang].placeholderAcademic}</span></div>`;
        }
        this.hideError();
    }
}

class ExportHandler {
    constructor() {
        this.init('uni');
    }

    init(toolPrefix: string) {
        const btnWord = document.getElementById(`btn-export-word-${toolPrefix}`);
        const btnPdf = document.getElementById(`btn-export-pdf-${toolPrefix}`);
        const btnEmail = document.getElementById(`btn-export-email-${toolPrefix}`);
        const container = document.getElementById(`${toolPrefix}-report-container`);

        if (btnWord && container) {
            btnWord.addEventListener('click', () => this.exportWord(container.innerText, `${toolPrefix}-report`));
        }
        if (btnPdf && container) {
            btnPdf.addEventListener('click', () => this.exportPdf(container.innerHTML));
        }
        if (btnEmail && container) {
            btnEmail.addEventListener('click', () => this.exportEmail(container.innerText, 'Research Report'));
        }
    }

    async exportWord(text: string, filename: string) {
        const doc = new Document({
            sections: [{
                properties: {},
                children: text.split('\n').map(line => new Paragraph({
                    children: [new TextRun({ text: line, rightToLeft: true })], 
                    bidirectional: true
                })),
            }],
        });

        const blob = await Packer.toBlob(doc);
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = `${filename}.docx`;
        a.click();
    }

    exportPdf(htmlContent: string) {
        const printWindow = window.open('', '', 'width=800,height=600');
        if (printWindow) {
            printWindow.document.write(`
                <html dir="rtl">
                <head>
                    <title>Print Report</title>
                    <style>
                        body { font-family: 'Vazirmatn', sans-serif; padding: 2rem; }
                    </style>
                </head>
                <body>
                    ${htmlContent}
                    <script>
                        window.onload = function() { window.print(); window.close(); }
                    </script>
                </body>
                </html>
            `);
            printWindow.document.close();
        }
    }

    exportEmail(text: string, subject: string) {
        const body = encodeURIComponent(text.substring(0, 1500)); // Limit length
        window.location.href = `mailto:?subject=${encodeURIComponent(subject)}&body=${body}`;
    }
}

// Logic for other tools in HTML to make them functional
class LegacyTools {
    constructor() {
        this.initGrantFinder();
        this.initRfpFinder();
        this.initUniDirectory();
        this.initVideoGenerator();
        this.initProposalAssistant();
        new ExportHandler();
    }

    initGrantFinder() {
        const form = document.getElementById('grant-form');
        if (form) {
            form.addEventListener('submit', async (e) => {
                e.preventDefault();
                const topic = (document.getElementById('grantTopic') as HTMLInputElement).value;
                if (!topic) return alert('Please enter a topic');
                
                const btn = document.getElementById('findGrantsSubmitBtn') as HTMLButtonElement;
                const output = document.getElementById('grant-report-container');
                const errorDisplay = document.getElementById('grantFinderErrorDisplay');
                
                btn.innerHTML = '<div class="spinner"></div>';
                if(errorDisplay) errorDisplay.style.display = 'none';
                
                try {
                    const response = await ai.models.generateContent({
                        model: 'gemini-2.5-flash',
                        contents: `Find 3 research grants for: ${topic}. Return as a list with Name, Amount, and Deadline.`,
                    });
                    if (output && response.text) {
                        output.innerHTML = response.text.replace(/\n/g, '<br>');
                        HistoryManager.addEntry('Grant Finder', topic);
                    }
                } catch (err) {
                    console.error(err);
                    if(errorDisplay) {
                        errorDisplay.style.display = 'block';
                        errorDisplay.textContent = translations[currentLang].errorToolGrant;
                    }
                } finally {
                    btn.innerHTML = translations[currentLang].findGrantsButton;
                }
            });
        }
    }

    initRfpFinder() {
        const form = document.getElementById('rfp-form');
        if (form) {
            form.addEventListener('submit', async (e) => {
                e.preventDefault();
                const topic = (document.getElementById('rfpTopic') as HTMLInputElement).value;
                if (!topic) return alert('Please enter a topic');
                
                const btn = document.getElementById('findRfpsSubmitBtn') as HTMLButtonElement;
                const output = document.getElementById('rfp-report-container');
                const errorDisplay = document.getElementById('rfpFinderErrorDisplay');
                
                btn.innerHTML = '<div class="spinner"></div>';
                if(errorDisplay) errorDisplay.style.display = 'none';
                
                try {
                    const response = await ai.models.generateContent({
                        model: 'gemini-2.5-flash',
                        contents: `Find 3 Requests for Proposals (RFPs) related to: ${topic}. Return title and brief summary.`,
                    });
                    if (output && response.text) {
                        output.innerHTML = response.text.replace(/\n/g, '<br>');
                        HistoryManager.addEntry('RFP Finder', topic);
                    }
                } catch (err) {
                    console.error(err);
                    if(errorDisplay) {
                        errorDisplay.style.display = 'block';
                        errorDisplay.textContent = translations[currentLang].errorToolRfp;
                    }
                } finally {
                    btn.innerHTML = translations[currentLang].findRfpsButton;
                }
            });
        }
    }

    initUniDirectory() {
        const form = document.getElementById('uni-form');
        if (form) {
            form.addEventListener('submit', async (e) => {
                e.preventDefault();
                const name = (document.getElementById('uniName') as HTMLInputElement).value;
                if (!name) return alert('Please enter a university name');
                
                const btn = document.getElementById('findUniSubmitBtn') as HTMLButtonElement;
                const output = document.getElementById('uni-report-container');
                const errorDisplay = document.getElementById('uniDirectoryErrorDisplay');
                
                btn.innerHTML = '<div class="spinner"></div>';
                if(errorDisplay) errorDisplay.style.display = 'none';
                
                try {
                    const response = await ai.models.generateContent({
                        model: 'gemini-2.5-flash',
                        contents: `Provide a detailed summary of ${name} (University in Iran), focusing on its faculties, research centers, and industry connections.`,
                    });
                    if (output && response.text) {
                        output.innerHTML = response.text.replace(/\n/g, '<br>');
                        HistoryManager.addEntry('University Directory', name);
                    }
                } catch (err) {
                    console.error(err);
                    if(errorDisplay) {
                        errorDisplay.style.display = 'block';
                        errorDisplay.textContent = translations[currentLang].errorToolUni;
                    }
                } finally {
                    btn.innerHTML = translations[currentLang].findUniButton;
                }
            });
        }
    }
    
    initVideoGenerator() {
         const form = document.getElementById('video-form');
        if (form) {
            form.addEventListener('submit', async (e) => {
                e.preventDefault();
                const scenario = (document.getElementById('videoScenario') as HTMLInputElement).value;
                if (!scenario) return alert('Please enter a scenario');
                
                const btn = document.getElementById('generateVideoBtn') as HTMLButtonElement;
                const output = document.getElementById('video-report-container');
                const errorDisplay = document.getElementById('videoFinderErrorDisplay');
                
                btn.innerHTML = '<div class="spinner"></div>';
                if(errorDisplay) errorDisplay.style.display = 'none';
                
                try {
                    // Simulate video generation with a text script for now, as Veo requires API key which user might not have set up in this context yet
                    const response = await ai.models.generateContent({
                        model: 'gemini-2.5-flash',
                        contents: `Create a video script for the following scenario: ${scenario}. Include scene descriptions and narration.`,
                    });
                    if (output && response.text) {
                        output.innerHTML = `<strong>Video Script Generated:</strong><br><br>` + response.text.replace(/\n/g, '<br>');
                        HistoryManager.addEntry('Video Generator', scenario);
                    }
                } catch (err) {
                    console.error(err);
                    if(errorDisplay) {
                        errorDisplay.style.display = 'block';
                        errorDisplay.textContent = translations[currentLang].errorToolVideo;
                    }
                } finally {
                    btn.innerHTML = translations[currentLang].generateVideoButton;
                }
            });
        }
    }
    
    initProposalAssistant() {
         const form = document.getElementById('doc-form');
        if (form) {
            form.addEventListener('submit', async (e) => {
                e.preventDefault();
                const topic = (document.getElementById('topic') as HTMLInputElement).value;
                const instructions = (document.getElementById('customInstructions') as HTMLTextAreaElement).value;
                
                const btn = document.getElementById('generate-btn') as HTMLButtonElement;
                const output = document.getElementById('generated-report');
                const errorDisplay = document.getElementById('errorDisplay');
                
                btn.innerHTML = '<div class="spinner"></div>';
                if(errorDisplay) errorDisplay.style.display = 'none';
                
                try {
                    const response = await ai.models.generateContent({
                        model: 'gemini-2.5-flash',
                        contents: `Draft a proposal section for "${topic}". Context: ${instructions}.`,
                    });
                    if (output && response.text) {
                        output.innerHTML = response.text.replace(/\n/g, '<br>');
                        HistoryManager.addEntry('Proposal Assistant', topic);
                    }
                } catch (err) {
                    console.error(err);
                    if(errorDisplay) {
                        errorDisplay.style.display = 'block';
                        errorDisplay.textContent = translations[currentLang].errorToolContent;
                    }
                } finally {
                    btn.innerHTML = translations[currentLang].generateButton;
                }
            });
        }
    }
}

export class GoalTracker {
    aiSuggestBtn: HTMLButtonElement;
    errorDisplay: HTMLElement;

    constructor() {
        this.aiSuggestBtn = document.getElementById('aiSuggestGoalsBtn') as HTMLButtonElement;
        this.errorDisplay = document.getElementById('projectTrackerErrorDisplay') as HTMLElement;
        
        if (this.aiSuggestBtn) {
            this.aiSuggestBtn.addEventListener('click', () => this.suggestGoals());
        }
    }

    addGoal(text: string) {
        const goalsList = document.getElementById('goals-list');
        if (goalsList) {
            const li = document.createElement('li');
            li.className = 'goal-item';
            li.innerHTML = `
                <input type="checkbox">
                <label>${text}</label>
                <button class="delete-goal-btn">&times;</button>
            `;
            goalsList.appendChild(li);
            
            // Add delete functionality
            const deleteBtn = li.querySelector('.delete-goal-btn');
            deleteBtn?.addEventListener('click', () => li.remove());
        }
    }

    showError(key: string) {
        if (this.errorDisplay) {
            this.errorDisplay.style.display = 'block';
            this.errorDisplay.textContent = translations[currentLang][key] || key || 'An error occurred';
        }
    }

    async suggestGoals() {
        const startDateInput = document.getElementById('projectStartDate') as HTMLInputElement;
        // Check if element exists before accessing value (though usually it should be in HTML)
        if (startDateInput && !startDateInput.value) {
            alert(translations[currentLang].trackerStartDateError);
            return;
        }

        this.aiSuggestBtn.disabled = true;
        const originalBtnText = this.aiSuggestBtn.innerHTML;
        this.aiSuggestBtn.innerHTML = '<div class="spinner"></div>';
        if (this.errorDisplay) this.errorDisplay.style.display = 'none';

        try {
            const existingGoals = Array.from(document.querySelectorAll('#goals-list li label')).map(l => l.textContent);
            
            const prompt = `Based on a project starting on ${startDateInput ? startDateInput.value : 'today'}, suggest 3-5 logical milestones/goals. 
            ${existingGoals.length > 0 ? 'Existing goals: ' + existingGoals.join(', ') : ''}
            Return ONLY a JSON array of strings. Example: ["Complete Phase 1", "Submit Report"]`;

            const response = await ai.models.generateContent({
                model: 'gemini-2.5-flash',
                contents: prompt,
                config: {
                    responseMimeType: 'application/json',
                    responseSchema: {
                        type: Type.ARRAY,
                        items: { type: Type.STRING }
                    }
                }
            });

            const text = response.text;
            if (!text) throw new Error("No response generated");

            const goals = JSON.parse(text);
            
            if (!Array.isArray(goals)) {
                throw new Error("Invalid response format");
            }

            goals.forEach((goalText: string) => {
                this.addGoal(goalText);
            });
            
            HistoryManager.addEntry('Project Tracker', 'Generated Milestones');

        } catch (error) {
            console.error(error);
            this.showError('errorToolTracker'); 
        } finally {
            this.aiSuggestBtn.disabled = false;
            this.aiSuggestBtn.innerHTML = originalBtnText;
        }
    }
}

class ReportGenerator {
    modalOverlay: HTMLElement | null;
    modalContainer: HTMLElement | null;
    modalTitle: HTMLElement | null;
    closeBtn: HTMLElement | null;
    generateBtn: HTMLButtonElement | null;
    input: HTMLTextAreaElement | null;
    output: HTMLElement | null;
    currentType: string | null = null;

    constructor() {
        this.modalOverlay = document.getElementById('report-modal-overlay');
        this.modalContainer = document.getElementById('report-modal-container');
        this.modalTitle = document.getElementById('report-modal-title');
        this.closeBtn = document.getElementById('report-modal-close-btn');
        this.generateBtn = document.getElementById('report-generate-btn') as HTMLButtonElement;
        this.input = document.getElementById('report-input') as HTMLTextAreaElement;
        this.output = document.getElementById('report-output');

        this.init();
    }

    init() {
        // Find all report cards and attach click listeners
        document.querySelectorAll('.report-card').forEach(card => {
            card.addEventListener('click', (e) => {
                // Prevent bubbling if clicking on links inside
                if ((e.target as HTMLElement).closest('a')) return;

                const type = card.getAttribute('data-report-type');
                if (type) {
                    this.openModal(type);
                }
            });
        });

        if (this.closeBtn) {
            this.closeBtn.addEventListener('click', () => this.closeModal());
        }

        if (this.modalOverlay) {
            this.modalOverlay.addEventListener('click', (e) => {
                if (e.target === this.modalOverlay) this.closeModal();
            });
        }

        if (this.generateBtn) {
            this.generateBtn.addEventListener('click', () => this.generateReport());
        }
        
        // Listen to language change to update modal titles if open
        document.addEventListener('languageChanged', () => {
             if (this.currentType && !this.modalOverlay?.classList.contains('hidden')) {
                 this.updateModalTitle(this.currentType);
                 if (this.generateBtn) this.generateBtn.textContent = translations[currentLang].reportGenBtn;
                 if (this.input) this.input.placeholder = translations[currentLang].reportGenInputPlaceholder;
             }
        });
    }

    openModal(type: string) {
        this.currentType = type;
        this.updateModalTitle(type);
        
        if (this.input) {
            this.input.value = '';
            this.input.placeholder = translations[currentLang].reportGenInputPlaceholder;
        }
        if (this.output) this.output.innerHTML = '';
        if (this.generateBtn) this.generateBtn.textContent = translations[currentLang].reportGenBtn;

        if (this.modalOverlay) {
            this.modalOverlay.classList.remove('hidden');
        }
    }

    updateModalTitle(type: string) {
        if (!this.modalTitle) return;
        
        const titleKey = `reportGenTitle_${type}`;
        this.modalTitle.textContent = translations[currentLang][titleKey] || type.replace('_', ' ').toUpperCase();
    }

    closeModal() {
        if (this.modalOverlay) {
            this.modalOverlay.classList.add('hidden');
        }
        this.currentType = null;
    }

    async generateReport() {
        if (!this.currentType || !this.input?.value) {
            alert('لطفا جزئیات را وارد کنید.');
            return;
        }

        const topic = this.input.value;
        const type = this.currentType;

        if (this.generateBtn) {
            this.generateBtn.disabled = true;
            this.generateBtn.innerHTML = '<div class="spinner"></div>';
        }

        try {
            let prompt = "";
            let systemInstruction = "You are an expert consultant and academic writer. Provide detailed, professional outputs in Persian (unless requested otherwise). Use markdown for formatting.";

            switch (type) {
                case 'game_theory':
                    prompt = `Perform a Game Theory Analysis for the following scenario: "${topic}".
                    Define:
                    1. Players
                    2. Strategies for each player
                    3. Payoffs (qualitative or quantitative)
                    4. Nash Equilibrium or optimal strategies
                    5. Conclusion/Recommendation`;
                    break;
                case 'business_plan':
                    prompt = `Draft a comprehensive Business Plan for: "${topic}".
                    Include sections:
                    1. Executive Summary
                    2. Company Overview
                    3. Products/Services
                    4. Market Analysis
                    5. Marketing Strategy
                    6. Operational Plan
                    7. Financial Projections (Estimated)`;
                    break;
                case 'pitch_deck':
                    prompt = `Create content for an Investor Pitch Deck for: "${topic}".
                    Provide content for 10 slides:
                    1. Title Slide
                    2. Problem
                    3. Solution
                    4. Market Size
                    5. Product Demo/Features
                    6. Business Model
                    7. Competition
                    8. Go-to-Market Strategy
                    9. Team
                    10. The Ask (Financials)`;
                    break;
                case 'project_proposal':
                    prompt = `Write a professional Project Proposal for: "${topic}".
                    Include:
                    1. Introduction/Background
                    2. Problem Statement
                    3. Objectives
                    4. Methodology/Approach
                    5. Timeline/Milestones
                    6. Budget Estimate
                    7. Expected Outcomes`;
                    break;
            }

            const response = await ai.models.generateContent({
                model: 'gemini-2.5-flash',
                contents: prompt,
                config: {
                    systemInstruction: systemInstruction,
                    responseMimeType: 'text/plain'
                }
            });

            if (response.text && this.output) {
                 const formattedText = response.text
                    .replace(/\*\*(.*?)\*\*/g, '<strong>$1</strong>')
                    .replace(/\n/g, '<br>');
                this.output.innerHTML = formattedText;
                
                HistoryManager.addEntry('Report Generator', `${translations[currentLang][`reportGenTitle_${type}`]} - ${topic.substring(0, 20)}...`);
            }

        } catch (error) {
            console.error(error);
            if (this.output) this.output.textContent = translations[currentLang].errorToolReport;
        } finally {
            if (this.generateBtn) {
                this.generateBtn.disabled = false;
                this.generateBtn.textContent = translations[currentLang].reportGenBtn;
            }
        }
    }
}