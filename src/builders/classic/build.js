const {
  Document, Packer, Paragraph, TextRun, AlignmentType,
  LevelFormat, BorderStyle, PageBreak, TabStopType,
  Table, TableRow, TableCell, WidthType, ShadingType,
  VerticalAlign, ImageRun
} = require('docx');
const fs = require('fs');
const path = require('path');

const projectRoot = path.resolve(__dirname, "..", "..", "..");
const outputDir = path.join(projectRoot, "output");

const ACCENT = "1F3A6E";
const GRAY = "555555";
const LIGHT_GRAY = "888888";
const CONTENT_WIDTH = 9360; // 8.5" - 2x0.75" margins

// Photo dimensions: original 401x480 → scale to 90x108 pts in doc
const PHOTO_W = 90;
const PHOTO_H = 108;
const photoData = fs.readFileSync(path.join(projectRoot, "assets", "Harshit Photo.jpg"));

fs.mkdirSync(outputDir, { recursive: true });

function sectionHeader(text) {
  return new Paragraph({
    spacing: { before: 160, after: 40 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: ACCENT, space: 3 } },
    children: [
      new TextRun({ text: text.toUpperCase(), bold: true, size: 22, color: ACCENT, font: "Arial" })
    ]
  });
}

function bullet(text) {
  return new Paragraph({
    numbering: { reference: "bullets", level: 0 },
    spacing: { before: 26, after: 26 },
    children: [new TextRun({ text, size: 19, font: "Arial", color: "222222" })]
  });
}

function jobHeader(title, company, dateRange) {
  return new Paragraph({
    spacing: { before: 120, after: 26 },
    tabStops: [{ type: TabStopType.RIGHT, position: CONTENT_WIDTH }],
    children: [
      new TextRun({ text: title, bold: true, size: 21, font: "Arial", color: "111111" }),
      new TextRun({ text: "  \u2014  ", size: 19, font: "Arial", color: LIGHT_GRAY }),
      new TextRun({ text: company, size: 20, font: "Arial", color: ACCENT, bold: true }),
      new TextRun({ text: "\t", size: 19 }),
      new TextRun({ text: dateRange, size: 18, font: "Arial", color: LIGHT_GRAY, italics: true }),
    ]
  });
}

function subLabel(text) {
  return new Paragraph({
    spacing: { before: 20, after: 26 },
    children: [new TextRun({ text, size: 18, font: "Arial", color: GRAY, italics: true })]
  });
}

function skillRow(label, value) {
  return new Paragraph({
    spacing: { before: 22, after: 22 },
    children: [
      new TextRun({ text: label + "  ", bold: true, size: 19, font: "Arial", color: "111111" }),
      new TextRun({ text: value, size: 19, font: "Arial", color: "333333" }),
    ]
  });
}

function sp(pts = 40) {
  return new Paragraph({ spacing: { before: 0, after: pts }, children: [new TextRun("")] });
}

const doc = new Document({
  numbering: {
    config: [{
      reference: "bullets",
      levels: [{
        level: 0, format: LevelFormat.BULLET, text: "\u2013",
        alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 440, hanging: 220 } } }
      }]
    }]
  },
  styles: {
    default: { document: { run: { font: "Arial", size: 20 } } }
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 900, right: 1080, bottom: 900, left: 1080 }
      }
    },
    children: [

      // ── HEADER: Photo + Name/Contact in a table ──
      new Table({
        width: { size: CONTENT_WIDTH, type: WidthType.DXA },
        columnWidths: [1440, 7920],
        borders: {
          top: { style: BorderStyle.NONE, size: 0 },
          bottom: { style: BorderStyle.NONE, size: 0 },
          left: { style: BorderStyle.NONE, size: 0 },
          right: { style: BorderStyle.NONE, size: 0 },
          insideH: { style: BorderStyle.NONE, size: 0 },
          insideV: { style: BorderStyle.NONE, size: 0 },
        },
        rows: [
          new TableRow({
            children: [
              // Photo cell
              new TableCell({
                width: { size: 1440, type: WidthType.DXA },
                verticalAlign: VerticalAlign.CENTER,
                margins: { top: 0, bottom: 0, left: 0, right: 120 },
                children: [
                  new Paragraph({
                    alignment: AlignmentType.LEFT,
                    children: [
                      new ImageRun({
                        type: "jpg",
                        data: photoData,
                        transformation: { width: PHOTO_W, height: PHOTO_H },
                        altText: { title: "Harshit Wadhera", description: "Profile photo", name: "photo" }
                      })
                    ]
                  })
                ]
              }),
              // Name + contact cell
              new TableCell({
                width: { size: 7920, type: WidthType.DXA },
                verticalAlign: VerticalAlign.CENTER,
                margins: { top: 0, bottom: 0, left: 120, right: 0 },
                children: [
                  new Paragraph({
                    spacing: { before: 0, after: 40 },
                    children: [new TextRun({ text: "HARSHIT WADHERA", bold: true, size: 52, font: "Arial", color: "0D1B3E" })]
                  }),
                  new Paragraph({
                    spacing: { before: 0, after: 60 },
                    children: [new TextRun({ text: "Lead Full Stack Engineer", size: 24, font: "Arial", color: ACCENT, bold: true })]
                  }),
                  new Paragraph({
                    spacing: { before: 0, after: 0 },
                    children: [
                      new TextRun({ text: "harshitwadhera20@gmail.com", size: 18, font: "Arial", color: GRAY }),
                      new TextRun({ text: "  \u2022  9953539400  \u2022  Delhi, India", size: 18, font: "Arial", color: GRAY }),
                    ]
                  }),
                  new Paragraph({
                    spacing: { before: 20, after: 0 },
                    children: [
                      new TextRun({ text: "linkedin.com/in/harshitwadhera", size: 18, font: "Arial", color: ACCENT }),
                      new TextRun({ text: "  \u2022  github.com/harshitwadhera", size: 18, font: "Arial", color: ACCENT }),
                    ]
                  }),
                ]
              })
            ]
          })
        ]
      }),

      sp(60),

      // ── PROFESSIONAL SUMMARY ──
      sectionHeader("Professional Summary"),
      sp(20),
      new Paragraph({
        spacing: { before: 30, after: 50 },
        children: [new TextRun({
          text: "Results-driven Lead Full Stack Engineer with 12 years of experience architecting and delivering scalable, cloud-native SaaS platforms for enterprise and product-led organizations. Deep expertise across distributed microservices, event-driven backend systems, and high-performance frontend engineering. Proven track record of leading cross-functional engineering teams, owning end-to-end product delivery, and driving measurable improvements in system performance, reliability, and infrastructure efficiency. Actively exploring AI-assisted development workflows and LLM-based document intelligence to drive next-generation product innovation.",
          size: 19, font: "Arial", color: "333333"
        })]
      }),

      // ── CORE TECHNICAL SKILLS ──
      sectionHeader("Core Technical Skills"),
      sp(30),
      skillRow("Backend:", "Java, Spring Boot, Spring MVC, Spring Security, Microservices, REST APIs, Distributed Systems"),
      skillRow("Frontend:", "Angular, TypeScript, JavaScript, jQuery, HTML5, CSS3, Bootstrap"),
      skillRow("Cloud & DevOps:", "AWS, Docker, CI/CD Pipelines, Cloud-Native Architecture, Infrastructure Optimization"),
      skillRow("Data & Messaging:", "Apache Kafka, Oracle, MongoDB, Large File Processing, Document Search Systems"),
      skillRow("Testing:", "Playwright, Cypress, Cucumber, Automated Testing, Test Strategy"),
      skillRow("Architecture:", "System Design, Scalable SaaS Platforms, Enterprise Product Engineering"),
      skillRow("AI & Innovation:", "LLM Exploration, AI-Assisted Developer Workflows, Document Intelligence"),
      sp(20),

      // ── PROFESSIONAL EXPERIENCE ──
      sectionHeader("Professional Experience"),

      // Siemens
      jobHeader("Lead Full Stack Engineer", "Siemens", "May 2021 \u2013 Present \u2022 Delhi"),
      subLabel("AssetFox \u2014 Enterprise SaaS Platform for Asset & Document Management"),
      bullet("Architected and led end-to-end delivery of an enterprise SaaS platform for asset and document management, serving large-scale industrial customers across multiple geographies."),
      bullet("Designed a distributed microservices architecture comprising 7+ independently deployable services, improving system modularity, fault isolation, and release velocity."),
      bullet("Led and mentored a team of 4 engineers, establishing engineering standards, code review practices, and delivery cadence to ensure consistent quality and on-time delivery."),
      bullet("Optimized large document processing pipelines through backend query optimization and pagination strategies, significantly reducing processing latency."),
      bullet("Implemented event-driven inter-service communication using Apache Kafka, enabling reliable asynchronous processing for document ingestion and audit workflows."),
      bullet("Migrated test automation framework from Cypress to Playwright, improving test stability, execution speed, and cross-browser coverage."),
      bullet("Reduced AWS infrastructure costs by designing an automated non-production environment shutdown strategy, delivering measurable monthly savings."),
      bullet("Built scalable REST APIs powering document intelligence and asset search functionality, supporting advanced query patterns and metadata-driven retrieval."),
      bullet("Contributed to cloud-native product evolution decisions, influencing architecture roadmap for next-generation platform capabilities."),
      bullet("Explored LLM-based document intelligence approaches and integrated AI-assisted developer productivity workflows, improving team throughput on routine engineering tasks."),

      // Tech Mahindra
      jobHeader("Senior Software Engineer", "Tech Mahindra", "Aug 2019 \u2013 May 2021 \u2022 Pune"),
      subLabel("NG-WFMT \u2014 Enterprise Workflow Management Platform"),
      bullet("Designed and developed core workflow management modules enabling enterprise-grade project creation, task orchestration, and lifecycle management using Angular and Spring Boot."),
      bullet("Implemented structured Angular UI components with robust data validation across complex multi-step enterprise workflows."),
      bullet("Built a JSON-based integration mechanism enabling secure, schema-validated communication between the platform and external enterprise systems."),
      bullet("Developed automated file transfer workflows improving end-to-end interoperability between internal and third-party systems."),
      bullet("Delivered backend service enhancements that improved workflow execution performance and supported scaling to higher transaction volumes."),
      bullet("Led a team of 3 engineers with direct client reporting, ensuring delivery quality and alignment with product requirements."),

      // TCS
      jobHeader("System Engineer", "Tata Consultancy Services (TCS)", "Nov 2018 \u2013 May 2019 \u2022 Pune"),
      bullet("Participated in work product estimation and provided project-level inputs to the Project Manager for scheduling and resource planning."),
      bullet("Supported client stakeholders in resolving technical queries within agreed SLA timelines, maintaining high satisfaction during engagement."),

      // Cognizant
      jobHeader("Associate Software Engineer \u2192 Software Engineer", "Cognizant", "Mar 2015 \u2013 Oct 2018 \u2022 Gurugram"),
      subLabel("Full Stack & Enterprise Application Engineering \u2014 Banking, Insurance & Security Domains"),
      bullet("Delivered full stack engineering across multiple client engagements including policy lifecycle management and vulnerability remediation for enterprise banking and insurance applications."),
      bullet("Built and maintained backend services in Java and Spring supporting complex business logic, transaction processing, and system integration."),
      bullet("Developed Angular and JavaScript frontend modules contributing to responsive, client-facing enterprise portals."),
      bullet("Led vulnerability analysis and remediation for SIR application (Wave 2), resolving SQL injection and cross-site scripting exposures."),
      bullet("Designed and delivered a full policy purchase workflow (Revamp of Term Policy), enabling customers to complete policy issuance in a single session."),
      bullet("Recognized with the Diamond in the Rough Award for exceptional early-career technical ownership, impact, and delivery quality."),
      sp(30),

      // ── EDUCATION ──
      sectionHeader("Education"),
      sp(20),
      new Paragraph({
        spacing: { before: 50, after: 30 },
        tabStops: [{ type: TabStopType.RIGHT, position: CONTENT_WIDTH }],
        children: [
          new TextRun({ text: "B.Tech in Computer Science", bold: true, size: 21, font: "Arial", color: "111111" }),
          new TextRun({ text: "  \u2014  DIT School of Engineering, Delhi", size: 19, font: "Arial", color: GRAY }),
          new TextRun({ text: "\t", size: 19 }),
          new TextRun({ text: "2010 \u2013 2014", size: 18, font: "Arial", color: LIGHT_GRAY, italics: true }),
        ]
      }),
      sp(20),

      sectionHeader("AI & Innovation"),
      sp(20),
      bullet("Explored LLM-based document intelligence techniques for enterprise platform, evaluating foundation models for automated classification and metadata extraction."),
      bullet("Implemented AI-assisted developer productivity workflows using code generation tooling, measurably reducing routine development overhead."),
      bullet("Participated in internal engineering hackathons focused on AI-powered product features, contributing working prototypes for document intelligence use cases."),
      bullet("Attended enterprise AI and technology innovation summits, staying current with applied AI in cloud-native and SaaS product engineering."),
      sp(30),

      // ── CERTIFICATIONS & AWARDS ──
      sectionHeader("Certifications & Awards"),
      sp(20),
      bullet("AWS Certified Developer \u2013 Associate \u2014 Amazon Web Services"),
      bullet("Innovation Award \u2014 Siemens (Recognized for high-impact contribution to enterprise platform engineering and cloud architecture)"),
      bullet("Diamond in the Rough Award \u2014 Cognizant (Early-career recognition for exceptional technical ownership and delivery performance)"),
      sp(30),
    ]
  }]
});

Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync(path.join(outputDir, "harshit_wadhera_resume_v2.docx"), buf);
  console.log("Done");
});
