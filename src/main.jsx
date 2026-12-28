import React, { useRef, useState } from "react";
import { createRoot } from "react-dom/client";
import { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, BorderStyle, TabStopType, Table, TableRow, TableCell, WidthType, ExternalHyperlink } from "docx";
import { saveAs } from "file-saver";
import { jsPDF } from "jspdf";
import { Download, FileText, FileType2, Plus, Trash2, ChevronDown, ChevronUp, Eye, PencilLine, Phone, Mail, MapPin } from "lucide-react";
import "./styles.css";

const starter = {
  name: "Debasish Mohanta",
  role: "Java Backend Developer | 4.5 Years Experience | Bengaluru, India",
  email: "mohanta.mx@gmail.com",
  phone: "+91 9439528421",
  linkedin: "https://www.linkedin.com/in/dmohanta/",
  github: "https://github.com/abdmohanta",
  location: "HSR Layout, Bengaluru",
  summary: "Java Backend Developer with 4.5 years of experience building scalable, secure backend systems for government and insurance platforms. Skilled in Core Java, Spring Boot, Hibernate, Microservices and REST APIs, with hands-on work on the National Single Window System (NSWS), Tele-MANAS e-mental health platform and an Insurance Claim Web Application. Experienced with Keycloak, WSO2 API Gateway, AWS and Redis caching, and AI-assisted development tools. Strong in OOPs, Collections, Multithreading, Java 8/11/17, unit testing and CI/CD.",
  skills: [
    { title: "Languages", detail: "Java (Core Java & Advanced Java, Java version - 8/11/17), SQL" },
    { title: "Backend & Frameworks", detail: "Spring Boot, Hibernate, Microservices Architecture, REST APIs, J2EE, Spring Security, gRPC, Design Patterns, DSA, Servlets, JSP/JSTL, HTML & CSS" },
    { title: "Messaging & Databases", detail: "Apache Kafka, MySQL, PostgreSQL, MongoDB / NoSQL, Redis (Caching), Spring Cache" },
    { title: "Tools & Platforms", detail: "Git/GitHub, SVN, Maven, Gradle, Jenkins, JUnit, Mockito, Postman/Swagger, Grafana, Jira, AWS, Keycloak (Authentication & Authorization), WSO2 API Gateway, AI Tools (ChatGPT, GitHub Copilot, Claude etc)" }
  ],
  education: [
    { school: "Suddhananda Engineering and Research Center, Odisha [BPUT]", degree: "B.Tech — Automobile Engineering", detail: "75.3%", place: "Odisha, India", date: "" }
  ],
  experience: [
    { company: "Ideabytes Software | Tele-MANAS (Mental Health)", place: "telemanas.mohfw.gov.in", title: "Senior Software Developer (Java Developer)", date: "Jan 2026 – Present", bullets: ["Building backend for a government e-mental health platform managing helpline calls and caller data securely, using Java 17 and Spring Boot microservices for performance and scalability.", "Used gRPC for fast inter-service communication and developed REST APIs exposed through WSO2 API Gateway and secured with Keycloak authentication and authorization; worked with PostgreSQL, optimized queries, and added Redis caching for frequently accessed data to reduce database load and reduce response time with proper exception handling.", "Applied OOPs, Collections, Multithreading, Concurrency, and Java 8 Lambdas/Streams; wrote JUnit unit tests and used Git, Maven and Jenkins for build and deployment."] },
    { company: "Tata Consultancy Services (TCS) / Coventine Digital Pvt. Ltd. — National Single Window System (NSWS)", place: "nsws.gov.in", title: "Java Developer", date: "Aug 2024 – Sep 2025", bullets: ["Developed and deployed the FSSAI application and Form Builder journey for NSWS (Digital India) using Java 8/11, J2EE, Spring Boot, microservices and RESTful services, with Kafka for inter-service communication.", "Designed and integrated secure APIs with third-party systems through API gateway, ensuring performance, data consistency and compliance with government protocols; managed and optimised MySQL and MongoDB databases.", "Ensured code reliability through JUnit and Mockito; used AI tools (ChatGPT, GitHub Copilot etc) to speed up coding, code review and issue analysis; automated build and CI/CD pipelines using Git, Maven and Jenkins, tracking progress via Jira."] },
    { company: "Unitrans Infotech Services Pvt. Ltd. — Insurance Claim Web Application", place: "norahclinical.com", title: "Java Developer", date: "Mar 2022 – Jul 2024", bullets: ["Developed an Insurance Claim Web Application using Java 8/11, Spring Boot, microservices architecture and J2EE to automate and streamline the complete claim filing and processing workflow.", "Designed and integrated RESTful APIs with Kafka for asynchronous messaging and real-time updates with external insurance systems; optimised MySQL through query tuning and indexing.", "Built robust backend components applying OOPs, Collections, Multithreading and Concurrency; ensured quality via JUnit testing and CI/CD using Git, Maven, Jira and Jenkins."] }
  ],
  projects: [
    { name: "Tele-MANAS — Government E-Mental Health Platform", tools: "Java 17 | Spring Boot | gRPC | PostgreSQL | AI Tools", bullets: ["Secure backend managing helpline calls and caller data, with microservices, gRPC inter-service communication and REST APIs for system integrations."] },
    { name: "National Single Window System (NSWS) — FSSAI & Form Builder", tools: "Java 8/11 | Spring Boot | Kafka | MySQL | MongoDB", bullets: ["Automated business approval workflows and seamless government integration, with secure third-party API integration."] },
    { name: "Insurance Claim Web Application", tools: "Java 8/11 | Spring Boot | Kafka | MySQL", bullets: ["Streamlined claim filing and processing with real-time Kafka messaging, efficient tools for insurance professionals and an enhanced user experience."] }
  ],
  achievements: [
    "Achievements: Team Players Award for collaborating effectively with cross-functional teams; code reviews contributing to 20% improvement in quality metrics and 15% reduction in bugs reported during testing.",
    "Interests: Photography & Videography | Reading Tech Articles"
  ],
  certifications: [
    { title: "Certificate Course in Java Development — Udemy", date: "" },
    { title: "Certificate Course in Java Full Stack Development — Pankaj Sir Academy", date: "2021 – 2022" }
  ]
};

const defaultStyle = {
  fontFamily: "Times New Roman",
  fontSize: 9,
  textColor: "#202734",
  headingColor: "#1e3b5c",
  headingSpacing: 3,
  contentSpacing: 0.75,
  entrySpacing: 4
};

const defaultSectionOrder = ["summary", "skills", "experience", "projects", "education", "certifications", "achievements"];
const defaultSectionTitles = {
  summary: "Professional Summary",
  skills: "Core Competencies",
  education: "Education",
  experience: "Work Experience",
  projects: "Key Projects",
  achievements: "Additional Information",
  certifications: "Certifications"
};

function splitLines(value) {
  return (Array.isArray(value) ? value : String(value || "").split(/\r?\n/)).map(line => String(line).trim()).filter(Boolean);
}

function getResumeSections(data, sectionOrder, sectionTitles, customSections) {
  return sectionOrder.flatMap(id => {
    let section;
    switch (id) {
      case "summary":
        if (data.summary) section = { kind: "text", text: data.summary };
        break;
      case "skills":
        if (data.skills.length) section = { kind: "skills", items: data.skills };
        break;
      case "education":
      case "experience":
      case "projects":
        if (data[id].length) section = { kind: id, items: data[id] };
        break;
      case "achievements":
        if (data[id].length) section = { kind: "bullets", items: data[id] };
        break;
      case "certifications":
        if (data.certifications.length) section = { kind: "certifications", items: data.certifications };
        break;
      default: {
        const customSection = customSections.find(item => item.id === id);
        const items = splitLines(customSection?.content);
        if (items.length) section = { kind: "bullets", items };
      }
    }
    return section ? [{ id, title: sectionTitles[id] || id, ...section }] : [];
  });
}

const clone = (v) => JSON.parse(JSON.stringify(v));
const websitePattern = /(?:https?:\/\/|www\.)[^\s|,]+|(?:[a-z\d](?:[a-z\d-]*[a-z\d])?\.)+[a-z]{2,}(?:\/[^\s|,]*)?/gi;
const commonWebsiteTlds = new Set("com org net edu gov mil int in uk us ca au de fr jp cn io dev app ai co me info biz online site cloud".split(" "));
const linkColor = "2674B9";
function normalizeWebsiteUrl(value) {
  const candidate = /^https?:\/\//i.test(value) ? value : `https://${value}`;
  try {
    const url = new URL(candidate);
    return url.protocol === "http:" || url.protocol === "https:" ? url.href : "";
  } catch {
    return "";
  }
}
function getTextParts(value) {
  const text = String(value ?? "");
  const parts = [];
  let cursor = 0;
  for (const match of text.matchAll(websitePattern)) {
    const raw = match[0];
    const start = match.index ?? 0;
    let end = raw.length;
    while (end > 0 && /[.,;:!?)\]}]/.test(raw[end - 1])) end--;
    const candidate = raw.slice(0, end);
    if (!candidate || text[start - 1] === "@" || text[start + end] === "@") continue;
    const isExplicitUrl = /^https?:\/\//i.test(candidate) || /^www\./i.test(candidate);
    const finalLabel = candidate.replace(/^https?:\/\//i, "").replace(/^www\./i, "").split(/[./]/).filter(Boolean).at(-1)?.toLowerCase();
    if (!isExplicitUrl && !commonWebsiteTlds.has(finalLabel)) continue;
    const href = normalizeWebsiteUrl(candidate);
    if (!href) continue;
    if (start > cursor) parts.push({ text: text.slice(cursor, start) });
    parts.push({ text: candidate.replace(/^https?:\/\//i, "").replace(/^www\./i, "").replace(/\/$/, ""), href });
    cursor = start + end;
  }
  if (cursor < text.length) parts.push({ text: text.slice(cursor) });
  return parts.length ? parts : [{ text }];
}
function LinkedText({ text }) {
  return getTextParts(text).map((part, index) => part.href
    ? <a key={index} href={part.href} target="_blank" rel="noreferrer">{part.text}</a>
    : <React.Fragment key={index}>{part.text}</React.Fragment>);
}
function App() {
  const [data, setData] = useState(starter);
  const [styleSettings, setStyleSettings] = useState(defaultStyle);
  const [sectionOrder, setSectionOrder] = useState(defaultSectionOrder);
  const [sectionTitles, setSectionTitles] = useState(defaultSectionTitles);
  const [customSections, setCustomSections] = useState([]);
  const [tab, setTab] = useState("Personal");
  const [showPreview, setShowPreview] = useState(true);
  const customSectionNumber = useRef(0);
  const update = (key, value) => setData(d => ({ ...d, [key]: value }));
  const updateNested = (section, index, field, value) => setData(d => ({ ...d, [section]: d[section].map((item, i) => i === index ? { ...item, [field]: value } : item) }));
  const addItem = (section, item) => update(section, [...data[section], item]);
  const removeItem = (section, index) => update(section, data[section].filter((_, i) => i !== index));

  const editorTabSectionIds = { Skills: "skills", Education: "education", Experience: "experience", Projects: "projects", Achievements: "achievements", Certifications: "certifications" };
  const editorTabs = ["Personal", "Skills", "Education", "Experience", "Projects", "Achievements", "Certifications", ...customSections.map(section => section.id), "Design", "Sections"];
  const sectionLabel = id => customSections.find(section => section.id === id)?.title || sectionTitles[id] || id;
  const tabLabel = id => id.startsWith("custom-") ? sectionLabel(id) : editorTabSectionIds[id] ? sectionLabel(editorTabSectionIds[id]) : id;
  const renameSection = (id, title) => setSectionTitles(current => ({ ...current, [id]: title }));
  const moveSection = (index, offset) => setSectionOrder(current => {
    const target = index + offset;
    if (target < 0 || target >= current.length) return current;
    const reordered = [...current];
    [reordered[index], reordered[target]] = [reordered[target], reordered[index]];
    return reordered;
  });
  const removeSection = id => {
    setSectionOrder(current => current.filter(sectionId => sectionId !== id));
    if (id.startsWith("custom-")) {
      setCustomSections(current => current.filter(section => section.id !== id));
      setSectionTitles(current => {
        const next = { ...current };
        delete next[id];
        return next;
      });
    }
    if (tab === id) setTab("Sections");
  };
  const addCustomSection = () => {
    const id = `custom-${++customSectionNumber.current}`;
    setCustomSections(current => [...current, { id, content: "" }]);
    setSectionTitles(current => ({ ...current, [id]: "New Section" }));
    setSectionOrder(current => [...current, id]);
    setTab(id);
  };
  const renderSectionManager = () => (
    <div className="section-manager">
      <div className="design-intro"><strong>Organize resume sections</strong><p>Rename headings, change their order, or remove and restore sections. The personal header stays at the top.</p></div>
      <div className="section-list">
        {sectionOrder.map((id, index) => <div className="section-row" key={id}>
          <span className="section-position">{index + 1}</span>
          <label className="section-title-field">Heading
            <input value={sectionLabel(id)} onChange={e=>renameSection(id,e.target.value)} aria-label={`${sectionLabel(id)} heading`} />
          </label>
          <div className="section-row-actions">
            <button className="icon-btn" onClick={()=>moveSection(index,-1)} disabled={index===0} aria-label={`Move ${sectionLabel(id)} up`}><ChevronUp size={16}/></button>
            <button className="icon-btn" onClick={()=>moveSection(index,1)} disabled={index===sectionOrder.length-1} aria-label={`Move ${sectionLabel(id)} down`}><ChevronDown size={16}/></button>
            <button className="icon-btn danger" onClick={()=>removeSection(id)} aria-label={`Remove ${sectionLabel(id)}`}><Trash2 size={16}/></button>
          </div>
        </div>)}
      </div>
      <div className="section-add-controls">
        <label>Restore built-in section
          <select value="" onChange={e=>e.target.value && setSectionOrder(current=>[...current,e.target.value])}>
            <option value="">Choose a section</option>
            {Object.entries(defaultSectionTitles).filter(([id])=>!sectionOrder.includes(id)).map(([id,title])=><option key={id} value={id}>{title}</option>)}
          </select>
        </label>
        <button className="add-btn" onClick={addCustomSection}><Plus size={16}/> Add custom section</button>
      </div>
    </div>
  );
  const renderListEditor = (section, fields, blank) => (
    <div className="editor-list">
      {data[section].map((item, index) => (
        <div className="edit-card" key={index}>
          <div className="edit-card-head"><strong>{item.title || item.school || item.company || item.name || `${section} ${index + 1}`}</strong><button className="icon-btn danger" onClick={() => removeItem(section, index)} aria-label="Remove"><Trash2 size={16}/></button></div>
          <div className="field-grid">
            {fields.map(([field, label, multiline]) => <label className={multiline ? "wide" : ""} key={field}>{label}
              {multiline ? <textarea rows="2" value={item[field] || ""} onChange={e => updateNested(section,index,field,e.target.value)} /> : <input value={item[field] || ""} onChange={e => updateNested(section,index,field,e.target.value)} />}
            </label>)}
          </div>
        </div>
      ))}
      <button className="add-btn" onClick={() => addItem(section, blank)}><Plus size={16}/> Add {section.slice(0,-1)}</button>
    </div>
  );

  const renderBulletEditor = (section) => (
    <div className="editor-list">
      {data[section].map((item, index) => <div className="bullet-edit" key={index}>
        <textarea rows="2" value={item} onChange={e => update(section, data[section].map((v,i)=>i===index?e.target.value:v))}/>
        <button className="icon-btn danger" onClick={()=>removeItem(section,index)}><Trash2 size={16}/></button>
      </div>)}
      <button className="add-btn" onClick={()=>addItem(section,"New item") }><Plus size={16}/> Add item</button>
    </div>
  );

  const renderEditor = () => {
    if (tab === "Design") return <div className="design-controls">
      <div className="design-intro"><strong>Customize your resume</strong><p>Changes apply to the live preview and downloaded files.</p></div>
      <label>Font family<select value={styleSettings.fontFamily} onChange={e=>setStyleSettings(s=>({...s,fontFamily:e.target.value}))}>
        <option value="Arial">Arial</option><option value="Georgia">Georgia</option><option value="Calibri">Calibri</option><option value="Times New Roman">Times New Roman</option>
      </select></label>
      <label className="size-control">Body font size <span>{styleSettings.fontSize}px</span>
        <input type="range" min="8" max="12" step="0.5" value={styleSettings.fontSize} onChange={e=>setStyleSettings(s=>({...s,fontSize:Number(e.target.value)}))}/>
        <small>8px · Compact <span>12px · Larger</span></small>
      </label>
      <label className="size-control">Space after section headings <span>{styleSettings.headingSpacing} pt</span>
        <input type="range" min="0" max="12" step="0.5" value={styleSettings.headingSpacing} onChange={e=>setStyleSettings(s=>({...s,headingSpacing:Number(e.target.value)}))}/>
      </label>
      <label className="size-control">Space after content blocks <span>{styleSettings.contentSpacing} pt</span>
        <input type="range" min="0" max="12" step="0.25" value={styleSettings.contentSpacing} onChange={e=>setStyleSettings(s=>({...s,contentSpacing:Number(e.target.value)}))}/>
      </label>
      <label className="size-control">Space between entries <span>{styleSettings.entrySpacing} pt</span>
        <input type="range" min="0" max="12" step="0.5" value={styleSettings.entrySpacing} onChange={e=>setStyleSettings(s=>({...s,entrySpacing:Number(e.target.value)}))}/>
      </label>
      <div className="color-controls">
        <label>Text color <span className="color-input"><input type="color" value={styleSettings.textColor} onChange={e=>setStyleSettings(s=>({...s,textColor:e.target.value}))}/>{styleSettings.textColor}</span></label>
        <label>Heading color <span className="color-input"><input type="color" value={styleSettings.headingColor} onChange={e=>setStyleSettings(s=>({...s,headingColor:e.target.value}))}/>{styleSettings.headingColor}</span></label>
      </div>
      <button className="add-btn reset-design" onClick={()=>setStyleSettings(defaultStyle)}>Reset design</button>
    </div>;
    if (tab === "Sections") return renderSectionManager();
    const customSection = customSections.find(section => section.id === tab);
    if (customSection) return <div className="field-grid personal-fields">
      <label className="wide">Section content (one item per line)
        <textarea rows="8" value={customSection.content} onChange={e=>setCustomSections(current=>current.map(section=>section.id===tab?{...section,content:e.target.value}:section))} placeholder="Add a line for each item in this section."/>
      </label>
    </div>;
    if (tab === "Personal") return <div className="field-grid personal-fields">
      {[["name","Full name"],["role","Professional title"],["email","Email"],["phone","Phone"],["linkedin","LinkedIn"],["github","GitHub"],["location","Location"]].map(([k,l])=><label key={k}>{l}<input value={data[k]} placeholder={k==="linkedin"?"https://www.linkedin.com/in/your-profile":k==="github"?"https://github.com/username":undefined} onChange={e=>update(k,e.target.value)}/></label>)}
      <label className="wide">Professional summary<textarea rows="4" value={data.summary} onChange={e=>update("summary",e.target.value)}/></label>
    </div>;
    if (tab === "Skills") return renderListEditor("skills", [["title","Category"],["detail","Skills (comma separated)",true]], {title:"New category",detail:""});
    if (tab === "Education") return renderListEditor("education", [["school","Institution"],["degree","Degree / Course"],["detail","Grade / Detail"],["place","Location"],["date","Dates"]], {school:"Institution",degree:"Degree / Course",detail:"",place:"City",date:"Year – Year"});
    if (tab === "Experience") return renderListEditor("experience", [["company","Company"],["title","Job title"],["place","Location"],["date","Dates"],["bullets","Responsibilities (one per line)",true]], {company:"Company",title:"Job title",place:"Location",date:"Dates",bullets:["Describe your contribution."]});
    if (tab === "Projects") return renderListEditor("projects", [["name","Project name"],["tools","Tools and Technologies"],["bullets","Details (one per line)",true]], {name:"Project name",tools:"",bullets:["Describe the project and your contribution."]});
    if (tab === "Achievements") return renderBulletEditor("achievements");
    if (tab === "Certifications") return renderListEditor("certifications", [["title","Certification"],["date","Dates"]], {title:"Certification",date:""});
  };

  const resumeSections = getResumeSections(data, sectionOrder, sectionTitles, customSections);
  const preview = <ResumePreview data={data} styleSettings={styleSettings} sections={resumeSections}/>;

  async function exportDocx() {
    const children = [];
    const scale = styleSettings.fontSize / defaultStyle.fontSize;
    const font = styleSettings.fontFamily;
    const spacingTwips = points => Math.round(points*20);
    const line = { style: BorderStyle.SINGLE, size: 5, color: "777777" };
    const textRuns = (text, opts={}) => getTextParts(text).map(part => {
      const run = new TextRun({
        text:part.text,
        font,
        size:Math.round((opts.size || 17)*scale),
        bold:!!opts.bold,
        italics:!!opts.italic,
        color:part.href ? linkColor : opts.color || styleSettings.textColor.slice(1),
        ...(part.href ? {style:"Hyperlink"} : {})
      });
      return part.href ? new ExternalHyperlink({children:[run],link:part.href}) : run;
    });
    const addRule = () => children.push(new Paragraph({ text: "", border: { bottom: line }, spacing: { before: 30, after: 70 } }));
    const addSection = (heading) => {
      children.push(new Paragraph({ children:[new TextRun({text:heading.toUpperCase(),bold:true,size:Math.round(19*scale),font,color:styleSettings.headingColor.slice(1)})], spacing:{before:130,after:spacingTwips(styleSettings.headingSpacing)}, border:{bottom:{...line,color:styleSettings.headingColor.slice(1)}} }));
    };
    const p = (text, opts={}) => children.push(new Paragraph({ children:textRuns(text,opts), spacing:{after:(opts.after ?? 20)+spacingTwips(styleSettings.contentSpacing)}, alignment:opts.align }));
    const pWithRight = (leftText,rightText,opts={}) => {
      const size = opts.size || 17;
      const runs = textRuns(leftText,{...opts,size});
      if (rightText) {
        runs.push(new TextRun({text:"\t"}),...textRuns(rightText,{size:opts.rightSize || size,bold:opts.rightBold ?? !!opts.bold,italic:!!opts.rightItalic,color:opts.rightColor || styleSettings.textColor.slice(1)}));
      }
      children.push(new Paragraph({
        children:runs,
        ...(rightText?{tabStops:[{type:TabStopType.RIGHT,position:10506}]}:{}),
        spacing:{after:(opts.after ?? 20)+spacingTwips(styleSettings.contentSpacing)}
      }));
    };
    const bullet = (text,extraAfter=0) => children.push(new Paragraph({children:textRuns(text,{size:15}),bullet:{indent:230},spacing:{after:10+spacingTwips(styleSettings.contentSpacing)+extraAfter}}));
    children.push(new Paragraph({ alignment:AlignmentType.CENTER, children:[new TextRun({text:data.name.toUpperCase(),bold:true,size:Math.round(27*scale),font,color:styleSettings.headingColor.slice(1)})], spacing:{after:20} }));
    p(data.role,{align:AlignmentType.CENTER,size:18,after:60});
    const contactItems = [
      {icon:"☎",value:data.phone,href:`tel:${String(data.phone).replace(/[^\d+]/g,"")}`},
      {icon:"✉",value:data.email,href:`mailto:${data.email}`},
      {icon:"⌖",value:data.location}
    ].filter(item=>item.value);
    const contactRuns = contactItems.flatMap((item,index)=>{
      const valueRun = new TextRun({
        text:item.value,font,size:Math.round(16*scale),
        color:item.href?linkColor:styleSettings.textColor.slice(1),
        ...(item.href?{style:"Hyperlink"}:{})
      });
      return [
        ...(index?[new TextRun({text:"   "})]:[]),
        new TextRun({text:`${item.icon} `,font:"Segoe UI Symbol",size:Math.round(15*scale),color:"596575"}),
        item.href?new ExternalHyperlink({children:[valueRun],link:item.href}):valueRun
      ];
    });
    children.push(new Paragraph({children:contactRuns,alignment:AlignmentType.CENTER,spacing:{after:20}}));
    p([data.linkedin,data.github].filter(Boolean).join("   |   "),{align:AlignmentType.CENTER,size:15,after:40});
    addRule();
    resumeSections.forEach(section => {
      addSection(section.title);
      if (section.kind === "text") p(section.text,{size:17,after:35});
      if (section.kind === "skills") section.items.forEach(item=>p(`${item.title}: ${item.detail}`,{size:16,after:15}));
      if (section.kind === "education") section.items.forEach(item=>{
        pWithRight(`${item.degree}${item.detail?` (${item.detail})`:""}`,item.place,{bold:true,size:17,after:10});
        p(item.school,{italic:true,size:15,after:spacingTwips(styleSettings.entrySpacing)});
      });
      if (section.kind === "experience") section.items.forEach(item=>{
        pWithRight(item.title,item.date,{bold:true,size:17,after:10});
        const bullets=splitLines(item.bullets);
        p([item.company,item.place].filter(Boolean).join(" | "),{italic:true,size:15,after:bullets.length?15:15+spacingTwips(styleSettings.entrySpacing)});
        bullets.forEach((text,index)=>bullet(text,index===bullets.length-1?spacingTwips(styleSettings.entrySpacing):0));
      });
      if (section.kind === "projects") section.items.forEach(item=>{
        const bullets=splitLines(item.bullets);
        pWithRight(item.name,item.tools?`Tools and Technologies: ${item.tools}`:"",{bold:true,size:17,rightSize:13,rightBold:false,rightItalic:true,rightColor:"777777",after:10+(bullets.length?0:spacingTwips(styleSettings.entrySpacing))});
        bullets.forEach((text,index)=>bullet(text,index===bullets.length-1?spacingTwips(styleSettings.entrySpacing):0));
      });
      if (section.kind === "certifications") section.items.forEach(item=>pWithRight(item.title,item.date,{bold:true,size:16,after:12+spacingTwips(styleSettings.entrySpacing)}));
      if (section.kind === "bullets") section.items.forEach(text=>bullet(text));
    });
    const doc = new Document({sections:[{properties:{page:{size:{width:11906,height:16838},margin:{top:650,right:700,bottom:650,left:700}}},children}]});
    const blob = await Packer.toBlob(doc); saveAs(blob, `${safeName(data.name)}-resume.docx`);
  }
  function exportPdf() {
    const pdf = new jsPDF({unit:"mm",format:"a4"});
    const scale = styleSettings.fontSize / defaultStyle.fontSize;
    const pointToMm = points => points*25.4/72;
    const pdfFont = styleSettings.fontFamily === "Georgia" || styleSettings.fontFamily === "Times New Roman" ? "times" : "helvetica";
    const rgb = (hex) => {
      const value = hex.replace("#","");
      return [0,2,4].map(start=>parseInt(value.slice(start,start+2),16));
    };
    const textColor = rgb(styleSettings.textColor), headingColor = rgb(styleSettings.headingColor);
    const left=14, right=196, width=right-left; let y=13;
    const ensure = (h=5)=>{if(y+h>282){pdf.addPage();y=13;}};
    const drawWrappedText = (text,startX,maxX,size,{bold=false,italic=false,color,boldPrefix}={}) => {
      const fontStyle=bold?(italic?"bolditalic":"bold"):(italic?"italic":"normal");
      pdf.setFont(pdfFont,fontStyle);
      pdf.setFontSize(size*scale);
      const parts=getTextParts(text);
      if(!parts.some(part=>part.href)&&!boldPrefix){
        const lines=pdf.splitTextToSize(String(text||""),maxX-startX);
        lines.forEach(line=>{ensure(4*scale);pdf.setTextColor(...(color?rgb(color):textColor));pdf.text(line,startX,y);y+=3.6*scale;});
        pdf.setTextColor(...textColor);
        return lines.length;
      }
      const lineStart=startX;
      const lineHeight=3.6*scale;
      let x=lineStart, lineCount=1;
      let offset=0;
      const tokens=parts.flatMap(part=>part.text.split(/(\s+)/).filter(Boolean).map(value=>{
        const token={...part,text:value,bold:bold||!!boldPrefix&&offset<boldPrefix.length};
        offset+=value.length;
        return token;
      }));
      tokens.forEach(token=>{
        const isSpace=/^\s+$/.test(token.text);
        if(isSpace&&x===lineStart)return;
        pdf.setFont(pdfFont,token.bold?(italic?"bolditalic":"bold"):(italic?"italic":"normal"));
        const tokenWidth=pdf.getTextWidth(token.text);
        if(x+tokenWidth>maxX&&x>lineStart){
          y+=lineHeight;
          ensure(4*scale);
          x=lineStart;
          lineCount++;
          if(isSpace)return;
        }
        pdf.setTextColor(...(token.href?rgb(`#${linkColor}`):color?rgb(color):textColor));
        pdf.text(token.text,x,y);
        if(token.href)pdf.link(x,y-size*scale*.25,tokenWidth,size*scale*.45,{url:token.href});
        x+=tokenWidth;
      });
      y+=lineHeight;
      pdf.setTextColor(...textColor);
      return lineCount;
    };
    const wrap = (text, size=8.5, bold=false, indent=0, italic=false, options={}) => {
      drawWrappedText(text,left+indent,right,size,{bold,italic,...options});
      y+=pointToMm(styleSettings.contentSpacing);
    };
    const wrapRight = (leftText,rightText,opts={}) => {
      const size=opts.size||8.5, rightSize=opts.rightSize||size;
      const rightValue=String(rightText||"");
      pdf.setFont(pdfFont,opts.rightItalic?"italic":opts.rightBold?"bold":"normal");
      pdf.setFontSize(rightSize*scale);
      const rightParts=getTextParts(rightValue);
      const rightWidth=rightParts.reduce((total,part)=>total+pdf.getTextWidth(part.text),0);
      const leftWidth=rightValue?Math.max(width-rightWidth-3,width*.38):width;
      const firstLineY=y;
      drawWrappedText(leftText,left,left+leftWidth,size,{bold:!!opts.bold,italic:!!opts.italic,color:opts.leftColor});
      if(rightValue){
        pdf.setFont(pdfFont,opts.rightItalic?"italic":opts.rightBold?"bold":"normal");
        pdf.setFontSize(rightSize*scale);
        let x=right-rightWidth;
        rightParts.forEach(part=>{
          const partWidth=pdf.getTextWidth(part.text);
          pdf.setTextColor(...(part.href?rgb(`#${linkColor}`):opts.rightColor?rgb(opts.rightColor):textColor));
          pdf.text(part.text,x,firstLineY);
          if(part.href)pdf.link(x,firstLineY-rightSize*scale*.25,partWidth,rightSize*scale*.45,{url:part.href});
          x+=partWidth;
        });
        pdf.setTextColor(...textColor);
      }
      y+=pointToMm(styleSettings.contentSpacing);
    };
    const centeredText = (text,size) => {
      pdf.setFont(pdfFont,"normal");
      pdf.setFontSize(size*scale);
      const parts=getTextParts(text);
      const totalWidth=parts.reduce((total,part)=>total+pdf.getTextWidth(part.text),0);
      let x=105-totalWidth/2;
      parts.forEach(part=>{
        const partWidth=pdf.getTextWidth(part.text);
        pdf.setTextColor(...(part.href?rgb(`#${linkColor}`):textColor));
        pdf.text(part.text,x,y);
        if(part.href)pdf.link(x,y-size*scale*.25,partWidth,size*scale*.45,{url:part.href});
        x+=partWidth;
      });
      pdf.setTextColor(...textColor);
    };
    const drawContactIcon = (type,x) => {
      const iconColor=rgb("#596575");
      pdf.setDrawColor(...iconColor);
      pdf.setLineWidth(.18);
      if(type==="phone"){
        pdf.roundedRect(x+.5,y-1.75,1.15,2,.2,.2);
        pdf.line(x+.82,y-1.43,x+1.33,y-1.43);
        pdf.line(x+.82,y-.15,x+1.33,y-.15);
      }else if(type==="email"){
        pdf.rect(x+.1,y-1.35,2,1.35);
        pdf.line(x+.1,y-1.35,x+1.1,y-.63);
        pdf.line(x+2.1,y-1.35,x+1.1,y-.63);
      }else{
        pdf.circle(x+1.1,y-1.05,.72);
        pdf.circle(x+1.1,y-1.05,.18);
        pdf.line(x+.6,y-1.5,x+1.1,y-1.95);
        pdf.line(x+1.6,y-1.5,x+1.1,y-1.95);
      }
    };
    const centeredContactRow = (items) => {
      const separator="  ·  ", iconWidth=2.2, iconGap=.6;
      pdf.setFont(pdfFont,"normal");
      pdf.setFontSize(7.5*scale);
      const widths=items.map(item=>pdf.getTextWidth(item.value));
      const separatorWidth=pdf.getTextWidth(separator);
      const totalWidth=items.reduce((total,_item,index)=>total+iconWidth+iconGap+widths[index]+(index<items.length-1?separatorWidth:0),0);
      let x=105-totalWidth/2;
      items.forEach((item,index)=>{
        drawContactIcon(item.type,x);
        x+=iconWidth+iconGap;
        pdf.setTextColor(...(item.href?rgb(`#${linkColor}`):textColor));
        pdf.text(item.value,x,y);
        if(item.href)pdf.link(x,y-7.5*scale*.25,widths[index],7.5*scale*.45,{url:item.href});
        x+=widths[index];
        if(index<items.length-1){
          pdf.setTextColor(...textColor);
          pdf.text(separator,x,y);
          x+=separatorWidth;
        }
      });
      pdf.setTextColor(...textColor);
    };
    const heading = (s)=>{
      ensure(8*scale+pointToMm(styleSettings.headingSpacing));
      y+=2*scale;
      pdf.setFont(pdfFont,"bold");
      pdf.setFontSize(9*scale);
      pdf.setTextColor(...headingColor);
      pdf.text(s.toUpperCase(),left,y);
      y+=1.3*scale;
      pdf.setDrawColor(...headingColor);
      pdf.setLineWidth(.22);
      pdf.line(left,y,right,y);
      y+=2.5*scale+pointToMm(styleSettings.headingSpacing);
    };
    const addEntrySpacing = () => { y+=pointToMm(styleSettings.entrySpacing); };
    pdf.setFont(pdfFont,"bold");pdf.setFontSize(16*scale);pdf.setTextColor(...headingColor);pdf.text(String(data.name).toUpperCase(),105,y,{align:"center"});y+=5*scale;
    pdf.setFont(pdfFont,"normal");pdf.setTextColor(...textColor);pdf.setFontSize(9*scale);pdf.text(data.role,105,y,{align:"center"});y+=4*scale;
    centeredContactRow([
      ...(data.phone?[{type:"phone",value:data.phone,href:`tel:${String(data.phone).replace(/[^\d+]/g,"")}`}]:[]),
      ...(data.email?[{type:"email",value:data.email,href:`mailto:${data.email}`}]:[]),
      ...(data.location?[{type:"location",value:data.location}]:[])
    ]);y+=3.5*scale;
    centeredText([data.linkedin,data.github].filter(Boolean).join("  |  "),7.5);y+=4*scale;
    pdf.setDrawColor(...headingColor);pdf.line(left,y,right,y);y+=4*scale;
    resumeSections.forEach(section => {
      heading(section.title);
      if (section.kind === "text") wrap(section.text);
      if (section.kind === "skills") section.items.forEach(item=>wrap(`${item.title}: ${item.detail}`,8.2,false,0,false,{boldPrefix:`${item.title}:`}));
      if (section.kind === "education") section.items.forEach(item=>{
        wrapRight(`${item.degree}${item.detail?` (${item.detail})`:""}`,item.place,{bold:true,size:8.5});
        wrap(item.school,8,false,0,true);
        addEntrySpacing();
      });
      if (section.kind === "experience") section.items.forEach(item=>{
        wrapRight(item.title,item.date,{bold:true,size:8.5});
        wrap([item.company,item.place].filter(Boolean).join(" | "),8,true,0,false,{color:"#000000"});
        splitLines(item.bullets).forEach(text=>wrap(`• ${text}`,8,false,2));
        addEntrySpacing();
      });
      if (section.kind === "projects") section.items.forEach(item=>{
        wrapRight(item.name,item.tools?`Tools and Technologies: ${item.tools}`:"",{bold:true,size:8.5,leftColor:"#000000",rightSize:7.5,rightItalic:true,rightColor:"#777777"});
        splitLines(item.bullets).forEach(text=>wrap(`• ${text}`,8,false,2));
        addEntrySpacing();
      });
      if (section.kind === "certifications") section.items.forEach(item=>{
        wrapRight(item.title,item.date,{bold:true,size:8.2});
        addEntrySpacing();
      });
      if (section.kind === "bullets") section.items.forEach(text=>wrap(`• ${text}`,8));
    });
    pdf.save(`${safeName(data.name)}-resume.pdf`);
  }

  return <div className="app-shell">
    <header className="topbar"><div className="brand"><div className="brand-mark">R</div><div><strong>Classic Resume Builder</strong><small>Traditional, clean and recruiter-friendly</small></div></div><div className="top-actions"><button className="outline-btn" onClick={()=>setShowPreview(v=>!v)}><Eye size={16}/>{showPreview?"Hide preview":"Show preview"}</button><button className="export-btn" onClick={exportPdf}><FileType2 size={16}/> Download PDF</button><button className="export-btn docx" onClick={exportDocx}><FileText size={16}/> Download DOCX</button></div></header>
    <main className={`workspace ${showPreview?"":"no-preview"}`}>
      <section className="builder-panel"><div className="panel-title"><div><span className="eyebrow">RESUME CONTENT</span><h1>Build your resume</h1><p>Edit each section. Your preview updates instantly.</p></div><button className="reset-btn" onClick={()=>setData(clone(starter))}>Reset sample</button></div>
        <nav className="tabs">        {editorTabs.map(s=><button key={s} className={tab===s?"active":""} onClick={()=>setTab(s)}>{tabLabel(s)}</button>)}</nav>
        <div className="editor-body">{renderEditor()}</div>
        <div className="editor-footer"><span>Tip: Keep descriptions concise and use action verbs.</span><span>{tabLabel(tab)} section</span></div>
      </section>
      {showPreview && <aside className="preview-panel"><div className="preview-head"><div><span className="eyebrow">LIVE PREVIEW</span><h2>Classic format</h2></div><span className="paper-label">A4 · Single column</span></div><div className="paper-wrap">{preview}</div></aside>}
    </main>
    <footer className="footer">Your resume is processed locally in your browser. No account or upload required.</footer>
  </div>;
}

function safeName(name){return (name||"resume").toLowerCase().replace(/[^a-z0-9]+/g,"-").replace(/^-|-$/g,"")||"resume";}
function ResumePreview({data,styleSettings,sections}){
  const contactItems = [
    {key:"phone",value:data.phone,icon:Phone,href:`tel:${String(data.phone).replace(/[^\d+]/g,"")}`},
    {key:"email",value:data.email,icon:Mail,href:`mailto:${data.email}`},
    {key:"location",value:data.location,icon:MapPin}
  ].filter(item=>item.value);
  return <article className="resume-paper" style={{"--resume-font":styleSettings.fontFamily,"--resume-size":`${styleSettings.fontSize}px`,"--resume-text":styleSettings.textColor,"--resume-heading":styleSettings.headingColor,"--resume-heading-spacing":`${styleSettings.headingSpacing*4/3}px`,"--resume-content-spacing":`${styleSettings.contentSpacing*4/3}px`,"--resume-entry-spacing":`${styleSettings.entrySpacing*4/3}px`}}>
    <header className="resume-header"><h1>{data.name}</h1><div className="resume-role">{data.role}</div><div className="contact-line contact-details">{contactItems.map(({key,value,icon:Icon,href})=><span className="contact-item" key={key}><Icon className="contact-icon" aria-hidden="true" size={9}/>{href?<a href={href}>{value}</a>:<span>{value}</span>}</span>)}</div><div className="contact-line">{[data.linkedin,data.github].filter(Boolean).map((url,index)=><React.Fragment key={url}>{index>0&&"  ·  "}<LinkedText text={url}/></React.Fragment>)}</div></header>
    {sections.map(section=><ResumeSection key={section.id} title={section.title}>{renderSectionContent(section)}</ResumeSection>)}
  </article>;
}
function renderSectionContent(section) {
  if (section.kind==="text") return <p><LinkedText text={section.text}/></p>;
  if (section.kind==="skills") return section.items.map((item,index)=><p key={index}><b><LinkedText text={item.title}/></b>: <LinkedText text={item.detail}/></p>);
  if (section.kind==="education") return section.items.map((item,index)=><div className="resume-entry" key={index}><div className="entry-top education-heading"><b><LinkedText text={`${item.degree}${item.detail?` (${item.detail})`:""}`}/></b><span><LinkedText text={item.place}/></span></div><div className="entry-sub"><LinkedText text={item.school}/></div></div>);
  if (section.kind==="experience") return section.items.map((item,index)=><div className="resume-entry" key={index}><div className="entry-top work-heading"><b><LinkedText text={item.title}/></b><span className="entry-date"><LinkedText text={item.date}/></span></div><div className="entry-sub"><LinkedText text={[item.company,item.place].filter(Boolean).join(" | ")}/></div><ul>{splitLines(item.bullets).map((bullet,index)=><li key={index}><LinkedText text={bullet}/></li>)}</ul></div>);
  if (section.kind==="projects") return section.items.map((item,index)=><div className="resume-entry" key={index}><div className="entry-top project-heading"><b><LinkedText text={item.name}/></b>{item.tools&&<span className="project-tools"><LinkedText text={`Tools and Technologies: ${item.tools}`}/></span>}</div><ul>{splitLines(item.bullets).map((bullet,index)=><li key={index}><LinkedText text={bullet}/></li>)}</ul></div>);
  if (section.kind==="certifications") return section.items.map((item,index)=><div className="entry-top certification-entry" key={index}><b><LinkedText text={item.title}/></b><span className="entry-date"><LinkedText text={item.date}/></span></div>);
  return <ul>{section.items.map((item,index)=><li key={index}><LinkedText text={item}/></li>)}</ul>;
}
function ResumeSection({title,children}){return <section className="resume-section"><h2>{title}</h2>{children}</section>;}
createRoot(document.getElementById("root")).render(<App/>);