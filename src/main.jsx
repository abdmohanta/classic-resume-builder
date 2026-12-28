import React, { useState } from "react";
import { createRoot } from "react-dom/client";
import { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, BorderStyle, TabStopType, Table, TableRow, TableCell, WidthType } from "docx";
import { saveAs } from "file-saver";
import { jsPDF } from "jspdf";
import { Download, FileText, FileType2, Plus, Trash2, ChevronDown, ChevronUp, Eye, PencilLine } from "lucide-react";
import "./styles.css";

const starter = {
  name: "Your Name",
  role: "Java Developer",
  email: "you@example.com",
  phone: "+91 00000 00000",
  linkedin: "linkedin.com/in/yourprofile",
  github: "github.com/yourprofile",
  location: "City, State, India",
  summary: "Java developer with 4+ years of experience building reliable web applications. Skilled in backend development, REST APIs, databases and collaborative delivery.",
  skills: [
    { title: "Languages", detail: "Java (Proficient), Python, JavaScript, SQL" },
    { title: "Frameworks", detail: "Spring Boot, Spring MVC, Hibernate, React" },
    { title: "Tools / Platforms", detail: "Git, Maven, Docker, Jenkins, MySQL, PostgreSQL" },
    { title: "Soft Skills", detail: "Leadership, Problem Solving, Communication, Project Management" }
  ],
  education: [
    { school: "University / College Name", degree: "Bachelor of Technology – Computer Science", detail: "CGPA: 8.0", place: "City, State", date: "2020 – 2024" },
    { school: "Higher Secondary School", degree: "12th Standard", detail: "Percentage: 90%", place: "City, State", date: "2018 – 2020" }
  ],
  experience: [
    { company: "Company Name", place: "Remote / City", title: "Java Developer", date: "Jan 2023 – Present", bullets: ["Developed and maintained scalable backend services using Java and Spring Boot.", "Designed REST APIs and integrated relational databases to support business workflows.", "Collaborated with cross-functional teams to improve application quality and delivery."] },
    { company: "Previous Company", place: "City", title: "Software Developer", date: "Jun 2021 – Dec 2022", bullets: ["Worked on application features, bug fixes and code reviews.", "Improved performance and maintainability through reusable components."] }
  ],
  projects: [
    { name: "Employee Management System", bullets: ["Built a web application to manage employee records, roles and leave requests.", "Implemented REST APIs using Spring Boot and MySQL.", "Tech: Java, Spring Boot, Hibernate, MySQL, React."] },
    { name: "Task Tracking Application", bullets: ["Created a task tracking platform with status updates and user authentication.", "Tech: Java, Spring Boot, JavaScript, PostgreSQL."] }
  ],
  achievements: [
    "Recognized for consistent delivery and contribution to team goals.",
    "Completed professional development training in Java and backend engineering.",
    "Participated in coding contests and technical workshops."
  ],
  certifications: [
    "Java Programming Certification – [Issuing Organization]",
    "Spring Boot and REST API Development – [Issuing Organization]",
    "SQL / Database Fundamentals – [Issuing Organization]"
  ]
};

const defaultStyle = {
  fontFamily: "Arial",
  fontSize: 9,
  textColor: "#202734",
  headingColor: "#1e3b5c"
};

const clone = (v) => JSON.parse(JSON.stringify(v));
function App() {
  const [data, setData] = useState(starter);
  const [styleSettings, setStyleSettings] = useState(defaultStyle);
  const [tab, setTab] = useState("Personal");
  const [showPreview, setShowPreview] = useState(true);
  const update = (key, value) => setData(d => ({ ...d, [key]: value }));
  const updateNested = (section, index, field, value) => setData(d => ({ ...d, [section]: d[section].map((item, i) => i === index ? { ...item, [field]: value } : item) }));
  const addItem = (section, item) => update(section, [...data[section], item]);
  const removeItem = (section, index) => update(section, data[section].filter((_, i) => i !== index));

  const sections = ["Personal", "Skills", "Education", "Experience", "Projects", "Achievements", "Certifications", "Design"];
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
      <div className="color-controls">
        <label>Text color <span className="color-input"><input type="color" value={styleSettings.textColor} onChange={e=>setStyleSettings(s=>({...s,textColor:e.target.value}))}/>{styleSettings.textColor}</span></label>
        <label>Heading color <span className="color-input"><input type="color" value={styleSettings.headingColor} onChange={e=>setStyleSettings(s=>({...s,headingColor:e.target.value}))}/>{styleSettings.headingColor}</span></label>
      </div>
      <button className="add-btn reset-design" onClick={()=>setStyleSettings(defaultStyle)}>Reset design</button>
    </div>;
    if (tab === "Personal") return <div className="field-grid personal-fields">
      {[["name","Full name"],["role","Professional title"],["email","Email"],["phone","Phone"],["linkedin","LinkedIn"],["github","GitHub"],["location","Location"]].map(([k,l])=><label key={k}>{l}<input value={data[k]} onChange={e=>update(k,e.target.value)}/></label>)}
      <label className="wide">Professional summary<textarea rows="4" value={data.summary} onChange={e=>update("summary",e.target.value)}/></label>
    </div>;
    if (tab === "Skills") return renderListEditor("skills", [["title","Category"],["detail","Skills (comma separated)",true]], {title:"New category",detail:""});
    if (tab === "Education") return renderListEditor("education", [["school","Institution"],["degree","Degree / Course"],["detail","Grade / Detail"],["place","Location"],["date","Dates"]], {school:"Institution",degree:"Degree / Course",detail:"",place:"City",date:"Year – Year"});
    if (tab === "Experience") return renderListEditor("experience", [["company","Company"],["title","Job title"],["place","Location"],["date","Dates"],["bullets","Responsibilities (one per line)",true]], {company:"Company",title:"Job title",place:"Location",date:"Dates",bullets:["Describe your contribution."]});
    if (tab === "Projects") return renderListEditor("projects", [["name","Project name"],["bullets","Details (one per line)",true]], {name:"Project name",bullets:["Describe the project and your contribution."]});
    if (tab === "Achievements") return renderBulletEditor("achievements");
    if (tab === "Certifications") return renderBulletEditor("certifications");
  };

  const preview = <ResumePreview data={data} styleSettings={styleSettings}/>;

  async function exportDocx() {
    const children = [];
    const scale = styleSettings.fontSize / defaultStyle.fontSize;
    const font = styleSettings.fontFamily;
    const line = { style: BorderStyle.SINGLE, size: 5, color: "777777" };
    const addRule = () => children.push(new Paragraph({ text: "", border: { bottom: line }, spacing: { before: 30, after: 70 } }));
    const addSection = (heading) => {
      children.push(new Paragraph({ children:[new TextRun({text:heading.toUpperCase(),bold:true,size:Math.round(19*scale),font,color:styleSettings.headingColor.slice(1)})], spacing:{before:130,after:30}, border:{bottom:{...line,color:styleSettings.headingColor.slice(1)}} }));
    };
    const p = (text, opts={}) => children.push(new Paragraph({ children:[new TextRun({text:String(text || ""),font,size:Math.round((opts.size || 17)*scale),bold:!!opts.bold,italics:!!opts.italic,color:opts.color || styleSettings.textColor.slice(1)})], spacing:{after:opts.after ?? 20}, alignment:opts.align }));
    const bullet = (text) => children.push(new Paragraph({children:[new TextRun({text,font,size:Math.round(15*scale),color:styleSettings.textColor.slice(1)})],bullet:{indent:230},spacing:{after:10}}));
    children.push(new Paragraph({ alignment:AlignmentType.CENTER, children:[new TextRun({text:data.name.toUpperCase(),bold:true,size:Math.round(27*scale),font,color:styleSettings.headingColor.slice(1)})], spacing:{after:20} }));
    p(data.role,{align:AlignmentType.CENTER,size:18,after:60});
    p([data.email,data.phone,data.location].filter(Boolean).join("   |   "),{align:AlignmentType.CENTER,size:16,after:20});
    p([data.linkedin,data.github].filter(Boolean).join("   |   "),{align:AlignmentType.CENTER,size:15,after:40});
    addRule();
    if(data.summary){addSection("Professional Summary");p(data.summary,{size:17,after:35});}
    if(data.skills.length){addSection("Skills Summary");data.skills.forEach(x=>p(`${x.title}: ${x.detail}`,{size:16,after:15}));}
    if(data.education.length){addSection("Education");data.education.forEach(x=>{p(`${x.school}  |  ${x.place}`,{bold:true,size:17});p(`${x.degree}  |  ${x.detail}  |  ${x.date}`,{size:16});});}
    if(data.experience.length){addSection("Experience");data.experience.forEach(x=>{p(`${x.company}  |  ${x.place}`,{bold:true,size:17});p(`${x.title}  |  ${x.date}`,{italic:true,size:16});(Array.isArray(x.bullets)?x.bullets:String(x.bullets||"").split(/\r?\n/)).filter(Boolean).forEach(bullet);});}
    if(data.projects.length){addSection("Projects");data.projects.forEach(x=>{p(x.name,{bold:true,size:17});(Array.isArray(x.bullets)?x.bullets:String(x.bullets||"").split(/\r?\n/)).filter(Boolean).forEach(bullet);});}
    for(const [key,label] of [["achievements","Achievements"],["certifications","Certifications"]]) if(data[key].length){addSection(label);data[key].forEach(bullet);}
    const doc = new Document({sections:[{properties:{page:{size:{width:11906,height:16838},margin:{top:650,right:700,bottom:650,left:700}}},children}]});
    const blob = await Packer.toBlob(doc); saveAs(blob, `${safeName(data.name)}-resume.docx`);
  }
  function exportPdf() {
    const pdf = new jsPDF({unit:"mm",format:"a4"});
    const scale = styleSettings.fontSize / defaultStyle.fontSize;
    const pdfFont = styleSettings.fontFamily === "Georgia" || styleSettings.fontFamily === "Times New Roman" ? "times" : "helvetica";
    const rgb = (hex) => [1,3,5].map(start=>parseInt(hex.slice(start,start+2),16));
    const textColor = rgb(styleSettings.textColor), headingColor = rgb(styleSettings.headingColor);
    const left=14, right=196, width=right-left; let y=13;
    const ensure = (h=5)=>{if(y+h>282){pdf.addPage();y=13;}};
    const wrap = (text, size=8.5, bold=false, indent=0) => {
      pdf.setFont(pdfFont,bold?"bold":"normal"); pdf.setFontSize(size*scale); pdf.setTextColor(...textColor);
      const lines=pdf.splitTextToSize(String(text||""),width-indent);
      lines.forEach(line=>{ensure(4*scale);pdf.text(line,left+indent,y);y+=3.6*scale;});
    };
    const heading = (s)=>{ensure(8*scale);y+=2*scale;pdf.setFont(pdfFont,"bold");pdf.setFontSize(9*scale);pdf.setTextColor(...headingColor);pdf.text(s.toUpperCase(),left,y);y+=1.3*scale;pdf.setDrawColor(...headingColor);pdf.setLineWidth(.22);pdf.line(left,y,right,y);y+=4*scale;};
    pdf.setFont(pdfFont,"bold");pdf.setFontSize(16*scale);pdf.setTextColor(...headingColor);pdf.text(String(data.name).toUpperCase(),105,y,{align:"center"});y+=5*scale;
    pdf.setFont(pdfFont,"normal");pdf.setTextColor(...textColor);pdf.setFontSize(9*scale);pdf.text(data.role,105,y,{align:"center"});y+=4*scale;
    pdf.setFontSize(7.5*scale);pdf.text([data.email,data.phone,data.location].filter(Boolean).join("  |  "),105,y,{align:"center"});y+=3.5*scale;
    pdf.text([data.linkedin,data.github].filter(Boolean).join("  |  "),105,y,{align:"center"});y+=4*scale;
    pdf.setDrawColor(...headingColor);pdf.line(left,y,right,y);y+=4*scale;
    if(data.summary){heading("Professional Summary");wrap(data.summary);}
    if(data.skills.length){heading("Skills Summary");data.skills.forEach(x=>wrap(`${x.title}: ${x.detail}`,8.2));}
    if(data.education.length){heading("Education");data.education.forEach(x=>{wrap(`${x.school}  |  ${x.place}`,8.5,true);wrap(`${x.degree}  |  ${x.detail}  |  ${x.date}`,8);});}
    if(data.experience.length){heading("Experience");data.experience.forEach(x=>{wrap(`${x.company}  |  ${x.place}`,8.5,true);wrap(`${x.title}  |  ${x.date}`,8,false);(Array.isArray(x.bullets)?x.bullets:String(x.bullets||"").split(/\r?\n/)).filter(Boolean).forEach(b=>wrap(`• ${b}`,8, false,2));});}
    if(data.projects.length){heading("Projects");data.projects.forEach(x=>{wrap(x.name,8.5,true);(Array.isArray(x.bullets)?x.bullets:String(x.bullets||"").split(/\r?\n/)).filter(Boolean).forEach(b=>wrap(`• ${b}`,8,false,2));});}
    for(const [key,label] of [["achievements","Achievements"],["certifications","Certifications"]]) if(data[key].length){heading(label);data[key].forEach(x=>wrap(`• ${x}`,8));}
    pdf.save(`${safeName(data.name)}-resume.pdf`);
  }

  return <div className="app-shell">
    <header className="topbar"><div className="brand"><div className="brand-mark">R</div><div><strong>Classic Resume Builder</strong><small>Traditional, clean and recruiter-friendly</small></div></div><div className="top-actions"><button className="outline-btn" onClick={()=>setShowPreview(v=>!v)}><Eye size={16}/>{showPreview?"Hide preview":"Show preview"}</button><button className="export-btn" onClick={exportPdf}><FileType2 size={16}/> Download PDF</button><button className="export-btn docx" onClick={exportDocx}><FileText size={16}/> Download DOCX</button></div></header>
    <main className={`workspace ${showPreview?"":"no-preview"}`}>
      <section className="builder-panel"><div className="panel-title"><div><span className="eyebrow">RESUME CONTENT</span><h1>Build your resume</h1><p>Edit each section. Your preview updates instantly.</p></div><button className="reset-btn" onClick={()=>setData(clone(starter))}>Reset sample</button></div>
        <nav className="tabs">{sections.map(s=><button key={s} className={tab===s?"active":""} onClick={()=>setTab(s)}>{s}</button>)}</nav>
        <div className="editor-body">{renderEditor()}</div>
        <div className="editor-footer"><span>Tip: Keep descriptions concise and use action verbs.</span><span>{tab} section</span></div>
      </section>
      {showPreview && <aside className="preview-panel"><div className="preview-head"><div><span className="eyebrow">LIVE PREVIEW</span><h2>Classic format</h2></div><span className="paper-label">A4 · Single column</span></div><div className="paper-wrap">{preview}</div></aside>}
    </main>
    <footer className="footer">Your resume is processed locally in your browser. No account or upload required.</footer>
  </div>;
}

function safeName(name){return (name||"resume").toLowerCase().replace(/[^a-z0-9]+/g,"-").replace(/^-|-$/g,"")||"resume";}
function ResumePreview({data,styleSettings}){
  const list = (items, fn) => items.map((x,i)=><React.Fragment key={i}>{fn(x)}</React.Fragment>);
  return <article className="resume-paper" style={{"--resume-font":styleSettings.fontFamily,"--resume-size":`${styleSettings.fontSize}px`,"--resume-text":styleSettings.textColor,"--resume-heading":styleSettings.headingColor}}>
    <header className="resume-header"><h1>{data.name}</h1><div className="resume-role">{data.role}</div><div className="contact-line">{[data.email,data.phone,data.location].filter(Boolean).join("  ·  ")}</div><div className="contact-line">{[data.linkedin,data.github].filter(Boolean).join("  ·  ")}</div></header>
    {data.summary && <ResumeSection title="Professional Summary"><p>{data.summary}</p></ResumeSection>}
    {data.skills.length>0 && <ResumeSection title="Skills Summary">{list(data.skills,x=><p><b>{x.title}:</b> {x.detail}</p>)}</ResumeSection>}
    {data.education.length>0 && <ResumeSection title="Education">{list(data.education,x=><div className="resume-entry"><div className="entry-top"><b>{x.school}</b><span>{x.place}</span></div><div>{x.degree} · {x.detail}<span className="entry-date">{x.date}</span></div></div>)}</ResumeSection>}
    {data.experience.length>0 && <ResumeSection title="Experience">{list(data.experience,x=><div className="resume-entry"><div className="entry-top"><b>{x.company}</b><span>{x.place}</span></div><div className="entry-sub">{x.title}<span className="entry-date">{x.date}</span></div><ul>{(Array.isArray(x.bullets)?x.bullets:String(x.bullets||"").split("\n")).filter(Boolean).map((b,i)=><li key={i}>{b}</li>)}</ul></div>)}</ResumeSection>}
    {data.projects.length>0 && <ResumeSection title="Projects">{list(data.projects,x=><div className="resume-entry"><b>{x.name}</b><ul>{(Array.isArray(x.bullets)?x.bullets:String(x.bullets||"").split("\n")).filter(Boolean).map((b,i)=><li key={i}>{b}</li>)}</ul></div>)}</ResumeSection>}
    {data.achievements.length>0 && <ResumeSection title="Achievements"><ul>{data.achievements.map((x,i)=><li key={i}>{x}</li>)}</ul></ResumeSection>}
    {data.certifications.length>0 && <ResumeSection title="Certifications"><ul>{data.certifications.map((x,i)=><li key={i}>{x}</li>)}</ul></ResumeSection>}
  </article>;
}
function ResumeSection({title,children}){return <section className="resume-section"><h2>{title}</h2>{children}</section>;}
createRoot(document.getElementById("root")).render(<App/>);