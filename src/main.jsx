import React, { useRef, useState } from "react";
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

const defaultSectionOrder = ["summary", "skills", "education", "experience", "projects", "achievements", "certifications"];
const defaultSectionTitles = {
  summary: "Professional Summary",
  skills: "Skills Summary",
  education: "Education",
  experience: "Experience",
  projects: "Projects",
  achievements: "Achievements",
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
      case "certifications":
        if (data[id].length) section = { kind: "bullets", items: data[id] };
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

  const resumeSections = getResumeSections(data, sectionOrder, sectionTitles, customSections);
  const preview = <ResumePreview data={data} styleSettings={styleSettings} sections={resumeSections}/>;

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
    resumeSections.forEach(section => {
      addSection(section.title);
      if (section.kind === "text") p(section.text,{size:17,after:35});
      if (section.kind === "skills") section.items.forEach(item=>p(`${item.title}: ${item.detail}`,{size:16,after:15}));
      if (section.kind === "education") section.items.forEach(item=>{p(`${item.school}  |  ${item.place}`,{bold:true,size:17});p(`${item.degree}  |  ${item.detail}  |  ${item.date}`,{size:16});});
      if (section.kind === "experience") section.items.forEach(item=>{p(`${item.company}  |  ${item.place}`,{bold:true,size:17});p(`${item.title}  |  ${item.date}`,{italic:true,size:16});splitLines(item.bullets).forEach(bullet);});
      if (section.kind === "projects") section.items.forEach(item=>{p(item.name,{bold:true,size:17});splitLines(item.bullets).forEach(bullet);});
      if (section.kind === "bullets") section.items.forEach(bullet);
    });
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
    resumeSections.forEach(section => {
      heading(section.title);
      if (section.kind === "text") wrap(section.text);
      if (section.kind === "skills") section.items.forEach(item=>wrap(`${item.title}: ${item.detail}`,8.2));
      if (section.kind === "education") section.items.forEach(item=>{wrap(`${item.school}  |  ${item.place}`,8.5,true);wrap(`${item.degree}  |  ${item.detail}  |  ${item.date}`,8);});
      if (section.kind === "experience") section.items.forEach(item=>{wrap(`${item.company}  |  ${item.place}`,8.5,true);wrap(`${item.title}  |  ${item.date}`,8);splitLines(item.bullets).forEach(text=>wrap(`• ${text}`,8,false,2));});
      if (section.kind === "projects") section.items.forEach(item=>{wrap(item.name,8.5,true);splitLines(item.bullets).forEach(text=>wrap(`• ${text}`,8,false,2));});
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
  return <article className="resume-paper" style={{"--resume-font":styleSettings.fontFamily,"--resume-size":`${styleSettings.fontSize}px`,"--resume-text":styleSettings.textColor,"--resume-heading":styleSettings.headingColor}}>
    <header className="resume-header"><h1>{data.name}</h1><div className="resume-role">{data.role}</div><div className="contact-line">{[data.email,data.phone,data.location].filter(Boolean).join("  ·  ")}</div><div className="contact-line">{[data.linkedin,data.github].filter(Boolean).join("  ·  ")}</div></header>
    {sections.map(section=><ResumeSection key={section.id} title={section.title}>{renderSectionContent(section)}</ResumeSection>)}
  </article>;
}
function renderSectionContent(section) {
  if (section.kind==="text") return <p>{section.text}</p>;
  if (section.kind==="skills") return section.items.map((item,index)=><p key={index}><b>{item.title}:</b> {item.detail}</p>);
  if (section.kind==="education") return section.items.map((item,index)=><div className="resume-entry" key={index}><div className="entry-top"><b>{item.school}</b><span>{item.place}</span></div><div>{item.degree} · {item.detail}<span className="entry-date">{item.date}</span></div></div>);
  if (section.kind==="experience") return section.items.map((item,index)=><div className="resume-entry" key={index}><div className="entry-top"><b>{item.company}</b><span>{item.place}</span></div><div className="entry-sub">{item.title}<span className="entry-date">{item.date}</span></div><ul>{splitLines(item.bullets).map((bullet,index)=><li key={index}>{bullet}</li>)}</ul></div>);
  if (section.kind==="projects") return section.items.map((item,index)=><div className="resume-entry" key={index}><b>{item.name}</b><ul>{splitLines(item.bullets).map((bullet,index)=><li key={index}>{bullet}</li>)}</ul></div>);
  return <ul>{section.items.map((item,index)=><li key={index}>{item}</li>)}</ul>;
}
function ResumeSection({title,children}){return <section className="resume-section"><h2>{title}</h2>{children}</section>;}
createRoot(document.getElementById("root")).render(<App/>);