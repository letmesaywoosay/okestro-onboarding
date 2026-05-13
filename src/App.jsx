import React, { useState, useEffect, useMemo, useRef } from 'react';
import { initializeApp } from 'firebase/app';
import { 
  getFirestore, collection, doc, setDoc, updateDoc, deleteDoc, onSnapshot, query 
} from 'firebase/firestore';
import { 
  getAuth, signInWithCustomToken, signInAnonymously, onAuthStateChanged, signOut
} from 'firebase/auth';
import { 
  Users, CheckCircle, XCircle, AlertCircle, Search, Filter, ChevronRight,
  ClipboardList, Save, Loader2, Cloud, ArrowUpDown, ChevronUp, ChevronDown,
  Plus, Upload, Building, Mail, Calendar, MessageSquare, Settings, Trash2,
  FileDown, Shield, LayoutDashboard, Copy, Check, Link as LinkIcon, Eye,
  Sparkles, ArrowRight, ArrowLeft, Bot, BarChart2, PieChart, Printer, TrendingUp, LogOut,
  CornerDownRight, Pencil
} from 'lucide-react';

// 🛑 Firebase 설정
const firebaseConfig = {
  apiKey: "AIzaSyDw_S5Uhlo__nbgSJrVf9fd5UafN5ggo4Q",
  authDomain: "solutiontest-eac41.firebaseapp.com",
  projectId: "solutiontest-eac41",
  storageBucket: "solutiontest-eac41.firebasestorage.app",
  messagingSenderId: "583477518298",
  appId: "1:583477518298:web:680006e79fe2de3234aae3",
  measurementId: "G-5Z4L1VCPLR"
};

const app = initializeApp(firebaseConfig);
const auth = getAuth(app);
const db = getFirestore(app);

// 데이터베이스 구분을 위한 고유 앱 ID를 지정합니다. (자유롭게 영문 작성)
const appId = 'okestro-onboarding-real-v1'; 
const isExternalTab = false;

const App = () => {
  const [user, setUser] = useState(null);
  const [authLoading, setAuthLoading] = useState(true);
  const [candidates, setCandidates] = useState([]);
  const [loading, setLoading] = useState(true);
  const [uploading, setUploading] = useState(false);
  const [searchTerm, setSearchTerm] = useState("");
  const [filterStatus, setFilterStatus] = useState("전체");
  const [filterMonth, setFilterMonth] = useState("");
  const [selectedUser, setSelectedUser] = useState(null);
  const [saving, setSaving] = useState(false);
  
  // 🚀 삭제 권한용 비밀번호 State
  const [deletePassword, setDeletePassword] = useState("");
  const [deleteErrorMsg, setDeleteErrorMsg] = useState("");

  // 🚀 자동 저장용 State 및 Ref
  const autoSaveTimerRef = useRef(null);
  const [autoSaveStatus, setAutoSaveStatus] = useState(""); // "", "typing", "saving", "saved"
  const isModalOpeningRef = useRef(false);

  // 🚀 조직 및 리더 중앙 관리 State
  const [orgSettings, setOrgSettings] = useState({ divisions: [], teams: {}, subjects: [], leaders: { divisions: {}, teams: {} } });
  const [selectedRowIds, setSelectedRowIds] = useState([]);
  const [isDeleteModalOpen, setIsDeleteModalOpen] = useState(false);

  // 🚀 관리자 탭 전용 State
  const [localOrg, setLocalOrg] = useState(null);
  
  // 🚀 [신규] 조직도 직접 추가 모달 State
  const [isOrgModalOpen, setIsOrgModalOpen] = useState(false);
  const [orgModalType, setOrgModalType] = useState('company'); // 'company', 'division', 'team'
  const [orgModalForm, setOrgModalForm] = useState({
    company: '', division: '', team: '', leaderName: '', leaderEmail: ''
  });

  // 🚀 대상자 상세/수정 모달 전용 과목 상태
  const [modalSubjects, setModalSubjects] = useState([]);
  const [newSubj, setNewSubj] = useState("");

  // 🚀 조직명 수정 모드 State
  const [editingComp, setEditingComp] = useState(null);
  const [editCompInput, setEditCompInput] = useState("");
  const [editingDiv, setEditingDiv] = useState(null);
  const [editDivInput, setEditDivInput] = useState("");
  const [editingTeam, setEditingTeam] = useState(null);
  const [editTeamInput, setEditTeamInput] = useState("");

  const [xlsxLoaded, setXlsxLoaded] = useState(false);
  const [errorMsg, setErrorMsg] = useState("");
  const [toastMsg, setToastMsg] = useState("");

  // 네비게이션 State
  const [activeTab, setActiveTab] = useState("main"); 
  const [copiedTarget, setCopiedTarget] = useState(null);

  // AI 자동분류 State
  const [aiStep, setAiStep] = useState(1);
  const [aiSelectedDate, setAiSelectedDate] = useState("");
  const [aiEmails, setAiEmails] = useState({});
  const [aiDrafts, setAiDrafts] = useState({});
  const [isAiGenerating, setIsAiGenerating] = useState(false);

  // 보고서 생성 State
  const [reportMonth, setReportMonth] = useState("");
  const [isReportGenerated, setIsReportGenerated] = useState(false);
  const [isGeneratingReport, setIsGeneratingReport] = useState(false);

  const [tooltip, setTooltip] = useState({ show: false, x: 0, y: 0, content: "" });
  const fileInputRef = useRef(null);
  const settingsFileInputRef = useRef(null);
  const orgFileInputRef = useRef(null);
  const [orgUploading, setOrgUploading] = useState(false);
  const [sortConfig, setSortConfig] = useState({ key: 'id', direction: 'asc' });

  // 공유 전용 뷰 State
  const [sharedConfig, setSharedConfig] = useState(null);

  useEffect(() => {
    const params = new URLSearchParams(window.location.search);
    if (params.get('shared') === 'true') {
      setSharedConfig({
        div: params.get('div') || "",
        team: params.get('team') || "",
        date: params.get('date') || ""
      });
    }
  }, []);

  // 엑셀 및 이미지 캡처 라이브러리 로드
  useEffect(() => {
    if (!window.XLSX) {
      const script = document.createElement('script');
      script.src = 'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js';
      script.onload = () => setXlsxLoaded(true);
      script.onerror = () => setErrorMsg("엑셀 변환 라이브러리 로드에 실패했습니다.");
      document.body.appendChild(script);
    } else {
      setXlsxLoaded(true);
    }

    if (!window.html2canvas) {
      const canvasScript = document.createElement('script');
      canvasScript.src = 'https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js';
      document.body.appendChild(canvasScript);
    }
  }, []);

  useEffect(() => {
    if (isExternalTab) {
      setAuthLoading(false);
      return;
    }
    const initAuth = async () => {
      try {
        if (typeof __initial_auth_token !== 'undefined' && __initial_auth_token) {
          await signInWithCustomToken(auth, __initial_auth_token);
        } else {
          await signInAnonymously(auth);
        }
      } catch (err) {
        console.error("Auth Init Error:", err);
      }
    };
    initAuth();
    const unsubscribe = onAuthStateChanged(auth, (u) => {
      setUser(u);
      setAuthLoading(false);
    });
    return () => unsubscribe();
  }, []);

  useEffect(() => {
    if (isExternalTab || !user) return;
    setLoading(true);
    const candidatesRef = collection(db, 'artifacts', appId, 'public', 'data', 'candidates');
    const unsubCandidates = onSnapshot(query(candidatesRef), (snapshot) => {
      if (snapshot.empty) setCandidates([]);
      else setCandidates(snapshot.docs.map(d => ({ ...d.data(), docId: d.id })));
      setLoading(false);
    }, (error) => {
      console.error("Candidates fetch error:", error);
      setLoading(false);
    });

    const orgRef = doc(db, 'artifacts', appId, 'public', 'data', 'settings', 'org');
    const unsubOrg = onSnapshot(orgRef, (snap) => {
      if (snap.exists()) {
        const data = snap.data();
        if (!data.subjects) data.subjects = ['클라우드 기본 인프라', '오케스트로 핵심 솔루션', '사내 보안 및 컴플라이언스', '조직 문화 및 규정'];
        if (!data.leaders) data.leaders = { divisions: {}, teams: {} };
        
        if (!data.companies) data.companies = ['오케스트로', '오케스트로 클라우드', '오케스트로 AGI'];
        if (Array.isArray(data.divisions)) {
          const newDivs = { '오케스트로': data.divisions };
          data.companies.forEach(c => { if(c !== '오케스트로') newDivs[c] = []; });
          data.divisions = newDivs;
        }

        if (Array.isArray(data.teams)) {
          const newTeams = {};
          if (data.divisions && data.divisions['오케스트로'] && data.divisions['오케스트로'].length > 0) {
            data.divisions['오케스트로'].forEach(d => newTeams[d] = []);
            newTeams[data.divisions['오케스트로'][0]] = data.teams;
          }
          data.teams = newTeams;
        }

        setOrgSettings(data);
      } else {
        const initialOrg = {
          companies: ['오케스트로', '오케스트로 클라우드', '오케스트로 AGI'],
          divisions: {
            '오케스트로': ['경영전략본부', 'AI사업본부', '클라우드서비스본부', '클라우드기술본부', '영업부문'],
            '오케스트로 클라우드': [],
            '오케스트로 AGI': []
          },
          teams: {
            '경영전략본부': ['재무팀', '사업기획팀'],
            'AI사업본부': [],
            '클라우드서비스본부': ['클라리넷실'],
            '클라우드기술본부': ['데이터센터사업팀'],
            '영업부문': ['클라우드PS팀']
          },
          subjects: ['클라우드 기본 인프라', '오케스트로 핵심 솔루션', '사내 보안 및 컴플라이언스', '조직 문화 및 규정'],
          leaders: { divisions: {}, teams: {} }
        };
        setDoc(orgRef, initialOrg).catch(e => console.error("Set org error", e)); 
        setOrgSettings(initialOrg);
      }
    }, (error) => {
      console.error("Org settings fetch error:", error);
    });

    return () => { unsubCandidates(); unsubOrg(); };
  }, [user]);

  useEffect(() => {
    if (activeTab === 'admin' && orgSettings) {
      setLocalOrg(JSON.parse(JSON.stringify(orgSettings)));
    }
  }, [activeTab, orgSettings]);

  const handleMouseEnterTooltip = (e, content) => {
    const rect = e.currentTarget.getBoundingClientRect();
    setTooltip({ show: true, x: rect.left + (rect.width / 2), y: rect.top - 8, content });
  };
  const handleMouseLeaveTooltip = () => setTooltip(prev => ({ ...prev, show: false }));
  const handleScrollHideTooltip = () => { if (tooltip.show) setTooltip(prev => ({ ...prev, show: false })); };

  const getStats = (dataList) => ({
    total: dataList.length,
    passed: dataList.filter(c => c.finalStatus === "합격").length,
    failed: dataList.filter(c => c.finalStatus === "불합격").length,
    untested: dataList.filter(c => !c.finalStatus || c.finalStatus === "미응시").length,
  });

  const dashboardStatsData = useMemo(() => {
    if (!filterMonth) return candidates;
    return candidates.filter(c => c.historyDates && c.historyDates.includes(filterMonth));
  }, [candidates, filterMonth]);

  const mainStats = useMemo(() => getStats(dashboardStatsData), [dashboardStatsData]);

  const handleSelectAll = (e, currentData) => e.target.checked ? setSelectedRowIds(currentData.map(c => c.id)) : setSelectedRowIds([]);
  const handleSelectRow = (e, id) => { e.stopPropagation(); setSelectedRowIds(prev => prev.includes(id) ? prev.filter(rId => rId !== id) : [...prev, id]); };
  
  const executeDeleteSelected = async () => {
    if (deletePassword !== "0828") {
      setDeleteErrorMsg("비밀번호가 일치하지 않습니다.");
      return;
    }
    setSaving(true);
    try {
      await Promise.all(selectedRowIds.map(id => deleteDoc(doc(db, 'artifacts', appId, 'public', 'data', 'candidates', id.toString()))));
      setSelectedRowIds([]); 
      setIsDeleteModalOpen(false);
      setDeletePassword("");
      setDeleteErrorMsg("");
    } catch (err) {} finally { setSaving(false); }
  };

  const copyToClipboard = (text, targetName) => {
    if (!text) return;
    const textArea = document.createElement("textarea"); textArea.value = text; document.body.appendChild(textArea); textArea.select();
    try { document.execCommand('copy'); setCopiedTarget(targetName); setTimeout(() => setCopiedTarget(null), 2000); } catch (err) {}
    document.body.removeChild(textArea);
  };

  const handleDownloadData = () => {
    if (!window.XLSX) return setErrorMsg("엑셀 라이브러리를 불러오는 중입니다.");
    if (candidates.length === 0) {
      setToastMsg("백업할 대상자 데이터가 없습니다.");
      setTimeout(() => setToastMsg(""), 3000);
      return;
    }
    
    const dynamicSubjects = orgSettings.subjects || [];
    const headers = [
      "이름", "입사년월(YYYY-MM)", "이메일(아이디)", "회사", "본부", "팀", "본부장 이메일", "팀장 이메일", 
      "1차응시결과", "1차응시년월(YYYY-MM)", "2차응시결과", "2차응시년월(YYYY-MM)", "3차응시결과", "3차응시년월(YYYY-MM)", 
      "최종상태", "사유/비고", "아카데미 공유사항", "인사팀 공유사항",
      ...dynamicSubjects
    ];
    
    const ws_data = [headers];
    
    candidates.forEach(c => {
      const row = [
        c.name || "", c.hireDate || "", c.email || "", c.company || "",
        c.division || "", c.team || "", c.headEmail || "", c.leaderEmail || "",
        c.history?.[0] || "", c.historyDates?.[0] || "",
        c.history?.[1] || "", c.historyDates?.[1] || "",
        c.history?.[2] || "", c.historyDates?.[2] || "",
        c.finalStatus || "", c.reason || "", c.academyNotes || "", c.hrNotes || ""
      ];
      dynamicSubjects.forEach(sub => {
        row.push(c.scores?.[sub] !== undefined ? c.scores[sub] : "");
      });
      ws_data.push(row);
    });

    const ws = window.XLSX.utils.aoa_to_sheet(ws_data); 
    const wb = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(wb, ws, "대상자_전체데이터"); 
    
    const today = new Date();
    const dateStr = `${today.getFullYear()}${(today.getMonth()+1).toString().padStart(2, '0')}${today.getDate().toString().padStart(2, '0')}`;
    window.XLSX.writeFile(wb, `온보딩_데이터_전체백업_${dateStr}.xlsx`);
  };

  const handleDownloadTemplate = () => {
    if (!window.XLSX) return setErrorMsg("엑셀 라이브러리를 불러오는 중입니다.");
    const dynamicSubjects = orgSettings.subjects || [];
    const headers = [
      "이름", "입사년월(YYYY-MM)", "이메일(아이디)", "회사", "본부", "팀", "본부장 이메일", "팀장 이메일", 
      "1차응시결과", "1차응시년월(YYYY-MM)", "2차응시결과", "2차응시년월(YYYY-MM)", "3차응시결과", "3차응시년월(YYYY-MM)", 
      "최종상태", "사유/비고", "아카데미 공유사항", "인사팀 공유사항",
      ...dynamicSubjects
    ];
    
    const sampleRow = [
      "홍길동", "2025-10", "hong.gd", "오케스트로", "경영전략본부", "재무팀", "head@okestro.com", "leader@okestro.com", 
      "미응시", "2025-11", "합격", "2025-12", "", "", 
      "합격", "기본 샘플", "", ""
    ];
    dynamicSubjects.forEach(() => sampleRow.push("100"));

    const ws_data = [headers, sampleRow];
    const ws = window.XLSX.utils.aoa_to_sheet(ws_data); const wb = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(wb, ws, "대상자_업로드양식"); window.XLSX.writeFile(wb, "온보딩_테스트_대상자_표준양식.xlsx");
  };

  const handleFileUpload = (e) => {
    const file = e.target.files[0];
    if (!file) return;
    if (!xlsxLoaded) return setErrorMsg("엑셀 라이브러리를 불러오는 중입니다. 잠시 후 다시 시도해주세요.");
    setUploading(true); setErrorMsg("");
    const reader = new FileReader();
    reader.onload = async (event) => {
      try {
        const data = new Uint8Array(event.target.result);
        const workbook = window.XLSX.read(data, { type: 'array' });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        const rows = window.XLSX.utils.sheet_to_json(worksheet);

        let dataRows = [];
        let currentMaxId = candidates.length > 0 ? Math.max(...candidates.map(c => Number(c.id) || 0)) : 0;
        
        if (rows.length > 0 && rows[0]["이름"] === undefined && rows[0]["성명"] === undefined) throw new Error("표준 양식이 아닙니다.");
        
        for (let r of rows) {
          const name = r["이름"] || r["성명"];
          if (!name || String(name).trim() === "") continue; 
          currentMaxId += 1;
          let email = r["이메일"] || r["이메일(아이디)"] || "";
          if (email && !String(email).includes('@')) email = `${email}@okestro.com`;
          
          let extractedScores = {};
          (orgSettings.subjects || []).forEach(sub => {
            if (r[sub] !== undefined && r[sub] !== "") {
              extractedScores[sub] = String(r[sub]).trim();
            }
          });

          dataRows.push({
            id: currentMaxId, name: String(name).trim(),
            hireDate: String(r["입사년월(YYYY-MM)"] || r["입사년월"] || "").trim(),
            company: r["회사"] || r["회사(오케스트로/오케스트로 클라우드/오케스트로 AGI)"] || "",
            division: r["본부"] || r["소속본부"] || "", team: r["팀"] || r["소속팀"] || "",
            email: String(email).trim(),
            history: [r["1차응시결과"]||"", r["2차응시결과"]||"", r["3차응시결과"]||""],
            historyDates: [r["1차응시년월(YYYY-MM)"]||r["1차응시년월"]||"", r["2차응시년월(YYYY-MM)"]||r["2차응시년월"]||"", r["3차응시년월(YYYY-MM)"]||r["3차응시년월"]||""],
            finalStatus: r["최종상태"] || r["최종상태(합격/불합격/미응시/면제)"] || "",
            reason: r["사유/비고"] || "", academyNotes: r["아카데미 공유사항"] || "", hrNotes: r["인사팀 공유사항"] || "",
            headEmail: String(r["본부장 이메일"] || "").trim(),
            leaderEmail: String(r["팀장 이메일"] || "").trim(),
            scores: extractedScores
          });
        }
        await Promise.all(dataRows.map(item => setDoc(doc(db, 'artifacts', appId, 'public', 'data', 'candidates', item.id.toString()), item)));
        setToastMsg("엑셀 업로드(복원)가 완료되었습니다.");
        setTimeout(() => setToastMsg(""), 3000);
      } catch (err) { setErrorMsg(err.message || "오류가 발생했습니다."); } finally { setUploading(false); if (fileInputRef.current) fileInputRef.current.value = ""; }
    };
    reader.readAsArrayBuffer(file);
  };

  const handleDownloadOrgTemplate = () => {
    if (!window.XLSX) return setErrorMsg("엑셀 라이브러리를 불러오는 중입니다.");
    const headers = ["회사명", "본부명", "팀명", "본부장 이름", "본부장 이메일", "팀장 이름", "팀장 이메일"];
    const sampleRow1 = ["오케스트로", "경영전략본부", "재무팀", "홍길동", "head@okestro.com", "김철수", "leader@okestro.com"];
    const sampleRow2 = ["오케스트로", "경영전략본부", "인사팀", "", "", "이영희", "hr@okestro.com"];
    const sampleRow3 = ["오케스트로 클라우드", "클라우드사업본부", "", "박본부", "cloud@okestro.com", "", ""];
    
    const ws_data = [headers, sampleRow1, sampleRow2, sampleRow3];
    const ws = window.XLSX.utils.aoa_to_sheet(ws_data); 
    const wb = window.XLSX.utils.book_new();
    window.XLSX.utils.book_append_sheet(wb, ws, "조직도_일괄업로드양식"); 
    window.XLSX.writeFile(wb, "오케스트로_조직도_양식.xlsx");
  };

  const handleOrgFileUpload = (e) => {
    const file = e.target.files[0];
    if (!file) return;
    if (!xlsxLoaded) return setErrorMsg("엑셀 라이브러리를 불러오는 중입니다. 잠시 후 다시 시도해주세요.");
    setOrgUploading(true); 
    setErrorMsg("");
    
    const reader = new FileReader();
    reader.onload = async (event) => {
      try {
        const data = new Uint8Array(event.target.result);
        const workbook = window.XLSX.read(data, { type: 'array' });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        const rows = window.XLSX.utils.sheet_to_json(worksheet);

        if (rows.length > 0 && rows[0]["회사명"] === undefined) {
           throw new Error("표준 조직도 양식이 아닙니다. 양식을 먼저 다운로드해주세요.");
        }
        
        setLocalOrg(prev => {
          const next = JSON.parse(JSON.stringify(prev));
          if(!next.companies) next.companies = [];
          if(!next.divisions) next.divisions = {};
          if(!next.teams) next.teams = {};
          if(!next.leaders) next.leaders = { divisions: {}, teams: {} };

          for (let r of rows) {
            const comp = String(r["회사명"] || "").trim();
            const div = String(r["본부명"] || "").trim();
            const team = String(r["팀명"] || "").trim();
            
            if (comp && !next.companies.includes(comp)) next.companies.push(comp);
            
            if (comp && div) {
              if (!next.divisions[comp]) next.divisions[comp] = [];
              if (!next.divisions[comp].includes(div)) next.divisions[comp].push(div);
              
              const dName = String(r["본부장 이름"] || "").trim();
              const dEmail = String(r["본부장 이메일"] || "").trim();
              if (dName || dEmail) {
                if(!next.leaders.divisions[div]) next.leaders.divisions[div] = {name:'', email:''};
                if(dName) next.leaders.divisions[div].name = dName;
                if(dEmail) next.leaders.divisions[div].email = dEmail;
              }
            }

            if (div && team) {
              if (!next.teams[div]) next.teams[div] = [];
              if (!next.teams[div].includes(team)) next.teams[div].push(team);

              const tName = String(r["팀장 이름"] || "").trim();
              const tEmail = String(r["팀장 이메일"] || "").trim();
              if (tName || tEmail) {
                if(!next.leaders.teams[team]) next.leaders.teams[team] = {name:'', email:''};
                if(tName) next.leaders.teams[team].name = tName;
                if(tEmail) next.leaders.teams[team].email = tEmail;
              }
            }
          }
          return next;
        });
        
        setToastMsg("✅ 조직도 엑셀 병합이 완료되었습니다. [변경사항 전체 저장]을 눌러야 완전히 반영됩니다.");
        setTimeout(() => setToastMsg(""), 4000);
      } catch (err) { 
        setErrorMsg(err.message || "조직도 엑셀 업로드 중 오류가 발생했습니다."); 
      } finally { 
        setOrgUploading(false); 
        if (orgFileInputRef.current) orgFileInputRef.current.value = ""; 
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const handleAddNew = () => {
    isModalOpeningRef.current = true;
    const newId = candidates.length > 0 ? Math.max(...candidates.map(c => Number(c.id) || 0)) + 1 : 1;
    setSelectedUser({
      id: newId, isNew: true, name: "", hireDate: "", company: "", division: "", team: "", email: "",
      history: ["", "", ""], historyDates: ["", "", ""], finalStatus: "", reason: "", academyNotes: "", hrNotes: "",
      headEmail: "", leaderEmail: "", scores: {} 
    });
    setModalSubjects([...(orgSettings.subjects || [])]);
  };

  const handleUpdateLocal = (field, value) => {
    if (!selectedUser) return;
    
    if (field === 'company') {
      setSelectedUser(prev => ({ 
        ...prev, 
        company: value, 
        division: "", 
        team: "",
        headEmail: "",
        leaderEmail: ""
      }));
      return;
    }
    if (field === 'division') {
      const autoHeadEmail = orgSettings?.leaders?.divisions?.[value]?.email || "";
      setSelectedUser(prev => ({ 
        ...prev, 
        division: value, 
        headEmail: autoHeadEmail,
        team: "",
        leaderEmail: ""
      }));
      return;
    }
    if (field === 'team') {
      const autoLeaderEmail = orgSettings?.leaders?.teams?.[value]?.email || "";
      setSelectedUser(prev => ({ ...prev, team: value, leaderEmail: autoLeaderEmail }));
      return;
    }

    if (field.startsWith('history_')) {
      const index = parseInt(field.split('_')[1]);
      const newHistory = [...(selectedUser.history || ["", "", ""])];
      const newHistoryDates = [...(selectedUser.historyDates || ["", "", ""])];
      
      newHistory[index] = value;

      if (value === "") {
        for (let i = index + 1; i < 3; i++) {
          newHistory[i] = "";
          newHistoryDates[i] = "";
        }
      }

      let newFinalStatus = selectedUser.finalStatus;
      if (newHistory.includes("합격")) {
        newFinalStatus = "합격"; 
      } else {
        const lastResult = [...newHistory].reverse().find(r => r !== "");
        if (lastResult) {
          newFinalStatus = lastResult; 
        } else {
          if (newFinalStatus !== "면제") newFinalStatus = "";
        }
      }

      setSelectedUser(prev => ({ 
        ...prev, 
        history: newHistory,
        historyDates: newHistoryDates,
        finalStatus: newFinalStatus
      }));
    } else if (field.startsWith('historyDate_')) {
      const index = parseInt(field.split('_')[1]); 
      const newHistoryDates = [...(selectedUser.historyDates || ["", "", ""])]; 
      newHistoryDates[index] = value;
      setSelectedUser(prev => ({ ...prev, historyDates: newHistoryDates }));
    } else { 
      setSelectedUser(prev => ({ ...prev, [field]: value })); 
    }
  };

  const handleUpdateScore = (subject, value) => {
    if (!selectedUser) return;
    const currentScores = selectedUser.scores || {};
    setSelectedUser(prev => ({
      ...prev,
      scores: { ...currentScores, [subject]: value }
    }));
  };

  const handleCloseModal = async () => {
    if (autoSaveTimerRef.current) clearTimeout(autoSaveTimerRef.current);
    if (selectedUser && autoSaveStatus === 'typing') {
      setAutoSaveStatus("saving");
      try {
        const { isNew, ...dataToSave } = selectedUser;
        const userRef = doc(db, 'artifacts', appId, 'public', 'data', 'candidates', dataToSave.id.toString());
        if (isNew) await setDoc(userRef, dataToSave); else await updateDoc(userRef, dataToSave);
        const orgRef = doc(db, 'artifacts', appId, 'public', 'data', 'settings', 'org');
        await updateDoc(orgRef, { subjects: modalSubjects });
      } catch (err) {}
    }
    setSelectedUser(null);
    setAutoSaveStatus("");
  };

  useEffect(() => {
    if (!selectedUser) {
      setAutoSaveStatus("");
      return;
    }
    
    if (isModalOpeningRef.current) {
      isModalOpeningRef.current = false;
      return;
    }

    if (autoSaveTimerRef.current) clearTimeout(autoSaveTimerRef.current);
    setAutoSaveStatus("typing");

    autoSaveTimerRef.current = setTimeout(async () => {
      setAutoSaveStatus("saving");
      try {
        const { isNew, ...dataToSave } = selectedUser;
        const userRef = doc(db, 'artifacts', appId, 'public', 'data', 'candidates', dataToSave.id.toString());
        if (isNew) {
          await setDoc(userRef, dataToSave);
          setSelectedUser(prev => prev ? { ...prev, isNew: false } : null);
        } else {
          await updateDoc(userRef, dataToSave);
        }
        
        const orgRef = doc(db, 'artifacts', appId, 'public', 'data', 'settings', 'org');
        await updateDoc(orgRef, { subjects: modalSubjects });

        setAutoSaveStatus("saved");
      } catch (err) {
        console.error(err);
      }
    }, 800);

    return () => clearTimeout(autoSaveTimerRef.current);
  }, [selectedUser, modalSubjects, appId, db]);

  const handleExportSettings = () => {
    const dataStr = "data:text/json;charset=utf-8," + encodeURIComponent(JSON.stringify(orgSettings, null, 2));
    const downloadAnchorNode = document.createElement('a');
    downloadAnchorNode.setAttribute("href", dataStr);
    
    const today = new Date();
    const dateStr = `${today.getFullYear()}${(today.getMonth()+1).toString().padStart(2, '0')}${today.getDate().toString().padStart(2, '0')}`;
    
    downloadAnchorNode.setAttribute("download", `온보딩_환경설정_백업_${dateStr}.json`);
    document.body.appendChild(downloadAnchorNode);
    downloadAnchorNode.click();
    downloadAnchorNode.remove();
  };

  const handleImportSettings = (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = async (event) => {
      try {
        const json = JSON.parse(event.target.result);
        if (!json.divisions || !json.teams) throw new Error("유효하지 않은 설정 파일입니다.");
        
        setLocalOrg(json);
        await setDoc(doc(db, 'artifacts', appId, 'public', 'data', 'settings', 'org'), json);
        
        setToastMsg("✅ 환경 설정(조직도/과목)이 성공적으로 복원되었습니다.");
        setTimeout(() => setToastMsg(""), 4000);
      } catch (err) {
        setErrorMsg(err.message || "설정 파일 복원 중 오류가 발생했습니다.");
      } finally {
        if (settingsFileInputRef.current) settingsFileInputRef.current.value = "";
      }
    };
    reader.readAsText(file);
  };

  const saveAdminSettings = async () => {
    if (!localOrg) return;
    setSaving(true);
    try {
      await setDoc(doc(db, 'artifacts', appId, 'public', 'data', 'settings', 'org'), localOrg);
      setToastMsg("관리자 설정이 성공적으로 저장되었습니다.");
      setTimeout(() => setToastMsg(""), 3000);
    } catch (err) {
      setErrorMsg("설정 저장에 실패했습니다.");
    } finally {
      setSaving(false);
    }
  };

  const handleAdminUpdateLeader = (type, itemName, field, value) => {
    setLocalOrg(prev => {
      const next = JSON.parse(JSON.stringify(prev));
      if (!next.leaders) next.leaders = { divisions: {}, teams: {} };
      if (!next.leaders[type]) next.leaders[type] = {};
      if (!next.leaders[type][itemName]) next.leaders[type][itemName] = { name: '', email: '' };
      next.leaders[type][itemName][field] = value;
      return next;
    });
  };

  // 🚀 [조직개편] 조직도 직접 추가 모달 저장
  const handleOrgModalSave = () => {
    setLocalOrg(prev => {
      const next = JSON.parse(JSON.stringify(prev));
      if (!next.companies) next.companies = [];
      if (!next.divisions) next.divisions = {};
      if (!next.teams) next.teams = {};
      if (!next.leaders) next.leaders = { divisions: {}, teams: {} };

      if (orgModalType === 'company') {
        const comp = orgModalForm.company.trim();
        if (!comp) return prev;
        if (next.companies.includes(comp)) {
          setToastMsg(`'${comp}' 은(는) 이미 존재하는 회사입니다.`);
          setTimeout(() => setToastMsg(""), 3000);
          return prev;
        }
        next.companies.push(comp);
      }
      else if (orgModalType === 'division') {
        const comp = orgModalForm.company;
        const div = orgModalForm.division.trim();
        if (!comp || !div) {
           setToastMsg("소속 회사와 본부명을 모두 입력해주세요.");
           setTimeout(() => setToastMsg(""), 3000);
           return prev;
        }

        const allDivs = Object.values(next.divisions || {}).flat();
        if (allDivs.includes(div)) {
          setToastMsg(`'${div}' 은(는) 이미 존재하는 본부입니다.`);
          setTimeout(() => setToastMsg(""), 3000);
          return prev;
        }

        if (!next.divisions[comp]) next.divisions[comp] = [];
        next.divisions[comp].push(div);

        if (orgModalForm.leaderName || orgModalForm.leaderEmail) {
          if(!next.leaders.divisions[div]) next.leaders.divisions[div] = {name:'', email:''};
          next.leaders.divisions[div].name = orgModalForm.leaderName.trim();
          next.leaders.divisions[div].email = orgModalForm.leaderEmail.trim();
        }
      }
      else if (orgModalType === 'team') {
        const div = orgModalForm.division;
        const team = orgModalForm.team.trim();
        if (!div || !team) {
           setToastMsg("소속 본부와 팀명을 모두 입력해주세요.");
           setTimeout(() => setToastMsg(""), 3000);
           return prev;
        }

        const allTeams = Object.values(next.teams || {}).flat();
        if (allTeams.includes(team)) {
          setToastMsg(`'${team}' 은(는) 이미 존재하는 팀입니다.`);
          setTimeout(() => setToastMsg(""), 3000);
          return prev;
        }

        if (!next.teams[div]) next.teams[div] = [];
        next.teams[div].push(team);

        if (orgModalForm.leaderName || orgModalForm.leaderEmail) {
          if(!next.leaders.teams[team]) next.leaders.teams[team] = {name:'', email:''};
          next.leaders.teams[team].name = orgModalForm.leaderName.trim();
          next.leaders.teams[team].email = orgModalForm.leaderEmail.trim();
        }
      }

      setToastMsg("✅ 조직이 추가되었습니다. [변경사항 전체 저장]을 눌러야 완전히 반영됩니다.");
      setTimeout(() => setToastMsg(""), 3000);
      setIsOrgModalOpen(false);
      setOrgModalForm({ company: '', division: '', team: '', leaderName: '', leaderEmail: '' });
      return next;
    });
  };

  const handleMoveTeam = (teamName, oldDiv, newDiv) => {
    if (oldDiv === newDiv) return;
    setLocalOrg(p => {
      const next = { ...p, teams: { ...(p.teams || {}) } };
      if (next.teams[oldDiv]) {
        next.teams[oldDiv] = next.teams[oldDiv].filter(t => t !== teamName);
      }
      if (!next.teams[newDiv]) next.teams[newDiv] = [];
      if (!next.teams[newDiv].includes(teamName)) {
        next.teams[newDiv].push(teamName);
      }
      return next;
    });
    setToastMsg(`'${teamName}' 팀이 [${newDiv}] 소속으로 변경되었습니다. (저장 버튼을 눌러야 반영됩니다)`);
    setTimeout(() => setToastMsg(""), 4000);
  };

  const handleEditCompSave = (oldComp) => {
    const newComp = editCompInput.trim();
    if(!newComp || oldComp === newComp) { setEditingComp(null); return; }
    
    if ((localOrg.companies || []).includes(newComp)) {
      setToastMsg(`'${newComp}' 은(는) 이미 존재하는 회사 이름입니다.`);
      setTimeout(() => setToastMsg(""), 3000);
      setEditingComp(null);
      return;
    }

    setLocalOrg(p => {
      const next = {...p, companies: [...p.companies], divisions: {...p.divisions}};
      next.companies = next.companies.map(c => c === oldComp ? newComp : c);
      if (next.divisions[oldComp] !== undefined) {
        next.divisions[newComp] = next.divisions[oldComp];
        delete next.divisions[oldComp];
      }
      return next;
    });
    setEditingComp(null);
  };

  const handleEditDivSave = (comp, oldDiv) => {
    const newDiv = editDivInput.trim();
    if(!newDiv || oldDiv === newDiv) { setEditingDiv(null); return; }
    
    const allDivs = Object.values(localOrg.divisions || {}).flat();
    if (allDivs.includes(newDiv)) {
      setToastMsg(`'${newDiv}' 은(는) 이미 존재하는 본부 이름입니다.`);
      setTimeout(() => setToastMsg(""), 3000);
      setEditingDiv(null);
      return;
    }

    setLocalOrg(p => {
      const next = {...p, divisions: {...p.divisions}, teams: {...p.teams}, leaders: {...p.leaders, divisions: {...(p.leaders?.divisions || {})}}};
      if (next.divisions[comp]) {
        next.divisions[comp] = next.divisions[comp].map(d => d === oldDiv ? newDiv : d);
      }
      if (next.teams[oldDiv] !== undefined) {
        next.teams[newDiv] = next.teams[oldDiv];
        delete next.teams[oldDiv];
      }
      if (next.leaders.divisions[oldDiv] !== undefined) {
        next.leaders.divisions[newDiv] = next.leaders.divisions[oldDiv];
        delete next.leaders.divisions[oldDiv];
      }
      return next;
    });
    setEditingDiv(null);
  };

  const handleEditTeamSave = (div, oldTeam) => {
    const newTeam = editTeamInput.trim();
    if(!newTeam || oldTeam === newTeam) { setEditingTeam(null); return; }
    
    const allTeams = Object.values(localOrg.teams || {}).flat();
    if (allTeams.includes(newTeam)) {
      setToastMsg(`'${newTeam}' 은(는) 이미 존재하는 팀 이름입니다.`);
      setTimeout(() => setToastMsg(""), 3000);
      setEditingTeam(null);
      return;
    }

    setLocalOrg(p => {
      const next = {...p, teams: {...p.teams}, leaders: {...p.leaders, teams: {...(p.leaders?.teams || {})}}};
      if (next.teams[div]) {
        next.teams[div] = next.teams[div].map(t => t === oldTeam ? newTeam : t);
      }
      if (next.leaders.teams[oldTeam] !== undefined) {
        next.leaders.teams[newTeam] = next.leaders.teams[oldTeam];
        delete next.leaders.teams[oldTeam];
      }
      return next;
    });
    setEditingTeam(null);
  };

  const requestSort = (key) => {
    let direction = 'asc';
    if (sortConfig.key === key && sortConfig.direction === 'asc') direction = 'desc';
    setSortConfig({ key, direction });
  };
  const getSortIcon = (key) => {
    if (sortConfig.key !== key) return <ArrowUpDown size={14} className="text-slate-300" />;
    return sortConfig.direction === 'asc' ? <ChevronUp size={14} /> : <ChevronDown size={14} />;
  };

  const processedData = useMemo(() => {
    let result = candidates.filter(c => {
      const name = c.name || ""; const div = c.division || ""; const email = c.email || "";
      const matchSearch = name.includes(searchTerm) || div.includes(searchTerm) || email.includes(searchTerm);
      const matchStatus = filterStatus === "전체" || c.finalStatus === filterStatus;
      const matchMonth = !filterMonth || (c.historyDates && c.historyDates.includes(filterMonth)); 
      
      return matchSearch && matchStatus && matchMonth;
    });
    result.sort((a, b) => {
      let aVal = a[sortConfig.key] || ""; let bVal = b[sortConfig.key] || "";
      if (typeof aVal === 'string') { aVal = aVal.toLowerCase(); bVal = bVal.toLowerCase(); }
      if (aVal < bVal) return sortConfig.direction === 'asc' ? -1 : 1;
      if (aVal > bVal) return sortConfig.direction === 'asc' ? 1 : -1;
      return 0;
    });
    return result;
  }, [candidates, searchTerm, filterStatus, filterMonth, sortConfig]);

  const sharedViewData = useMemo(() => {
    if (!sharedConfig) return [];
    return candidates.filter(c => {
      const matchDiv = !sharedConfig.div || c.division === sharedConfig.div;
      const matchTeam = !sharedConfig.team || c.team === sharedConfig.team;
      const matchDate = !sharedConfig.date || (c.historyDates && c.historyDates.includes(sharedConfig.date));
      return matchDiv && matchTeam && matchDate;
    });
  }, [candidates, sharedConfig]);
  
  const sharedViewStats = useMemo(() => {
    if (!sharedConfig) return { total: 0, passed: 0, failed: 0, untested: 0 };
    return getStats(sharedViewData);
  }, [sharedViewData, sharedConfig]);

  const getScoreForDate = (candidate, targetDate) => {
    if (!targetDate || !candidate.historyDates) return "-";
    const idx = candidate.historyDates.indexOf(targetDate);
    return idx !== -1 ? (candidate.history[idx] || "기록없음") : "-";
  };

  const aiGroupedData = useMemo(() => {
    if (!aiSelectedDate) return {};
    const filtered = candidates.filter(c => c.historyDates && c.historyDates.includes(aiSelectedDate));
    const groups = {};
    filtered.forEach(c => {
      const div = c.division || '소속없음';
      const t = c.team || '팀없음';
      const key = `${div}|||${t}`;
      if (!groups[key]) groups[key] = [];
      groups[key].push(c);
    });
    return groups;
  }, [candidates, aiSelectedDate]);

  useEffect(() => {
    const defaultEmails = {};
    Object.entries(aiGroupedData).forEach(([key, members]) => {
      const [div, team] = key.split('|||');
      
      const centralHeadEmail = orgSettings?.leaders?.divisions?.[div]?.email;
      const centralLeaderEmail = orgSettings?.leaders?.teams?.[team]?.email;
      
      const fallbackHead = members.find(m => m.headEmail)?.headEmail || "";
      const fallbackLeader = members.find(m => m.leaderEmail)?.leaderEmail || "";
      
      defaultEmails[key] = { 
        head: centralHeadEmail || fallbackHead, 
        leader: centralLeaderEmail || fallbackLeader 
      };
    });
    setAiEmails(defaultEmails);
  }, [aiSelectedDate, aiGroupedData, orgSettings]);

  const handleGenerateAiDrafts = () => {
    setIsAiGenerating(true);
    setTimeout(() => {
      const newDrafts = {};
      Object.entries(aiGroupedData).forEach(([key, members]) => {
        const [div, team] = key.split('|||');
        const emails = aiEmails[key] || { head: '', leader: '' };
        const divText = div !== '소속없음' ? div : '';
        const teamText = team !== '팀없음' ? team : '';
        const deptName = `${divText} ${teamText}`.trim();

        let toList = [];
        let ccList = ["academy@okestro.com"]; 

        if (emails.leader) {
          toList.push(emails.leader);
          if (emails.head) ccList.unshift(emails.head); 
        } else if (emails.head) {
          toList.push(emails.head);
        } else {
          toList.push("[수신자 입력필요]");
        }

        const toStr = toList.join(", ");
        const ccStr = ccList.join(", ");
        
        const monthStr = aiSelectedDate ? parseInt(aiSelectedDate.split('-')[1], 10) + '월' : '';
        const subject = `[${monthStr}] OKESTRO Solution Test 시험 결과`;

        let body = `안녕하세요 오케스트로 아카데미입니다.\n\n${deptName} 신규 입사자분들의 온보딩 솔루션 테스트 결과를 안내해 드립니다.\n해당 결과는 직책자분들의 원활한 수습 평가를 위해 공유해 드리고 있습니다.\n\n`;
        body += `■ 응시 내역 요약\n`;
        members.forEach(m => {
          const result = getScoreForDate(m, aiSelectedDate);
          
          const validSubjects = orgSettings.subjects || [];
          const userScores = m.scores || {};
          let totalScore = 0;
          let hasValidScore = false;

          validSubjects.forEach(sub => {
            const val = userScores[sub];
            if (val !== "" && val !== null && val !== undefined) {
              const num = Number(val);
              if (!isNaN(num)) {
                totalScore += num;
                hasValidScore = true;
              }
            }
          });

          const displayScore = hasValidScore ? totalScore : "   ";
          body += `- ${m.name} 님 : ${result} / 점수 [ ${displayScore} ] 점\n`;
        });
        body += `\n불합격 또는 미응시자의 경우 재응시가 필요하며, 관련 일정은 아카데미에서 개별 안내될 예정입니다.\n궁금하신 점이 있으시면 언제든 문의해 주시기 바랍니다.\n\n감사합니다.`;

        newDrafts[key] = { to: toStr, cc: ccStr, subject, body };
      });
      setAiDrafts(newDrafts);
      setAiStep(3);
      setIsAiGenerating(false);
    }, 1500);
  };

  const handleGenerateReport = () => {
    if(!reportMonth) return;
    setIsGeneratingReport(true);
    setIsReportGenerated(false);
    setTimeout(() => {
      setIsReportGenerated(true);
      setIsGeneratingReport(false);
    }, 1200);
  };

  const reportData = useMemo(() => {
    if (!reportMonth || !isReportGenerated) return null;
    
    const filtered = candidates.filter(c => c.historyDates && c.historyDates.includes(reportMonth));
    const attemptStats = [
      { attempt: 1, pass: 0, fail: 0, none: 0, total: 0 },
      { attempt: 2, pass: 0, fail: 0, none: 0, total: 0 },
      { attempt: 3, pass: 0, fail: 0, none: 0, total: 0 },
    ];
    const orgStats = {};
    
    filtered.forEach(c => {
      c.historyDates.forEach((date, i) => {
        if (date === reportMonth && i < 3) {
          attemptStats[i].total++;
          if (c.history[i] === "합격") attemptStats[i].pass++;
          else if (c.history[i] === "불합격") attemptStats[i].fail++;
          else attemptStats[i].none++;
        }
      });
      
      const div = c.division || '소속없음';
      const team = c.team || '팀없음';
      const result = getScoreForDate(c, reportMonth);
      
      if (!orgStats[div]) orgStats[div] = { total: 0, pass: 0, fail: 0, none: 0, teams: {} };
      orgStats[div].total++;
      if (result === '합격') orgStats[div].pass++;
      else if (result === '불합격') orgStats[div].fail++;
      else orgStats[div].none++;
      
      if (!orgStats[div].teams[team]) orgStats[div].teams[team] = { total: 0, pass: 0, fail: 0, none: 0 };
      orgStats[div].teams[team].total++;
      if (result === '합격') orgStats[div].teams[team].pass++;
      else if (result === '불합격') orgStats[div].teams[team].fail++;
      else orgStats[div].teams[team].none++;
    });

    const overallPassRate = filtered.length > 0 ? Math.round((attemptStats.reduce((sum, a) => sum + a.pass, 0) / attemptStats.reduce((sum, a) => sum + (a.pass+a.fail), 1)) * 100) || 75 : 75;
    const mockSubjects = [
      { name: "클라우드 기본 인프라", score: Math.min(100, overallPassRate + 8) },
      { name: "오케스트로 핵심 솔루션", score: Math.max(0, overallPassRate - 5) },
      { name: "사내 보안 및 컴플라이언스", score: Math.min(100, overallPassRate + 12) },
      { name: "조직 문화 및 규정", score: Math.min(100, overallPassRate + 4) }
    ];

    return { total: filtered.length, attemptStats, orgStats, mockSubjects };
  }, [candidates, reportMonth, isReportGenerated]);

  const handleSavePNG = () => {
    if (!window.html2canvas) {
      setToastMsg("이미지 라이브러리를 불러오는 중입니다. 잠시 후 다시 시도해주세요.");
      setTimeout(() => setToastMsg(""), 3000);
      return;
    }
    const element = document.getElementById('report-container');
    if (!element) return;
    
    setToastMsg("이미지 파일을 생성 중입니다. 잠시만 기다려주세요...");
    
    window.html2canvas(element, { scale: 2, useCORS: true, backgroundColor: '#ffffff' }).then(canvas => {
      const imgData = canvas.toDataURL('image/png');
      const link = document.createElement('a');
      link.download = `${reportMonth}_온보딩_결과_보고서.png`;
      link.href = imgData;
      link.click();
      setToastMsg("✅ PNG 이미지 저장이 완료되었습니다.");
      setTimeout(() => setToastMsg(""), 3000);
    }).catch(err => {
      setToastMsg("❌ 이미지 생성 중 오류가 발생했습니다.");
      setTimeout(() => setToastMsg(""), 3000);
    });
  };

  if (authLoading) {
    return (
      <div className="h-screen flex flex-col items-center justify-center bg-slate-50">
        <Loader2 className="animate-spin text-blue-600 mb-4" size={48} />
        <p className="text-slate-500 font-bold text-sm">인증 정보를 확인하는 중입니다...</p>
      </div>
    );
  }

  if (isExternalTab) {
    return (
      <div className="min-h-screen flex items-center justify-center bg-slate-50 p-4">
        <div className="bg-white p-8 rounded-3xl shadow-xl border border-slate-200 max-w-lg text-center animate-in fade-in zoom-in duration-300">
          <div className="w-16 h-16 bg-red-50 text-red-500 rounded-full flex items-center justify-center mx-auto mb-4">
            <AlertCircle size={32} />
          </div>
          <h2 className="text-xl font-black text-slate-800 mb-3">미리보기 환경 외부 접근 제한</h2>
          <p className="text-sm text-slate-600 mb-6 leading-relaxed">
            현재 사용 중이신 <strong>AI 샌드박스 미리보기 환경</strong>에서는 보안상 복사된 링크를 새 창(외부 탭)으로 열 때 클라우드 DB 인증 정보가 전달되지 않습니다.<br/><br/>
            <span className="text-xs text-slate-400">※ 이 현상은 샌드박스 환경의 제약이며, 추후 실제 시스템에 코드를 반영하실 때는 링크 공유 기능이 정상적으로 작동합니다.</span>
          </p>
          <div className="bg-slate-50 border border-slate-100 p-4 rounded-xl text-left text-sm text-slate-600 font-medium shadow-sm">
            💡 <strong>현재 환경에서의 테스트 방법:</strong><br/>
            원래 작업하시던 브라우저 창으로 돌아가셔서 <br/>
            <strong className="text-blue-600"> [ 👁️ 뷰어 테스트 ] </strong> 버튼을 클릭하시면, 다른 부서장님들께 링크가 어떻게 보이는지 동일하게 테스트해 보실 수 있습니다.
          </div>
        </div>
      </div>
    );
  }

  if (loading) {
    return (
      <div className="h-screen flex items-center justify-center bg-slate-50">
        <Loader2 className="animate-spin text-blue-600" size={48} />
      </div>
    );
  }

  // =========================================================
  // 🟢 URL 파라미터가 있는 경우 : 열람 전용 공유 뷰 렌더링
  // =========================================================
  if (sharedConfig) {
    return (
      <div className="min-h-screen bg-slate-50 text-slate-900 font-sans pb-12">
        {tooltip.show && (
          <div className="fixed z-[100] px-3 py-2 bg-slate-800 text-white text-xs font-medium rounded-lg shadow-xl pointer-events-none transform -translate-x-1/2 -translate-y-full whitespace-pre-wrap max-w-[250px] leading-relaxed animate-in fade-in duration-75" style={{ left: tooltip.x, top: tooltip.y }}>
            {tooltip.content}<div className="absolute top-full left-1/2 -translate-x-1/2 border-4 border-transparent border-t-slate-800"></div>
          </div>
        )}
        
        <nav className="bg-slate-800 border-b border-slate-700 sticky top-0 z-30 shadow-md">
          <div className="max-w-7xl mx-auto px-4 h-16 flex items-center justify-between">
            <div className="flex items-center gap-3">
              <div className="bg-white/20 p-2 rounded-lg"><Eye className="text-white" size={20} /></div>
              <div>
                <h1 className="font-bold text-white leading-none">조직별 온보딩 테스트 현황</h1>
                <span className="text-[10px] text-slate-300 uppercase tracking-wider font-bold">열람 전용 대시보드</span>
              </div>
            </div>
            <div className="flex items-center gap-4 text-right">
              <div className="hidden md:block text-xs font-bold text-slate-300 bg-slate-700 px-3 py-1.5 rounded-lg border border-slate-600">
                {sharedConfig.div || "전체 본부"} {sharedConfig.team && `> ${sharedConfig.team}`} {sharedConfig.date && `(${sharedConfig.date} 응시)`}
              </div>
              <button 
                onClick={() => setSharedConfig(null)}
                className="flex items-center gap-2 bg-blue-600 hover:bg-blue-500 text-white px-4 py-2 rounded-xl text-sm font-bold transition-all shadow-lg"
              >
                <LayoutDashboard size={16} /> 관리자 화면으로 복귀
              </button>
            </div>
          </div>
        </nav>

        <div className="max-w-7xl mx-auto px-4 mt-8 space-y-6 animate-in fade-in zoom-in-95 duration-300">
          <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
            {[
              { label: "대상 인원", val: sharedViewStats.total, icon: Users, color: "blue" },
              { label: "합격", val: sharedViewStats.passed, icon: CheckCircle, color: "green" },
              { label: "불합격/재응시", val: sharedViewStats.failed, icon: XCircle, color: "red" },
              { label: "미응시", val: sharedViewStats.untested, icon: AlertCircle, color: "amber" },
            ].map((item, i) => (
              <div key={i} className="bg-white p-5 rounded-2xl border border-slate-200 shadow-sm flex items-center gap-4 hover:shadow-md transition-shadow">
                <div className={`p-3 bg-${item.color}-50 rounded-xl text-${item.color}-600`}><item.icon size={24} /></div>
                <div>
                  <p className="text-[10px] font-black text-slate-400 uppercase tracking-wider">{item.label}</p>
                  <p className="text-2xl font-black text-slate-800">{item.val}명</p>
                </div>
              </div>
            ))}
          </div>

          <div className="bg-white rounded-3xl border border-slate-200 shadow-sm overflow-hidden">
            <div className="overflow-x-auto" onScroll={handleScrollHideTooltip}>
              <table className="w-full text-left">
                <thead>
                  <tr className="bg-slate-50 text-[10px] font-black text-slate-500 uppercase tracking-widest border-b border-slate-200 whitespace-nowrap">
                    <th className="px-6 py-4">성명 / 이메일</th>
                    <th className="px-6 py-4">회사 / 소속</th>
                    <th className="px-6 py-4 w-40">응시 현황 및 결과</th>
                    <th className="px-6 py-4">최종 상태</th>
                    <th className="px-6 py-4 w-48">비고 (사유/공유사항)</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {sharedViewData.map((c) => (
                    <tr key={c.id} className="hover:bg-slate-50 transition-colors">
                      <td className="px-6 py-4">
                        <div className="font-black text-slate-800">{c.name}</div>
                        <div className="text-[10px] text-slate-400 font-bold mt-0.5">{c.email || "-"}</div>
                      </td>
                      <td className="px-6 py-4">
                        <div className="text-xs font-bold text-slate-700">{c.company || "-"}</div>
                        <div className="text-[10px] text-slate-400 font-bold mt-0.5">{c.division || "-"} {c.team ? `> ${c.team}` : ""}</div>
                      </td>
                      <td className="px-6 py-4">
                        <div className="flex flex-col gap-1">
                          {(c.history || ["", "", ""]).slice(0, 3).map((h, i) => {
                            if (!h && !c.historyDates?.[i]) return null;
                            return (
                              <div key={i} className={`text-[10px] font-black px-2 py-1 rounded flex justify-between items-center ${
                                h === "합격" ? "bg-green-50 text-green-700 border border-green-100" :
                                h === "불합격" ? "bg-red-50 text-red-700 border border-red-100" :
                                h === "미응시" ? "bg-amber-50 text-amber-700 border border-amber-100" : "bg-slate-50 text-slate-600 border border-slate-200"
                              }`}>
                                <span>{i + 1}차: {h || '결과입력 전'}</span>
                                <span className="opacity-60">{c.historyDates?.[i]}</span>
                              </div>
                            );
                          })}
                          {!(c.history || []).some(Boolean) && !(c.historyDates || []).some(Boolean) && (
                            <span className="text-[10px] text-slate-400 font-bold px-2 py-1">내역 없음</span>
                          )}
                        </div>
                      </td>
                      <td className="px-6 py-4">
                        <span className={`inline-flex items-center gap-1.5 px-3 py-1 rounded-full text-[10px] font-black uppercase border ${
                          c.finalStatus === "합격" ? "bg-green-50 text-green-600 border-green-200" :
                          c.finalStatus === "불합격" ? "bg-red-50 text-red-600 border-red-200" :
                          c.finalStatus === "면제" ? "bg-purple-50 text-purple-600 border-purple-200" : "bg-amber-50 text-amber-600 border-amber-200"
                        }`}>{c.finalStatus || "진행중"}</span>
                      </td>
                      <td className="px-6 py-4">
                        <div className="text-xs text-slate-500 font-medium truncate max-w-[180px] cursor-help" onMouseEnter={(e) => handleMouseEnterTooltip(e, c.reason || c.hrNotes || "내용 없음")} onMouseLeave={handleMouseLeaveTooltip}>
                          {c.reason || c.hrNotes || "-"}
                        </div>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
              {sharedViewData.length === 0 && (
                <div className="p-24 text-center">
                  <Search size={48} className="text-slate-200 mx-auto mb-4" />
                  <p className="text-slate-500 font-bold mb-2">조건 일치하는 대상자가 없습니다.</p>
                </div>
              )}
            </div>
          </div>
        </div>
      </div>
    );
  }

  // =========================================================
  // 🟢 일반 접근 : 관리자/메인 화면
  // =========================================================
  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans pb-12 print:bg-white print:pb-0">
      
      {/* 화면상에서만 보이는 UI 영역 (프린트 시 숨김) */}
      <div className="print:hidden">
        {toastMsg && (
          <div className="fixed top-8 left-1/2 -translate-x-1/2 z-[200] bg-slate-800 text-white px-6 py-4 rounded-2xl shadow-2xl flex items-start gap-4 animate-in fade-in slide-in-from-top-10 duration-300 max-w-md w-full">
            <AlertCircle size={24} className="text-blue-400 shrink-0 mt-0.5" />
            <div className="flex-1">
              <p className="text-sm font-bold whitespace-pre-wrap leading-relaxed">{toastMsg}</p>
            </div>
            <button onClick={() => setToastMsg("")} className="shrink-0 text-slate-400 hover:text-white transition-colors"><XCircle size={20}/></button>
          </div>
        )}

        {tooltip.show && (
          <div className="fixed z-[100] px-3 py-2 bg-slate-800 text-white text-xs font-medium rounded-lg shadow-xl pointer-events-none transform -translate-x-1/2 -translate-y-full whitespace-pre-wrap max-w-[250px] leading-relaxed animate-in fade-in duration-75" style={{ left: tooltip.x, top: tooltip.y }}>
            {tooltip.content}<div className="absolute top-full left-1/2 -translate-x-1/2 border-4 border-transparent border-t-slate-800"></div>
          </div>
        )}

        {isDeleteModalOpen && (
          <div 
            className="fixed inset-0 bg-slate-900/60 backdrop-blur-sm z-[200] flex items-center justify-center p-4"
            onClick={() => { setIsDeleteModalOpen(false); setDeletePassword(""); setDeleteErrorMsg(""); }}
          >
            <div 
              className="bg-white rounded-2xl shadow-2xl w-full max-w-sm animate-in zoom-in duration-200 overflow-hidden"
              onClick={(e) => e.stopPropagation()}
            >
              <div className="p-6 text-center space-y-4">
                <div className="w-16 h-16 bg-red-100 text-red-600 rounded-full flex items-center justify-center mx-auto mb-2"><Trash2 size={32} /></div>
                <h3 className="text-lg font-black text-slate-800">선택 데이터 삭제</h3>
                <p className="text-sm text-slate-500 font-medium">선택하신 <span className="font-bold text-red-600">{selectedRowIds.length}명</span>의 대상자 정보를 삭제하시겠습니까?<br/>이 작업은 되돌릴 수 없습니다.</p>
                
                {/* 🚀 비밀번호 확인 영역 */}
                <div className="mt-4 text-left">
                  <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest mb-1 block">관리자 비밀번호 확인</label>
                  <input
                    type="password"
                    placeholder="비밀번호 입력"
                    className={`w-full p-3 bg-slate-50 border ${deleteErrorMsg ? 'border-red-300 focus:ring-red-100' : 'border-slate-200 focus:ring-red-100'} rounded-xl text-sm font-bold outline-none transition-all`}
                    value={deletePassword}
                    onChange={(e) => { setDeletePassword(e.target.value); setDeleteErrorMsg(""); }}
                    onKeyDown={(e) => { if (e.key === 'Enter') executeDeleteSelected(); }}
                    autoFocus
                  />
                  {deleteErrorMsg && <p className="text-xs text-red-500 font-bold mt-1.5">{deleteErrorMsg}</p>}
                </div>
              </div>
              <div className="px-6 py-4 bg-slate-50 flex gap-3 border-t border-slate-100">
                <button onClick={() => { setIsDeleteModalOpen(false); setDeletePassword(""); setDeleteErrorMsg(""); }} className="flex-1 py-2.5 bg-white border border-slate-200 text-slate-600 rounded-xl font-bold text-sm hover:bg-slate-100 transition-all">취소</button>
                <button onClick={executeDeleteSelected} disabled={saving || !deletePassword} className="flex-1 py-2.5 bg-red-600 text-white rounded-xl font-black text-sm hover:bg-red-700 transition-all flex items-center justify-center gap-2 disabled:opacity-50">
                  {saving ? <Loader2 size={16} className="animate-spin" /> : "영구 삭제"}
                </button>
              </div>
            </div>
          </div>
        )}

        <nav className="bg-white border-b border-slate-200 sticky top-0 z-30 shadow-sm">
          <div className="max-w-7xl mx-auto px-4 h-16 flex items-center justify-between">
            <div className="flex items-center gap-3">
              <div className="bg-blue-600 p-2 rounded-lg shadow-md shadow-blue-100"><ClipboardList className="text-white" size={20} /></div>
              <div>
                <h1 className="font-bold text-slate-800 leading-none">온보딩 통합 테스트 관리</h1>
                <span className="text-[10px] text-slate-400 uppercase tracking-wider font-bold">Data & Upload Hub</span>
              </div>
            </div>
            
            <div className="hidden md:flex bg-slate-100 p-1 rounded-xl">
              <button onClick={() => setActiveTab('main')} className={`flex items-center gap-2 px-4 py-1.5 rounded-lg text-sm font-bold transition-all ${activeTab === 'main' ? 'bg-white text-blue-600 shadow-sm' : 'text-slate-500 hover:text-slate-700'}`}>
                <LayoutDashboard size={16} /> 대시보드
              </button>
              {/* 🚀 관리자 메뉴 추가 */}
              <button onClick={() => setActiveTab('admin')} className={`flex items-center gap-2 px-4 py-1.5 rounded-lg text-sm font-bold transition-all ${activeTab === 'admin' ? 'bg-slate-800 text-white shadow-sm' : 'text-slate-500 hover:text-slate-800'}`}>
                <Shield size={16} /> 관리자
              </button>
              <button onClick={() => { setActiveTab('report'); setIsReportGenerated(false); }} className={`flex items-center gap-2 px-4 py-1.5 rounded-lg text-sm font-bold transition-all ${activeTab === 'report' ? 'bg-teal-500 text-white shadow-sm' : 'text-slate-500 hover:text-teal-600'}`}>
                <BarChart2 size={16} /> 보고서 생성
              </button>
              <button onClick={() => { setActiveTab('aimail'); setAiStep(1); }} className={`flex items-center gap-2 px-4 py-1.5 rounded-lg text-sm font-bold transition-all ${activeTab === 'aimail' ? 'bg-gradient-to-r from-indigo-500 to-purple-500 text-white shadow-sm' : 'text-slate-500 hover:text-indigo-600'}`}>
                <Sparkles size={16} /> AI 자동분류
              </button>
            </div>

            <div className="flex items-center gap-3">
              <div className="flex items-center gap-2 px-3 py-1.5 bg-green-50 text-green-700 rounded-full border border-green-100">
                <Cloud size={14} /><span className="text-[10px] font-black uppercase">Sync Active</span>
              </div>
            </div>
          </div>
        </nav>

        <div className="md:hidden flex bg-white border-b border-slate-200 px-4 py-2 gap-2 overflow-x-auto">
          <button onClick={() => setActiveTab('main')} className={`whitespace-nowrap flex-1 flex justify-center items-center gap-2 py-2 rounded-lg text-sm font-bold transition-all ${activeTab === 'main' ? 'bg-blue-50 text-blue-600 border border-blue-100' : 'bg-slate-50 text-slate-500'}`}>
            <LayoutDashboard size={16} /> 대시보드
          </button>
          <button onClick={() => setActiveTab('admin')} className={`whitespace-nowrap flex-1 flex justify-center items-center gap-2 py-2 rounded-lg text-sm font-bold transition-all ${activeTab === 'admin' ? 'bg-slate-800 text-white border border-slate-800' : 'bg-slate-50 text-slate-500'}`}>
            <Shield size={16} /> 관리자
          </button>
          <button onClick={() => { setActiveTab('report'); setIsReportGenerated(false); }} className={`whitespace-nowrap flex-1 flex justify-center items-center gap-2 py-2 rounded-lg text-sm font-bold transition-all ${activeTab === 'report' ? 'bg-teal-50 text-teal-600 border border-teal-100' : 'bg-slate-50 text-slate-500'}`}>
            <BarChart2 size={16} /> 보고서
          </button>
          <button onClick={() => { setActiveTab('aimail'); setAiStep(1); }} className={`whitespace-nowrap flex-1 flex justify-center items-center gap-2 py-2 rounded-lg text-sm font-bold transition-all ${activeTab === 'aimail' ? 'bg-indigo-50 text-indigo-600 border border-indigo-100' : 'bg-slate-50 text-slate-500'}`}>
            <Sparkles size={16} /> AI 분류
          </button>
        </div>
      </div>

      <div className="max-w-7xl mx-auto px-4 mt-8 space-y-6">
        <div className="print:hidden">
          {errorMsg && (
            <div className="p-4 bg-red-50 border border-red-200 text-red-600 rounded-xl text-sm font-bold flex items-center gap-2 animate-in fade-in mb-6">
              <AlertCircle size={18} />{errorMsg}
            </div>
          )}
        </div>

        {/* 🚀 TAB : ADMIN (관리자 전용 조직/직책자 관리 - 계층형 개편) */}
        {activeTab === 'admin' && localOrg && (
          <div className="print:hidden space-y-6 animate-in fade-in duration-300">
            <div className="bg-white rounded-3xl border border-slate-200 shadow-sm p-8 flex flex-col md:flex-row md:items-center justify-between gap-6">
              <div className="flex items-center gap-4 text-slate-800 font-black text-xl">
                <div className="p-3 bg-slate-100 rounded-2xl"><Shield size={28} className="text-slate-700" /></div>
                <div>
                  조직 및 직책자 중앙 관리
                  <p className="text-xs text-slate-500 font-medium mt-1">이곳에서 설정한 조직도와 데이터는 대상자 개별 정보 및 AI 자동분류 메일에 즉시 연동됩니다.</p>
                </div>
              </div>
              <button 
                onClick={saveAdminSettings}
                disabled={saving}
                className="w-full sm:w-auto px-8 py-3.5 bg-slate-800 text-white rounded-xl font-black text-sm hover:bg-slate-900 shadow-md transition-all flex items-center justify-center gap-2 disabled:opacity-50"
              >
                {saving ? <Loader2 size={18} className="animate-spin" /> : <Save size={18} />} 
                변경사항 전체 저장
              </button>
            </div>

            {/* 신규: 관리자 설정 백업/복원 영역 추가 */}
            <div className="bg-indigo-50 p-6 rounded-3xl border border-indigo-100 shadow-sm flex flex-col md:flex-row justify-between items-center gap-4">
              <div>
                <h3 className="text-lg font-black text-indigo-800 flex items-center gap-2"><Settings size={20}/> 시스템 환경 설정 백업 / 복원</h3>
                <p className="text-sm text-indigo-600 font-medium mt-1">본부, 팀, 평가 과목, 직책자 이메일 등 모든 관리자 세팅을 백업(.json)하고 새 환경에서 한 번에 불러오세요.</p>
              </div>
              <div className="flex gap-3 w-full md:w-auto">
                <button onClick={handleExportSettings} className="flex-1 md:flex-none px-6 py-3 bg-white text-indigo-700 border border-indigo-200 rounded-xl font-bold text-sm hover:bg-indigo-100 transition-all flex items-center justify-center gap-2 shadow-sm whitespace-nowrap">
                  <FileDown size={16} /> 설정 백업
                </button>
                <input type="file" accept=".json" ref={settingsFileInputRef} onChange={handleImportSettings} className="hidden" />
                <button onClick={() => settingsFileInputRef.current.click()} className="flex-1 md:flex-none px-6 py-3 bg-indigo-600 text-white rounded-xl font-black text-sm hover:bg-indigo-700 transition-all flex items-center justify-center gap-2 shadow-md whitespace-nowrap">
                  <Upload size={16} /> 설정 불러오기
                </button>
              </div>
            </div>

            <div className="grid grid-cols-1 gap-6">
              {/* 조직 통합 관리 */}
              <div className="bg-white p-6 rounded-3xl border border-slate-200 shadow-sm space-y-6">
                <div className="flex flex-col md:flex-row md:items-center justify-between gap-4 pb-3 border-b border-slate-100">
                  <h3 className="text-lg font-black text-blue-700 flex items-center gap-2">
                    <Building size={20}/> 조직 구성 (회사 &gt; 본부 &gt; 하위 팀) 관리
                  </h3>
                  
                  {/* 🚀 조직도 직접 추가, 엑셀 다운로드 및 업로드 버튼 */}
                  <div className="flex flex-wrap gap-2 w-full md:w-auto">
                    <button onClick={() => { setOrgModalType('company'); setOrgModalForm({ company: '', division: '', team: '', leaderName: '', leaderEmail: '' }); setIsOrgModalOpen(true); }} className="px-4 py-2 bg-slate-800 text-white rounded-xl text-xs font-bold hover:bg-slate-900 transition-all flex items-center justify-center gap-1.5 shadow-sm whitespace-nowrap flex-1 md:flex-none">
                      <Plus size={14} /> 직접 추가
                    </button>
                    <button onClick={handleDownloadOrgTemplate} className="px-4 py-2 bg-slate-50 border border-slate-200 text-slate-600 rounded-xl text-xs font-bold hover:bg-slate-100 transition-all flex items-center justify-center gap-1.5 shadow-sm whitespace-nowrap flex-1 md:flex-none">
                      <FileDown size={14} /> 양식 다운로드
                    </button>
                    <input type="file" accept=".xlsx, .xls" ref={orgFileInputRef} onChange={handleOrgFileUpload} className="hidden" />
                    <button onClick={() => orgFileInputRef.current.click()} disabled={orgUploading || !xlsxLoaded} className="px-4 py-2 bg-blue-50 border border-blue-200 text-blue-600 rounded-xl text-xs font-bold hover:bg-blue-100 transition-all flex items-center justify-center gap-1.5 shadow-sm whitespace-nowrap disabled:opacity-50 flex-1 md:flex-none">
                      {orgUploading ? <Loader2 size={14} className="animate-spin" /> : <Upload size={14} />} 엑셀 일괄 추가
                    </button>
                  </div>
                </div>

                <div className="space-y-8 max-h-[700px] overflow-y-auto pr-2">
                  {(localOrg.companies || []).map((comp, k) => (
                    <div key={k} className="bg-slate-50 p-6 rounded-2xl border border-slate-200 shadow-sm space-y-4">
                      
                      {/* 회사 타이틀 영역 */}
                      <div className="flex justify-between items-center border-b border-slate-200 pb-3">
                        {editingComp === comp ? (
                          <input 
                            autoFocus 
                            type="text" 
                            className="w-full max-w-[200px] p-1.5 text-xl bg-white border-2 border-slate-400 rounded outline-none font-black text-slate-800 shadow-sm" 
                            value={editCompInput} 
                            onChange={e => setEditCompInput(e.target.value)} 
                            onKeyDown={e => e.key === 'Enter' && e.target.blur()} 
                            onBlur={() => handleEditCompSave(comp)} 
                          />
                        ) : (
                          <span className="font-black text-slate-800 text-xl flex items-center gap-2 group/comptitle cursor-pointer" onDoubleClick={() => { setEditingComp(comp); setEditCompInput(comp); }}>
                            <Building size={20} className="text-slate-600" /> {comp}
                            <button onClick={() => { setEditingComp(comp); setEditCompInput(comp); }} className="text-slate-400 hover:text-blue-600 opacity-0 group-hover/comptitle:opacity-100 transition-all p-1" title="회사명 수정"><Pencil size={16} /></button>
                          </span>
                        )}
                        <button onClick={() => {
                          setLocalOrg(p => {
                            const next = {...p, companies: [...p.companies]};
                            next.companies.splice(k, 1);
                            const nextDivs = {...(p.divisions || {})};
                            delete nextDivs[comp];
                            next.divisions = nextDivs;
                            return next;
                          });
                        }} className="text-slate-300 hover:text-red-500 transition-all" title="회사 삭제"><Trash2 size={18}/></button>
                      </div>

                      {/* 본부 리스트 루프 */}
                      <div className="space-y-4 pt-2">
                        {(localOrg.divisions?.[comp] || []).map((div, i) => (
                          <div key={i} className="bg-white p-5 rounded-2xl border border-blue-100 shadow-sm space-y-4 relative group">
                            {/* 본부명 및 본부 삭제 */}
                            <div className="flex justify-between items-center border-b border-slate-100 pb-2">
                              {editingDiv === div ? (
                                <div className="flex items-center gap-2 flex-1 mr-4">
                                  <input 
                                    autoFocus 
                                    type="text" 
                                    className="w-full p-1.5 text-lg bg-white border-2 border-blue-400 rounded outline-none font-black text-slate-800 shadow-sm" 
                                    value={editDivInput} 
                                    onChange={e => setEditDivInput(e.target.value)} 
                                    onKeyDown={e => e.key === 'Enter' && e.target.blur()} 
                                    onBlur={() => handleEditDivSave(comp, div)} 
                                  />
                                </div>
                              ) : (
                                <span className="font-black text-slate-800 text-lg flex items-center gap-2 group/divtitle cursor-pointer" onDoubleClick={() => { setEditingDiv(div); setEditDivInput(div); }}>
                                  <CornerDownRight size={18} className="text-blue-500" /> {div}
                                  <button onClick={() => { setEditingDiv(div); setEditDivInput(div); }} className="text-slate-300 hover:text-blue-600 opacity-0 group-hover/divtitle:opacity-100 transition-all p-1" title="본부명 수정"><Pencil size={16} /></button>
                                </span>
                              )}
                              <button onClick={() => {
                                setLocalOrg(p => {
                                  const next = {...p, divisions: {...p.divisions}};
                                  next.divisions[comp].splice(i, 1);
                                  const nextTeams = {...(p.teams || {})};
                                  delete nextTeams[div];
                                  next.teams = nextTeams;
                                  return next;
                                });
                              }} className="text-slate-300 hover:text-red-500 transition-all" title="본부 삭제"><Trash2 size={18}/></button>
                            </div>

                            {/* 본부장 정보 */}
                            <div className="grid grid-cols-2 gap-3 bg-slate-50 p-3 rounded-xl border border-slate-100">
                              <div>
                                <label className="text-[10px] font-black text-slate-400 uppercase">본부장 성명</label>
                                <input type="text" placeholder="이름 입력" className="w-full mt-1 p-2 text-xs bg-white border border-slate-200 rounded-lg outline-none focus:ring-2 focus:ring-blue-100 font-bold" value={localOrg.leaders?.divisions?.[div]?.name || ""} onChange={(e) => handleAdminUpdateLeader('divisions', div, 'name', e.target.value)} />
                              </div>
                              <div>
                                <label className="text-[10px] font-black text-slate-400 uppercase">본부장 이메일</label>
                                <input type="text" placeholder="head@okestro.com" className="w-full mt-1 p-2 text-xs bg-white border border-slate-200 rounded-lg outline-none focus:ring-2 focus:ring-blue-100 font-bold" value={localOrg.leaders?.divisions?.[div]?.email || ""} onChange={(e) => handleAdminUpdateLeader('divisions', div, 'email', e.target.value)} />
                              </div>
                            </div>

                            {/* 하위 팀(Team) 관리 영역 */}
                            <div className="pl-4 pt-2">
                              <h4 className="text-xs font-black text-purple-600 mb-3 flex items-center gap-1.5"><CornerDownRight size={14}/> 하위 팀(Team) 목록</h4>
                              
                              <div className="space-y-3">
                                {(localOrg.teams?.[div] || []).map((team, j) => (
                                  <div key={j} className="bg-purple-50/30 p-3 rounded-xl border border-purple-100 relative group/team flex flex-col md:flex-row gap-4 items-center">
                                    <div className="flex-shrink-0 w-full md:w-40 flex flex-col gap-1.5">
                                      <div className="flex justify-between items-center group/teamtitle">
                                        {editingTeam?.div === div && editingTeam?.team === team ? (
                                          <input 
                                            autoFocus 
                                            type="text" 
                                            className="flex-1 w-24 p-1 text-sm bg-white border-2 border-purple-400 rounded outline-none font-bold text-slate-700 shadow-sm" 
                                            value={editTeamInput} 
                                            onChange={e => setEditTeamInput(e.target.value)} 
                                            onKeyDown={e => e.key === 'Enter' && e.target.blur()} 
                                            onBlur={() => handleEditTeamSave(div, team)} 
                                          />
                                        ) : (
                                          <div className="flex items-center gap-1 overflow-hidden">
                                            <span className="font-bold text-sm text-slate-700 truncate cursor-pointer" title={team} onDoubleClick={() => { setEditingTeam({div, team}); setEditTeamInput(team); }}>{team}</span>
                                            <button onClick={() => { setEditingTeam({div, team}); setEditTeamInput(team); }} className="text-slate-300 hover:text-purple-600 opacity-0 group-hover/teamtitle:opacity-100 transition-all flex-shrink-0" title="팀명 수정"><Pencil size={12} /></button>
                                          </div>
                                        )}
                                        <button onClick={() => {
                                          setLocalOrg(p => {
                                            const next = {...p, teams: {...(p.teams || {})}};
                                            if (next.teams[div]) next.teams[div].splice(j, 1);
                                            return next;
                                          });
                                        }} className="text-slate-300 hover:text-red-500 opacity-0 group-hover/team:opacity-100 transition-all md:hidden"><Trash2 size={14}/></button>
                                      </div>
                                      <div className="flex items-center gap-1 bg-white border border-purple-200 rounded px-1.5 py-1" title="다른 본부로 소속 이동">
                                        <ArrowRight size={10} className="text-purple-400 shrink-0" />
                                        <select 
                                          className="w-full text-[10px] font-bold text-purple-700 outline-none bg-transparent appearance-none cursor-pointer"
                                          value={div}
                                          onChange={(e) => handleMoveTeam(team, div, e.target.value)}
                                        >
                                          {Object.values(localOrg.divisions || {}).flat().map(d => (
                                            <option key={d} value={d}>{d === div ? `현재 소속 유지` : `${d}로 이동`}</option>
                                          ))}
                                        </select>
                                      </div>
                                    </div>
                                    <div className="flex-1 grid grid-cols-2 gap-2 w-full">
                                      <div><input type="text" placeholder="팀장 성명" className="w-full p-2 text-xs bg-white border border-slate-200 rounded-lg outline-none focus:ring-2 focus:ring-purple-100 font-bold" value={localOrg.leaders?.teams?.[team]?.name || ""} onChange={(e) => handleAdminUpdateLeader('teams', team, 'name', e.target.value)} /></div>
                                      <div><input type="text" placeholder="팀장 이메일 (leader@)" className="w-full p-2 text-xs bg-white border border-slate-200 rounded-lg outline-none focus:ring-2 focus:ring-purple-100 font-bold" value={localOrg.leaders?.teams?.[team]?.email || ""} onChange={(e) => handleAdminUpdateLeader('teams', team, 'email', e.target.value)} /></div>
                                    </div>
                                    <button onClick={() => {
                                      setLocalOrg(p => {
                                        const next = {...p, teams: {...(p.teams || {})}};
                                        if (next.teams[div]) next.teams[div].splice(j, 1);
                                        return next;
                                      });
                                    }} className="text-slate-300 hover:text-red-500 opacity-0 group-hover/team:opacity-100 transition-all hidden md:block" title="팀 삭제"><Trash2 size={16}/></button>
                                  </div>
                                ))}
                                {!(localOrg.teams?.[div]?.length > 0) && <p className="text-[10px] text-slate-400 font-bold bg-slate-50 p-2 rounded-lg text-center border border-dashed border-slate-200">등록된 하위 팀이 없습니다.</p>}
                              </div>
                            </div>
                          </div>
                        ))}
                        {!(localOrg.divisions?.[comp]?.length > 0) && <p className="text-xs text-slate-400 font-bold bg-white p-3 rounded-lg text-center border border-dashed border-slate-200">등록된 본부가 없습니다.</p>}
                      </div>
                    </div>
                  ))}
                  {(!localOrg.companies || localOrg.companies.length === 0) && <p className="text-sm text-slate-400 font-bold text-center py-8 bg-slate-50 rounded-2xl">등록된 회사가 없습니다. 상단의 '직접 추가' 버튼을 눌러 회사를 먼저 추가해주세요.</p>}
                </div>
              </div>
            </div>
          </div>
        )}

        {/* TAB 1 : MAIN DASHBOARD */}
        {activeTab === 'main' && (
          <div className="print:hidden space-y-6">
            <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
              {[
                { label: filterMonth ? `${filterMonth} 응시자` : "전체 대상자", val: mainStats.total, icon: Users, color: "blue" },
                { label: "합격", val: mainStats.passed, icon: CheckCircle, color: "green" },
                { label: "불합격/재응시", val: mainStats.failed, icon: XCircle, color: "red" },
                { label: "미응시", val: mainStats.untested, icon: AlertCircle, color: "amber" },
              ].map((item, i) => (
                <div key={i} className="bg-white p-5 rounded-2xl border border-slate-200 shadow-sm flex items-center gap-4 hover:shadow-sm transition-shadow">
                  <div className={`p-3 bg-${item.color}-50 rounded-xl text-${item.color}-600`}><item.icon size={24} /></div>
                  <div>
                    <p className="text-[10px] font-black text-slate-400 uppercase tracking-wider">{item.label}</p>
                    <p className="text-2xl font-black text-slate-800">{item.val}명</p>
                  </div>
                </div>
              ))}
            </div>

            <div className="bg-white rounded-3xl border border-slate-200 shadow-sm overflow-hidden">
              <div className="p-6 border-b border-slate-100 flex flex-col lg:flex-row gap-4 items-center justify-between bg-slate-50/20">
                <div className="relative w-full lg:w-96">
                  <Search className="absolute left-4 top-1/2 -translate-y-1/2 text-slate-400" size={18} />
                  <input type="text" placeholder="이름, 소속, 이메일 검색..." className="w-full pl-12 pr-4 py-3 bg-white border border-slate-200 rounded-2xl text-sm font-medium focus:ring-4 focus:ring-blue-50 outline-none transition-all shadow-sm" value={searchTerm} onChange={(e) => setSearchTerm(e.target.value)} />
                </div>
                
                <div className="flex flex-wrap items-center gap-2 w-full lg:w-auto">
                  <div className="flex-1 lg:flex-none flex items-center gap-2 bg-white px-3 py-2 rounded-xl border border-slate-200 text-sm font-medium shadow-sm transition-all focus-within:ring-2 focus-within:ring-blue-100">
                    <Calendar size={16} className="text-blue-500" />
                    <input 
                      type="month" 
                      className="bg-transparent outline-none cursor-pointer text-xs font-bold text-slate-700 w-[100px]" 
                      value={filterMonth} 
                      onChange={(e) => setFilterMonth(e.target.value)} 
                      title="조회할 응시년월 선택"
                    />
                    {filterMonth && (
                      <button onClick={() => setFilterMonth("")} className="text-slate-300 hover:text-red-500 transition-colors" title="월별 필터 초기화">
                        <XCircle size={14}/>
                      </button>
                    )}
                  </div>

                  <div className="flex-1 lg:flex-none flex items-center gap-2 bg-white px-4 py-2 rounded-xl border border-slate-200 text-sm font-medium shadow-sm">
                    <Filter size={16} className="text-slate-400" />
                    <select className="bg-transparent outline-none cursor-pointer text-xs font-bold" value={filterStatus} onChange={(e) => setFilterStatus(e.target.value)}>
                      <option value="전체">모든 상태</option><option value="합격">합격</option><option value="불합격">불합격</option><option value="미응시">미응시</option>
                    </select>
                  </div>

                  <button onClick={handleDownloadData} disabled={!xlsxLoaded || candidates.length === 0} className="flex-1 lg:flex-none flex items-center justify-center gap-2 px-4 py-2 bg-white border border-slate-200 text-teal-700 rounded-xl text-xs font-bold shadow-sm hover:bg-teal-50 transition-all disabled:opacity-50">
                    <FileDown size={16} /> 데이터 전체 백업
                  </button>

                  <button onClick={handleDownloadTemplate} disabled={!xlsxLoaded} className="flex-1 lg:flex-none hidden sm:flex items-center justify-center gap-2 px-4 py-2 bg-white border border-slate-200 text-slate-700 rounded-xl text-xs font-bold shadow-sm hover:bg-slate-50 transition-all disabled:opacity-50">
                    <FileDown size={16} /> 양식 다운로드
                  </button>

                  <input type="file" accept=".xlsx, .xls" ref={fileInputRef} onChange={handleFileUpload} className="hidden" />
                  <button onClick={() => fileInputRef.current.click()} disabled={uploading || !xlsxLoaded} className="flex-1 lg:flex-none flex items-center justify-center gap-2 px-4 py-2 bg-white border border-slate-200 text-blue-600 rounded-xl text-xs font-bold shadow-sm hover:bg-blue-50 transition-all disabled:opacity-50">
                    {uploading ? <Loader2 size={16} className="animate-spin" /> : <Upload size={16} />} 엑셀 업로드
                  </button>
                  
                  {selectedRowIds.length > 0 ? (
                    <button onClick={() => setIsDeleteModalOpen(true)} className="flex-1 lg:flex-none flex items-center justify-center gap-2 px-4 py-2 bg-red-600 text-white rounded-xl text-xs font-bold shadow-lg hover:bg-red-700 transition-all animate-in zoom-in duration-200">
                      <Trash2 size={16} /> {selectedRowIds.length}건 삭제
                    </button>
                  ) : (
                    <button onClick={handleAddNew} className="flex-1 lg:flex-none flex items-center justify-center gap-2 px-4 py-2 bg-slate-800 text-white rounded-xl text-xs font-bold shadow-lg hover:bg-slate-900 transition-all">
                      <Plus size={16} /> 신규 추가
                    </button>
                  )}
                </div>
              </div>

              <div className="overflow-x-auto" onScroll={handleScrollHideTooltip}>
                <table className="w-full text-left">
                  <thead>
                    <tr className="bg-slate-50 text-[10px] font-black text-slate-500 uppercase tracking-widest border-b border-slate-200 whitespace-nowrap">
                      <th className="px-4 py-4 w-12 text-center">
                        <input type="checkbox" className="w-4 h-4 rounded text-blue-600 focus:ring-blue-500 border-slate-300 cursor-pointer" checked={processedData.length > 0 && selectedRowIds.length === processedData.length} onChange={(e) => handleSelectAll(e, processedData)} />
                      </th>
                      <th className="px-4 py-4 cursor-pointer hover:bg-slate-100" onClick={() => requestSort('id')}><div className="flex items-center gap-1">No. {getSortIcon('id')}</div></th>
                      <th className="px-4 py-4 cursor-pointer hover:bg-slate-100" onClick={() => requestSort('name')}><div className="flex items-center gap-1">성명 / 이메일 {getSortIcon('name')}</div></th>
                      <th className="px-4 py-4 cursor-pointer hover:bg-slate-100" onClick={() => requestSort('division')}><div className="flex items-center gap-1">회사 / 소속 {getSortIcon('division')}</div></th>
                      <th className="px-4 py-4 w-40 text-center">응시 현황 및 결과</th>
                      <th className="px-4 py-4 cursor-pointer hover:bg-slate-100" onClick={() => requestSort('finalStatus')}><div className="flex items-center gap-1">최종 상태 {getSortIcon('finalStatus')}</div></th>
                      <th className="px-4 py-4 w-32">사유/비고</th>
                      <th className="px-4 py-4 w-32">아카데미 공유</th>
                      <th className="px-4 py-4 w-32">인사팀 공유</th>
                      <th className="px-4 py-4 text-right">상세/수정</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {processedData.map((c) => (
                      <tr key={c.id} className={`transition-colors group ${selectedRowIds.includes(c.id) ? 'bg-blue-50/50' : 'hover:bg-slate-50/50'}`}>
                        <td className="px-4 py-4 text-center"><input type="checkbox" className="w-4 h-4 rounded text-blue-600 focus:ring-blue-500 border-slate-300 cursor-pointer" checked={selectedRowIds.includes(c.id)} onChange={(e) => handleSelectRow(e, c.id)} /></td>
                        <td className="px-4 py-4 text-sm font-bold text-slate-300">{c.id}</td>
                        <td className="px-4 py-4">
                          <div className="font-black text-slate-800">{c.name || "-"}</div>
                          <div className="text-[10px] text-slate-400 font-bold mt-0.5">{c.email || "-"}</div>
                        </td>
                        <td className="px-4 py-4">
                          <div className="text-xs font-bold text-slate-700">{c.company || "-"}</div>
                          <div className="text-[10px] text-slate-400 font-bold mt-0.5">{c.division || "-"} {c.team ? `> ${c.team}` : ""}</div>
                        </td>
                        <td className="px-4 py-3">
                          <div className="flex flex-col gap-1">
                            {(c.history || ["", "", ""]).slice(0, 3).map((h, i) => {
                              if (!h && !c.historyDates?.[i]) return null;
                              return (
                                <div key={i} className={`text-[10px] font-black px-2 py-1 rounded flex justify-between items-center ${
                                  h === "합격" ? "bg-green-50 text-green-700 border border-green-100" :
                                  h === "불합격" ? "bg-red-50 text-red-700 border border-red-100" :
                                  h === "미응시" ? "bg-amber-50 text-amber-700 border border-amber-100" : "bg-slate-50 text-slate-600 border border-slate-200"
                                }`}>
                                  <span>{i + 1}차: {h || '결과입력 전'}</span>
                                  <span className="opacity-60">{c.historyDates?.[i]}</span>
                                </div>
                              );
                            })}
                            {!(c.history || []).some(Boolean) && !(c.historyDates || []).some(Boolean) && (
                              <span className="text-[10px] text-slate-400 font-bold px-2 py-1">내역 없음</span>
                            )}
                          </div>
                        </td>
                        <td className="px-4 py-4">
                          <span className={`inline-flex items-center gap-1.5 px-3 py-1 rounded-full text-[10px] font-black uppercase border ${
                            c.finalStatus === "합격" ? "bg-green-50 text-green-600 border-green-200" :
                            c.finalStatus === "불합격" ? "bg-red-50 text-red-600 border-red-200" :
                            c.finalStatus === "면제" ? "bg-purple-50 text-purple-600 border-purple-200" : "bg-amber-50 text-amber-600 border-amber-200"
                          }`}>{c.finalStatus || "진행중"}</span>
                        </td>
                        <td className="px-4 py-4 max-w-[120px]"><div className="text-xs text-slate-500 font-medium truncate cursor-help" onMouseEnter={(e) => handleMouseEnterTooltip(e, c.reason || "내용 없음")} onMouseLeave={handleMouseLeaveTooltip}>{c.reason || "-"}</div></td>
                        <td className="px-4 py-4 max-w-[120px]"><div className="text-xs text-slate-500 font-medium truncate cursor-help" onMouseEnter={(e) => handleMouseEnterTooltip(e, c.academyNotes || "내용 없음")} onMouseLeave={handleMouseLeaveTooltip}>{c.academyNotes || "-"}</div></td>
                        <td className="px-4 py-4 max-w-[120px]"><div className="text-xs text-slate-500 font-medium truncate cursor-help" onMouseEnter={(e) => handleMouseEnterTooltip(e, c.hrNotes || "내용 없음")} onMouseLeave={handleMouseLeaveTooltip}>{c.hrNotes || "-"}</div></td>
                        <td className="px-4 py-4 text-right">
                          <button onClick={() => { isModalOpeningRef.current = true; setSelectedUser({...c}); setModalSubjects([...(orgSettings.subjects || [])]); }} className="p-2 text-slate-300 hover:text-blue-600 hover:bg-blue-50 rounded-xl transition-all"><ChevronRight size={20} /></button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}

        {/* 🚀 TAB 2 : REPORT GENERATION PAGE */}
        {activeTab === 'report' && (
          <div className="space-y-6 animate-in fade-in duration-300">
            {/* 설정 UI (프린트 시 숨김) */}
            <div className="print:hidden bg-white rounded-3xl border border-slate-200 shadow-sm p-8 flex flex-col md:flex-row md:items-center justify-between gap-6">
              <div className="flex items-center gap-4 text-teal-700 font-black text-xl">
                <div className="p-3 bg-teal-50 rounded-2xl"><BarChart2 size={28} className="text-teal-600" /></div>
                <div>
                  종합 결과 보고서 생성
                  <p className="text-xs text-slate-500 font-medium mt-1">조직별 현황, 회차별 응시 지표 및 과목별 점수를 시각화합니다.</p>
                </div>
              </div>
              <div className="flex flex-col sm:flex-row items-stretch sm:items-center gap-3">
                <input 
                  type="month" 
                  className="w-full sm:w-auto p-3.5 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold focus:ring-2 focus:ring-teal-200 outline-none" 
                  value={reportMonth} 
                  onChange={(e) => { setReportMonth(e.target.value); setIsReportGenerated(false); }} 
                />
                <button 
                  onClick={handleGenerateReport} 
                  disabled={!reportMonth || isGeneratingReport}
                  className="w-full sm:w-auto px-8 py-3.5 bg-teal-600 text-white rounded-xl font-black text-sm hover:bg-teal-700 shadow-md shadow-teal-100 transition-all flex items-center justify-center gap-2 disabled:opacity-50 disabled:cursor-not-allowed"
                >
                  {isGeneratingReport ? <Loader2 size={18} className="animate-spin" /> : <PieChart size={18} />} 
                  인포그래픽 리포트 생성
                </button>
              </div>
            </div>

            {/* 보고서 결과 UI (PDF 캡처 영역) */}
            {isReportGenerated && reportData && (
              <div id="report-container" className="bg-white rounded-3xl border border-slate-200 shadow-lg p-10 animate-in slide-in-from-bottom-8 duration-500">
                
                {/* 보고서 헤더 */}
                <div className="flex justify-between items-start border-b-2 border-slate-800 pb-6 mb-8">
                  <div>
                    <div className="text-teal-600 font-black tracking-widest text-sm mb-2">OKESTRO ONBOARDING</div>
                    <h2 className="text-3xl font-black text-slate-900 leading-tight">
                      {reportMonth.split('-')[0]}년 {parseInt(reportMonth.split('-')[1])}월<br/>온보딩 솔루션 테스트 종합 성과 리포트
                    </h2>
                  </div>
                  <div className="text-right flex flex-col items-end gap-4">
                    {/* 이미지(PNG) 저장 버튼 (캡처 시에는 숨김 처리됨) */}
                    <button 
                      onClick={handleSavePNG} 
                      data-html2canvas-ignore="true"
                      className="flex items-center gap-2 bg-slate-800 hover:bg-slate-700 text-white px-4 py-2 rounded-lg text-xs font-bold transition-all shadow-sm"
                    >
                      <FileDown size={16} /> 이미지(PNG) 저장
                    </button>
                    <div className="bg-slate-50 px-5 py-3 rounded-xl border border-slate-200 text-right">
                      <p className="text-[10px] font-black text-slate-400 uppercase tracking-widest">해당 월 응시 인원</p>
                      <p className="text-3xl font-black text-slate-800 mt-1">{reportData.total}<span className="text-base font-bold text-slate-500 ml-1">명</span></p>
                    </div>
                  </div>
                </div>

                {reportData.total === 0 ? (
                  <div className="py-20 text-center">
                    <AlertCircle size={48} className="text-slate-300 mx-auto mb-4" />
                    <p className="text-slate-500 font-bold">해당 연월에 응시한 대상자 데이터가 없습니다.</p>
                  </div>
                ) : (
                  <div className="space-y-10">
                    
                    {/* SECTION 1: 회차별 응시 결과 통계 */}
                    <section>
                      <h3 className="text-lg font-black text-slate-800 mb-6 flex items-center gap-2"><TrendingUp size={20} className="text-teal-600"/> 회차별 합격/불합격 지표</h3>
                      <div className="grid grid-cols-1 md:grid-cols-3 gap-6">
                        {reportData.attemptStats.map((stat, idx) => {
                          const totalForAttempt = stat.total;
                          const passPercent = totalForAttempt > 0 ? Math.round((stat.pass / totalForAttempt) * 100) : 0;
                          const failPercent = totalForAttempt > 0 ? Math.round((stat.fail / totalForAttempt) * 100) : 0;
                          const nonePercent = totalForAttempt > 0 ? Math.round((stat.none / totalForAttempt) * 100) : 0;
                          
                          return (
                            <div key={idx} className="bg-slate-50 rounded-2xl p-6 border border-slate-100 relative overflow-hidden">
                              <div className="absolute top-0 right-0 w-24 h-24 bg-white/40 rounded-full blur-2xl -mr-10 -mt-10 pointer-events-none"></div>
                              <h4 className="font-black text-slate-700 mb-1">{idx + 1}차 응시</h4>
                              <p className="text-xs font-bold text-slate-400 mb-4">해당 회차에 발생한 이력: 총 {totalForAttempt}건</p>
                              
                              <div className="flex h-4 bg-slate-200 rounded-full overflow-hidden mb-4 shadow-inner">
                                <div style={{width: `${passPercent}%`}} className="bg-green-500 transition-all duration-1000"></div>
                                <div style={{width: `${failPercent}%`}} className="bg-red-500 transition-all duration-1000"></div>
                                <div style={{width: `${nonePercent}%`}} className="bg-amber-400 transition-all duration-1000"></div>
                              </div>
                              
                              <div className="flex justify-between text-xs font-black">
                                <div className="text-green-600 flex items-center gap-1"><div className="w-2 h-2 rounded-full bg-green-500"></div>합격 {stat.pass}명 ({passPercent}%)</div>
                                <div className="text-red-600 flex items-center gap-1"><div className="w-2 h-2 rounded-full bg-red-500"></div>불합격 {stat.fail}명 ({failPercent}%)</div>
                                <div className="text-amber-600 flex items-center gap-1"><div className="w-2 h-2 rounded-full bg-amber-400"></div>미응시 {stat.none}명</div>
                              </div>
                            </div>
                          );
                        })}
                      </div>
                    </section>

                    <div className="grid grid-cols-1 lg:grid-cols-2 gap-10">
                      
                      {/* SECTION 2: 조직별 합격/현황 */}
                      <section>
                        <h3 className="text-lg font-black text-slate-800 mb-6 flex items-center gap-2"><Building size={20} className="text-teal-600"/> 본부 및 팀별 종합 응시 현황</h3>
                        <div className="bg-white border border-slate-200 rounded-2xl overflow-hidden shadow-sm">
                          <div className="divide-y divide-slate-100">
                            {Object.entries(reportData.orgStats).map(([divName, divData], i) => {
                              const passRate = Math.round((divData.pass / divData.total) * 100) || 0;
                              return (
                                <div key={i} className="p-5 hover:bg-slate-50 transition-colors">
                                  <div className="flex justify-between items-end mb-3">
                                    <div>
                                      <h4 className="font-black text-slate-800 text-sm">{divName}</h4>
                                      <p className="text-[10px] text-slate-400 font-bold mt-1">총 인원: {divData.total}명 | 합격: {divData.pass}명 | 불합격: {divData.fail}명</p>
                                    </div>
                                    <div className={`text-xl font-black ${passRate >= 80 ? 'text-green-600' : passRate >= 50 ? 'text-amber-500' : 'text-red-500'}`}>
                                      {passRate}%
                                    </div>
                                  </div>
                                  {/* 본부 합격률 프로그레스 바 */}
                                  <div className="w-full bg-slate-100 rounded-full h-1.5 mb-4">
                                    <div className={`h-1.5 rounded-full ${passRate >= 80 ? 'bg-green-500' : passRate >= 50 ? 'bg-amber-400' : 'bg-red-500'}`} style={{ width: `${passRate}%` }}></div>
                                  </div>

                                  {/* 팀별 세부 현황 */}
                                  {Object.keys(divData.teams).length > 0 && divData.teams['팀없음']?.total !== divData.total && (
                                    <div className="bg-slate-50 rounded-xl p-3 border border-slate-100 space-y-2 mt-2">
                                      {Object.entries(divData.teams).map(([teamName, teamData], j) => {
                                        if (teamName === '팀없음') return null;
                                        const teamPassRate = Math.round((teamData.pass / teamData.total) * 100) || 0;
                                        return (
                                          <div key={j} className="flex items-center gap-3 text-xs">
                                            <span className="w-24 truncate text-slate-600 font-bold" title={teamName}>↳ {teamName}</span>
                                            <div className="flex-1 bg-white border border-slate-200 rounded-full h-2 overflow-hidden">
                                              <div className="bg-blue-400 h-full" style={{ width: `${teamPassRate}%` }}></div>
                                            </div>
                                            <span className="w-8 text-right font-black text-slate-500">{teamPassRate}%</span>
                                          </div>
                                        )
                                      })}
                                    </div>
                                  )}
                                </div>
                              );
                            })}
                          </div>
                        </div>
                      </section>

                      {/* SECTION 3: 과목별 점수 분석 (시뮬레이션) */}
                      <section>
                        <h3 className="text-lg font-black text-slate-800 mb-6 flex items-center gap-2"><PieChart size={20} className="text-teal-600"/> 과목별 점수 분석 (평균 성취도)</h3>
                        <div className="bg-slate-800 text-white rounded-2xl p-8 shadow-md relative overflow-hidden">
                          {/* 백그라운드 디자인 요소 */}
                          <div className="absolute top-0 right-0 w-64 h-64 bg-teal-500/10 rounded-full blur-3xl -mr-20 -mt-20"></div>
                          <div className="absolute bottom-0 left-0 w-40 h-40 bg-blue-500/10 rounded-full blur-3xl -ml-10 -mb-10"></div>
                          
                          <p className="text-[10px] text-teal-300 font-black tracking-widest uppercase mb-8 relative z-10">※ 종합 합격률 기반 카테고리별 성취도 지표</p>
                          
                          <div className="space-y-6 relative z-10">
                            {reportData.mockSubjects.map((sub, i) => (
                              <div key={i}>
                                <div className="flex justify-between items-end mb-2">
                                  <span className="text-sm font-bold text-slate-200">{sub.name}</span>
                                  <span className="text-lg font-black text-white">{sub.score} <span className="text-xs text-slate-400 font-medium">점</span></span>
                                </div>
                                <div className="w-full bg-slate-700 rounded-full h-2 shadow-inner overflow-hidden">
                                  <div 
                                    className={`h-full rounded-full transition-all duration-1000 ${sub.score >= 90 ? 'bg-gradient-to-r from-teal-400 to-green-400' : sub.score >= 70 ? 'bg-gradient-to-r from-blue-400 to-indigo-400' : 'bg-gradient-to-r from-amber-400 to-orange-400'}`} 
                                    style={{ width: `${sub.score}%` }}
                                  ></div>
                                </div>
                              </div>
                            ))}
                          </div>

                          <div className="mt-8 pt-6 border-t border-white/10 relative z-10">
                            <div className="flex items-start gap-3 bg-white/5 p-4 rounded-xl backdrop-blur-sm border border-white/10">
                              <Sparkles size={20} className="text-teal-300 shrink-0 mt-0.5" />
                              <p className="text-xs text-slate-300 font-medium leading-relaxed">
                                <span className="font-bold text-white">AI 인사이트:</span> 현재 응시자들은 전반적으로 '{reportData.mockSubjects.reduce((max, obj) => obj.score > max.score ? obj : max, reportData.mockSubjects[0]).name}' 부문에서 가장 높은 이해도를 보이고 있으며, 상대적으로 '{reportData.mockSubjects.reduce((min, obj) => obj.score < min.score ? obj : min, reportData.mockSubjects[0]).name}' 부문의 보완이 필요할 수 있습니다.
                              </p>
                            </div>
                          </div>
                        </div>
                      </section>

                    </div>
                  </div>
                )}
              </div>
            )}
          </div>
        )}

        {/* TAB 3 : AI MAIL DRAFT PAGE */}
        {activeTab === 'aimail' && (
          <div className="print:hidden space-y-6 animate-in fade-in duration-300">
            {/* Stepper Header */}
            <div className="bg-white rounded-3xl border border-slate-200 shadow-sm p-6 flex flex-col md:flex-row md:items-center justify-between gap-4">
              <div className="flex items-center gap-3 text-indigo-600 font-black text-lg">
                <Bot size={28} /> AI 조직별 메일 자동분류
              </div>
              <div className="flex flex-wrap items-center gap-2 text-sm font-bold">
                <div className={`px-3 py-1.5 rounded-full ${aiStep >= 1 ? 'bg-indigo-100 text-indigo-700' : 'text-slate-400'}`}>1. 대상월 선택</div>
                <ArrowRight size={16} className="text-slate-300" />
                <div className={`px-3 py-1.5 rounded-full ${aiStep >= 2 ? 'bg-indigo-100 text-indigo-700' : 'text-slate-400'}`}>2. 수신자 확인</div>
                <ArrowRight size={16} className="text-slate-300" />
                <div className={`px-3 py-1.5 rounded-full ${aiStep === 3 ? 'bg-indigo-100 text-indigo-700' : 'text-slate-400'}`}>3. 메일 초안 생성</div>
              </div>
            </div>

            {/* Step 1 */}
            {aiStep === 1 && (
              <div className="bg-white rounded-3xl border border-slate-200 shadow-sm p-8 space-y-6 animate-in slide-in-from-right-4 duration-300">
                <div className="space-y-2">
                  <label className="text-sm font-black text-slate-800">분석할 대상 응시년월 선택</label>
                  <p className="text-xs text-slate-500 mb-4">어떤 연월에 응시한 대상자들의 메일 초안을 만들지 선택해주세요.</p>
                  <div className="flex flex-col sm:flex-row items-start sm:items-center gap-4">
                    <input type="month" className="w-full sm:w-64 p-4 bg-slate-50 border border-slate-200 rounded-xl text-base font-bold focus:ring-2 focus:ring-indigo-200 outline-none" value={aiSelectedDate} onChange={(e) => setAiSelectedDate(e.target.value)} />
                    <button 
                      onClick={() => setAiStep(2)} 
                      disabled={!aiSelectedDate || Object.keys(aiGroupedData).length === 0}
                      className="w-full sm:w-auto px-8 py-4 bg-indigo-600 text-white rounded-xl font-black text-sm hover:bg-indigo-700 shadow-md transition-all flex items-center justify-center gap-2 disabled:opacity-50 disabled:cursor-not-allowed"
                    >
                      다음 단계로 <ArrowRight size={18} />
                    </button>
                  </div>
                </div>

                {aiSelectedDate && (
                  <div className="mt-8 border-t border-slate-100 pt-6">
                    <h4 className="font-bold text-sm text-slate-700 mb-4">해당 월 응시자 미리보기 (총 {Object.values(aiGroupedData).flat().length}명)</h4>
                    {Object.keys(aiGroupedData).length > 0 ? (
                      <div className="flex flex-wrap gap-2">
                        {Object.values(aiGroupedData).flat().map((c) => (
                          <div key={c.id} className="bg-slate-50 border border-slate-200 px-3 py-1.5 rounded-lg flex items-center gap-2 text-xs">
                            <span className="font-bold text-slate-700">{c.name}</span>
                            <span className="text-slate-400">({c.division} {c.team})</span>
                            <span className={`font-black ${getScoreForDate(c, aiSelectedDate) === '합격' ? 'text-green-600' : 'text-red-500'}`}>{getScoreForDate(c, aiSelectedDate)}</span>
                          </div>
                        ))}
                      </div>
                    ) : (
                      <div className="text-sm text-slate-500 p-4 bg-slate-50 rounded-xl text-center">선택하신 년월에 해당하는 응시 데이터가 없습니다.</div>
                    )}
                  </div>
                )}
              </div>
            )}

            {/* Step 2 */}
            {aiStep === 2 && (
              <div className="bg-white rounded-3xl border border-slate-200 shadow-sm p-8 space-y-6 animate-in slide-in-from-right-4 duration-300">
                <div className="flex flex-col md:flex-row md:items-center justify-between border-b border-slate-100 pb-4 gap-4">
                  <div>
                    <h3 className="text-lg font-black text-slate-800">조직별 수신자 확인</h3>
                    <p className="text-sm text-slate-500 mt-1">총 {Object.keys(aiGroupedData).length}개의 조직으로 자동 분류되었습니다. (관리자 탭의 리더 정보가 자동 반영되었습니다)</p>
                  </div>
                  <div className="flex gap-2">
                    <button onClick={() => setAiStep(1)} className="px-4 py-2 bg-slate-100 hover:bg-slate-200 text-slate-600 rounded-xl font-bold text-sm transition-all flex items-center gap-1"><ArrowLeft size={16} /> 이전</button>
                    <button onClick={handleGenerateAiDrafts} disabled={isAiGenerating} className="px-6 py-2 bg-gradient-to-r from-indigo-600 to-purple-600 text-white rounded-xl font-black text-sm hover:opacity-90 shadow-lg shadow-indigo-200 transition-all flex items-center gap-2">
                      {isAiGenerating ? <Loader2 size={16} className="animate-spin" /> : <Sparkles size={16} />} 
                      AI 메일 초안 생성 (자동 작성)
                    </button>
                  </div>
                </div>

                <div className="grid grid-cols-1 md:grid-cols-2 gap-6">
                  {Object.entries(aiGroupedData).map(([key, members], i) => {
                    const [div, team] = key.split('|||');
                    const title = `${div !== '소속없음' ? div : ''} ${team !== '팀없음' ? team : ''}`.trim();
                    const emails = aiEmails[key] || { head: '', leader: '' };
                    
                    return (
                      <div key={i} className="bg-slate-50 p-5 rounded-2xl border border-slate-200 space-y-4">
                        <div className="font-black text-indigo-800 flex items-center gap-2 pb-2 border-b border-indigo-100"><Building size={16} /> {title} <span className="text-xs bg-indigo-100 text-indigo-700 px-2 py-0.5 rounded-full">{members.length}명</span></div>
                        
                        <div className="space-y-3">
                          <div className="flex items-center gap-2">
                            <label className="w-16 text-xs font-bold text-slate-500">본부장 CC</label>
                            <input type="text" placeholder="이메일 입력 (예: head@okestro.com)" className="flex-1 p-2 text-xs bg-white border border-slate-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-100" value={emails.head} onChange={(e) => setAiEmails(prev => ({...prev, [key]: {...prev[key], head: e.target.value}}))} />
                          </div>
                          <div className="flex items-center gap-2">
                            <label className="w-16 text-xs font-bold text-slate-500">팀장 To</label>
                            <input type="text" placeholder="이메일 입력 (예: leader@okestro.com)" className="flex-1 p-2 text-xs bg-white border border-slate-200 rounded-lg outline-none focus:ring-2 focus:ring-indigo-100" value={emails.leader} onChange={(e) => setAiEmails(prev => ({...prev, [key]: {...prev[key], leader: e.target.value}}))} />
                          </div>
                        </div>

                        <div className="bg-white p-3 rounded-xl border border-slate-100">
                          <p className="text-[10px] font-black text-slate-400 mb-2">포함된 응시자 내역</p>
                          <div className="flex flex-wrap gap-1.5">
                            {members.map(m => (
                              <span key={m.id} className="text-xs bg-slate-100 border border-slate-200 text-slate-600 px-2 py-1 rounded-md">{m.name} <span className={`font-black ${getScoreForDate(m, aiSelectedDate) === '합격' ? 'text-green-600' : 'text-red-500'}`}>({getScoreForDate(m, aiSelectedDate)})</span></span>
                            ))}
                          </div>
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            )}

            {/* Step 3 */}
            {aiStep === 3 && (
              <div className="bg-white rounded-3xl border border-slate-200 shadow-sm p-8 space-y-6 animate-in slide-in-from-bottom-8 duration-500">
                <div className="flex items-center justify-between border-b border-slate-100 pb-4">
                  <div>
                    <h3 className="text-lg font-black text-indigo-700 flex items-center gap-2"><Sparkles size={20} /> AI 메일 초안 작성 완료</h3>
                    <p className="text-sm text-slate-500 mt-1">작성된 내용을 확인하고 바로 복사하여 메일 전송에 활용하세요.</p>
                  </div>
                  <button onClick={() => setAiStep(1)} className="px-4 py-2 bg-slate-100 hover:bg-slate-200 text-slate-600 rounded-xl font-bold text-sm transition-all">처음으로</button>
                </div>

                <div className="grid grid-cols-1 xl:grid-cols-2 gap-6">
                  {Object.entries(aiDrafts).map(([key, draftInfo], i) => {
                    const [div, team] = key.split('|||');
                    const title = `${div !== '소속없음' ? div : ''} ${team !== '팀없음' ? team : ''}`.trim();
                    
                    return (
                      <div key={i} className="bg-white rounded-2xl border border-slate-200 shadow-sm flex flex-col overflow-hidden">
                        <div className="bg-slate-800 p-4 text-white flex justify-between items-center">
                          <div className="font-bold text-sm truncate">{title} 메일 초안</div>
                        </div>
                        <div className="p-5 bg-slate-50 flex-1 space-y-3">
                          <div className="flex items-center gap-2 bg-white border border-slate-200 rounded-lg p-2.5">
                            <span className="text-xs font-black text-slate-500 w-10 text-center bg-slate-100 rounded py-1">수신</span>
                            <input type="text" readOnly className="flex-1 text-sm font-bold text-slate-700 outline-none bg-transparent" value={draftInfo.to} />
                            <button onClick={() => copyToClipboard(draftInfo.to, `to_${key}`)} className="text-slate-400 hover:text-indigo-600 transition-colors p-1" title="수신 복사">
                              {copiedTarget === `to_${key}` ? <Check size={16} className="text-green-600"/> : <Copy size={16} />}
                            </button>
                          </div>
                          <div className="flex items-center gap-2 bg-white border border-slate-200 rounded-lg p-2.5">
                            <span className="text-xs font-black text-slate-500 w-10 text-center bg-slate-100 rounded py-1">참조</span>
                            <input type="text" readOnly className="flex-1 text-sm font-bold text-slate-700 outline-none bg-transparent" value={draftInfo.cc} />
                            <button onClick={() => copyToClipboard(draftInfo.cc, `cc_${key}`)} className="text-slate-400 hover:text-indigo-600 transition-colors p-1" title="참조 복사">
                              {copiedTarget === `cc_${key}` ? <Check size={16} className="text-green-600"/> : <Copy size={16} />}
                            </button>
                          </div>
                          <div className="flex items-center gap-2 bg-white border border-slate-200 rounded-lg p-2.5">
                            <span className="text-xs font-black text-slate-500 w-10 text-center bg-slate-100 rounded py-1">제목</span>
                            <input type="text" readOnly className="flex-1 text-sm font-bold text-slate-700 outline-none bg-transparent" value={draftInfo.subject} />
                            <button onClick={() => copyToClipboard(draftInfo.subject, `sub_${key}`)} className="text-slate-400 hover:text-indigo-600 transition-colors p-1" title="제목 복사">
                              {copiedTarget === `sub_${key}` ? <Check size={16} className="text-green-600"/> : <Copy size={16} />}
                            </button>
                          </div>
                          
                          <div className="relative pt-2">
                            <span className="absolute left-0 -top-1 text-[10px] font-black text-slate-400 uppercase tracking-widest">메일 본문</span>
                            <textarea readOnly className="w-full h-48 mt-4 p-4 bg-white border border-slate-200 rounded-xl text-sm font-medium text-slate-700 outline-none resize-none leading-relaxed" value={draftInfo.body} />
                            <button onClick={() => copyToClipboard(draftInfo.body, `body_${key}`)} className="absolute top-6 right-2 bg-slate-100 border border-slate-200 hover:bg-indigo-50 hover:text-indigo-600 px-3 py-1.5 rounded-lg text-xs font-bold transition-all flex items-center gap-1.5 shadow-sm">
                              {copiedTarget === `body_${key}` ? <Check size={14} className="text-green-600"/> : <Copy size={14} />} 본문 복사
                            </button>
                          </div>
                        </div>
                      </div>
                    );
                  })}
                </div>
              </div>
            )}
          </div>
        )}

      </div>

      {/* 사용자 수정/추가 모달 (프린트 시 숨김) */}
      {selectedUser && (
        <div 
          className="print:hidden fixed inset-0 bg-slate-900/60 backdrop-blur-sm z-[100] flex items-center justify-center p-4"
          onMouseDown={handleCloseModal}
        >
          <div 
            className="bg-white rounded-[2rem] shadow-2xl w-full max-w-4xl max-h-[90vh] overflow-y-auto animate-in fade-in zoom-in duration-300 border border-white/20"
            onMouseDown={(e) => e.stopPropagation()}
          >
            <div className="px-8 py-6 bg-slate-50 border-b border-slate-100 flex items-center justify-between sticky top-0 z-10">
              <div><h2 className="text-xl font-black text-slate-800">{selectedUser.isNew ? "새 대상자 등록" : "대상자 상세 정보 수정"}</h2><p className="text-xs font-bold text-slate-400 mt-1">ID #{selectedUser.id}</p></div>
              <button onClick={handleCloseModal} className="w-10 h-10 bg-white rounded-full flex items-center justify-center text-slate-400 hover:text-red-500 hover:shadow-md transition-all border border-slate-100"><XCircle size={24} /></button>
            </div>
            <div className="p-8 grid grid-cols-1 md:grid-cols-2 gap-8">
              <div className="space-y-6">
                <div className="flex items-center gap-2 text-slate-800 font-bold border-b border-slate-100 pb-2"><Users size={18} className="text-blue-600"/> 기본 인적사항</div>
                <div className="grid grid-cols-2 gap-4">
                  <div className="space-y-2"><label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">이름</label><input type="text" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold focus:ring-2 focus:ring-blue-100 outline-none" value={selectedUser.name} onChange={(e) => handleUpdateLocal('name', e.target.value)} /></div>
                  <div className="space-y-2">
                    <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">입사년월</label>
                    <div className="relative"><Calendar size={14} className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" /><input type="month" className="w-full pl-9 p-3 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold focus:ring-2 focus:ring-blue-100 outline-none" value={selectedUser.hireDate} onChange={(e) => handleUpdateLocal('hireDate', e.target.value)} /></div>
                  </div>
                  <div className="space-y-2 col-span-2">
                    <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">이메일</label>
                    <div className="flex items-stretch">
                      <div className="relative flex-1"><Mail size={14} className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" /><input type="text" placeholder="아이디" className="w-full pl-9 p-3 bg-slate-50 border border-slate-200 rounded-l-xl text-sm font-bold focus:ring-2 focus:ring-blue-100 outline-none border-r-0" value={(selectedUser.email || "").replace(/@okestro\.com$/, '')} onChange={(e) => { const idOnly = e.target.value.replace(/@.*$/, ''); handleUpdateLocal('email', idOnly ? `${idOnly}@okestro.com` : ""); }} /></div>
                      <div className="flex items-center px-4 bg-slate-100 border border-slate-200 rounded-r-xl text-sm font-bold text-slate-500">@okestro.com</div>
                    </div>
                  </div>
                  <div className="space-y-2 col-span-2">
                    <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">회사 (구분)</label>
                    <div className="relative">
                      <Building size={14} className="absolute left-3 top-1/2 -translate-y-1/2 text-slate-400" />
                      <select className="w-full pl-9 p-3 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold focus:ring-2 focus:ring-blue-100 outline-none appearance-none" value={selectedUser.company || ""} onChange={(e) => handleUpdateLocal('company', e.target.value)}>
                        <option value="">회사를 선택하세요</option>
                        {(orgSettings.companies || []).map((comp, i) => <option key={i} value={comp}>{comp}</option>)}
                      </select>
                    </div>
                  </div>
                  <div className="space-y-2 col-span-2">
                    <div className="flex items-center justify-between">
                      <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">소속 본부 / 팀</label>
                      <button onClick={() => { handleCloseModal(); setActiveTab('admin'); }} className="flex items-center gap-1 text-[10px] font-bold text-blue-600 hover:underline"><Settings size={12} /> 관리자 메뉴에서 설정</button>
                    </div>
                    <div className="flex gap-2">
                      <select className="w-1/2 p-3 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold focus:ring-2 focus:ring-blue-100 outline-none disabled:opacity-50" value={selectedUser.division || ""} onChange={(e) => handleUpdateLocal('division', e.target.value)} disabled={!selectedUser.company}>
                        <option value="">{selectedUser.company ? "본부 선택" : "회사를 먼저 선택"}</option>
                        {(orgSettings.divisions?.[selectedUser.company] || []).map((div, i) => <option key={i} value={div}>{div}</option>)}
                      </select>
                      <select className="w-1/2 p-3 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold focus:ring-2 focus:ring-blue-100 outline-none disabled:opacity-50" value={selectedUser.team || ""} onChange={(e) => handleUpdateLocal('team', e.target.value)} disabled={!selectedUser.division}>
                        <option value="">{selectedUser.division ? "팀 선택" : "본부를 먼저 선택"}</option>
                        {(orgSettings.teams?.[selectedUser.division] || []).map((t, i) => <option key={i} value={t}>{t}</option>)}
                      </select>
                    </div>
                  </div>
                  
                  <div className="space-y-2 col-span-2 pt-2 border-t border-slate-100 mt-2">
                    <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest flex items-center gap-1">
                      <Mail size={12}/> 직책자 이메일 (관리자 설정 자동 연동)
                    </label>
                    <div className="flex gap-2">
                      <div className="relative flex-1">
                        <span className="absolute left-3 top-1/2 -translate-y-1/2 text-[10px] font-black text-blue-500 bg-blue-50 px-1.5 py-0.5 rounded">본부장</span>
                        <input type="text" placeholder="본부 선택 시 자동 입력됨" className="w-full pl-16 p-3 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold focus:ring-2 focus:ring-blue-100 outline-none" value={selectedUser.headEmail || ""} onChange={(e) => handleUpdateLocal('headEmail', e.target.value)} />
                      </div>
                      <div className="relative flex-1">
                        <span className="absolute left-3 top-1/2 -translate-y-1/2 text-[10px] font-black text-purple-500 bg-purple-50 px-1.5 py-0.5 rounded">팀장</span>
                        <input type="text" placeholder="팀 선택 시 자동 입력됨" className="w-full pl-14 p-3 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold focus:ring-2 focus:ring-blue-100 outline-none" value={selectedUser.leaderEmail || ""} onChange={(e) => handleUpdateLocal('leaderEmail', e.target.value)} />
                      </div>
                    </div>
                  </div>

                </div>
                <div className="space-y-2 pt-4"><label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">사유 / 비고</label><input type="text" className="w-full p-3 bg-amber-50/50 border border-amber-100 rounded-xl text-sm font-bold focus:ring-2 focus:ring-amber-100 outline-none" placeholder="면제 사유 등 기타 비고사항" value={selectedUser.reason} onChange={(e) => handleUpdateLocal('reason', e.target.value)} /></div>
              </div>

              <div className="space-y-6">
                <div className="flex items-center justify-between border-b border-slate-100 pb-2">
                  <div className="flex items-center gap-2 text-slate-800 font-bold"><CheckCircle size={18} className="text-green-600"/> 테스트 및 이력</div>
                  <select className="p-1.5 px-3 bg-white border border-slate-200 rounded-lg font-black text-xs shadow-sm outline-none text-blue-600" value={selectedUser.finalStatus || ""} onChange={(e) => handleUpdateLocal('finalStatus', e.target.value)}><option value="">최종 상태 선택</option><option value="합격">합격</option><option value="불합격">불합격</option><option value="미응시">미응시</option><option value="면제">면제</option></select>
                </div>
                <div className="space-y-3">
                  <label className="text-[10px] font-black text-slate-400 uppercase tracking-widest">응시현황 (1~3차)</label>
                  <div className="grid grid-cols-3 gap-3">
                    {[0, 1, 2].map((idx) => {
                      const isDisabled = idx > 0 && !(selectedUser.history && selectedUser.history[idx - 1]);
                      
                      return (
                        <div key={idx} className={`space-y-1.5 p-2 rounded-xl border transition-all ${isDisabled ? 'bg-slate-50 border-slate-100 opacity-50 grayscale pointer-events-none' : 'bg-slate-50/50 border-slate-200'}`}>
                          <span className="text-[9px] text-slate-500 font-bold px-1">
                            {idx + 1}회차 결과 {isDisabled && <span className="text-[8px] text-red-400 font-medium ml-1">(이전 회차 필요)</span>}
                          </span>
                          <select disabled={isDisabled} className={`w-full p-2 rounded-lg text-xs font-black border outline-none ${selectedUser.history && selectedUser.history[idx] === "합격" ? "bg-green-50 border-green-200 text-green-700" : selectedUser.history && selectedUser.history[idx] === "불합격" ? "bg-red-50 border-red-200 text-red-700" : selectedUser.history && selectedUser.history[idx] === "미응시" ? "bg-amber-50 border-amber-200 text-amber-700" : "bg-white border-slate-200 text-slate-600"}`} value={selectedUser.history ? selectedUser.history[idx] : ""} onChange={(e) => handleUpdateLocal(`history_${idx}`, e.target.value)}><option value="">결과 없음</option><option value="합격">합격</option><option value="불합격">불합격</option><option value="미응시">미응시</option></select>
                          <input type="month" disabled={isDisabled} className="w-full mt-1 p-2 text-[10px] font-bold text-slate-500 rounded-lg bg-white border border-slate-200 outline-none focus:ring-2 focus:ring-blue-100 disabled:bg-slate-50 disabled:text-slate-400" value={selectedUser.historyDates ? selectedUser.historyDates[idx] : ""} onChange={(e) => handleUpdateLocal(`historyDate_${idx}`, e.target.value)} title="응시 년월 지정" />
                        </div>
                      );
                    })}
                  </div>
                </div>
                
                <div className="space-y-4 pt-4 border-t border-slate-100">
                  <div className="flex items-center justify-between mb-2">
                    <div className="flex items-center gap-2 text-slate-800 font-bold"><BarChart2 size={18} className="text-teal-600"/> 과목별 평가 점수</div>
                  </div>

                  <div className="flex gap-2 mb-4">
                    <input 
                      type="text" 
                      className="flex-1 p-2.5 bg-slate-50 border border-slate-200 rounded-lg text-sm font-bold focus:ring-2 focus:ring-teal-100 outline-none" 
                      placeholder="새로운 평가 과목명 입력" 
                      value={newSubj} 
                      onChange={(e) => setNewSubj(e.target.value)} 
                      onKeyDown={(e) => {
                        if (e.key === 'Enter' && newSubj.trim()) {
                          if (!modalSubjects.includes(newSubj.trim())) setModalSubjects([...modalSubjects, newSubj.trim()]);
                          setNewSubj("");
                        }
                      }} 
                    />
                    <button type="button" onClick={() => {
                      if (newSubj.trim() && !modalSubjects.includes(newSubj.trim())) {
                        setModalSubjects([...modalSubjects, newSubj.trim()]);
                        setNewSubj("");
                      }
                    }} className="px-5 py-2.5 bg-teal-600 text-white rounded-lg text-xs font-bold hover:bg-teal-700 transition-all shadow-sm whitespace-nowrap">과목 추가</button>
                  </div>
                  
                  <div className="grid grid-cols-2 lg:grid-cols-3 gap-3 bg-slate-50 p-4 rounded-2xl border border-slate-100">
                    {modalSubjects.map((sub, i) => (
                      <div key={i} className="space-y-1.5 relative group">
                        <div className="flex items-center justify-between">
                          <label className="text-[10px] font-black text-slate-500 tracking-wide truncate block" title={sub}>{sub}</label>
                          <button type="button" onClick={() => setModalSubjects(modalSubjects.filter(s => s !== sub))} className="text-slate-300 hover:text-red-500 transition-colors opacity-0 group-hover:opacity-100" title="과목 삭제"><XCircle size={14}/></button>
                        </div>
                        <div className="relative">
                          <input 
                            type="number" 
                            min="0" 
                            max="100" 
                            className="w-full p-2.5 pr-8 bg-white border border-slate-200 rounded-lg text-sm font-bold focus:ring-2 focus:ring-teal-100 outline-none transition-all shadow-sm" 
                            value={selectedUser.scores?.[sub] || ""} 
                            onChange={(e) => handleUpdateScore(sub, e.target.value)} 
                            placeholder="점수입력" 
                          />
                          <span className="absolute right-3 top-1/2 -translate-y-1/2 text-[10px] font-black text-slate-300">점</span>
                        </div>
                      </div>
                    ))}
                    {modalSubjects.length === 0 && (
                      <div className="col-span-full text-xs font-bold text-slate-400 text-center py-4">등록된 평가 과목이 없습니다. 과목을 추가해주세요.</div>
                    )}
                  </div>
                </div>

                <div className="space-y-4 pt-4 border-t border-slate-100">
                  <div className="space-y-2"><label className="flex items-center gap-1.5 text-[10px] font-black text-slate-400 uppercase tracking-widest"><MessageSquare size={12} /> 아카데미 공유사항</label><textarea className="w-full p-3 bg-blue-50/30 border border-blue-100 rounded-xl text-sm font-medium min-h-[60px] outline-none focus:ring-2 focus:ring-blue-100" value={selectedUser.academyNotes || ""} onChange={(e) => handleUpdateLocal('academyNotes', e.target.value)} /></div>
                  <div className="space-y-2"><label className="flex items-center gap-1.5 text-[10px] font-black text-slate-400 uppercase tracking-widest"><MessageSquare size={12} /> 인사팀 공유사항</label><textarea className="w-full p-3 bg-purple-50/30 border border-purple-100 rounded-xl text-sm font-medium min-h-[60px] outline-none focus:ring-2 focus:ring-purple-100" value={selectedUser.hrNotes || ""} onChange={(e) => handleUpdateLocal('hrNotes', e.target.value)} /></div>
                </div>
              </div>
            </div>
            <div className="px-8 py-5 bg-slate-50 border-t border-slate-100 flex items-center justify-between rounded-b-[2rem]">
              <div className="flex items-center gap-2">
                {autoSaveStatus === 'typing' && <span className="text-[11px] font-bold text-slate-400 animate-pulse">수정 중...</span>}
                {autoSaveStatus === 'saving' && <><Loader2 size={14} className="animate-spin text-blue-600" /><span className="text-[11px] font-black text-blue-600 uppercase">자동 저장 중...</span></>}
                {autoSaveStatus === 'saved' && <><CheckCircle size={14} className="text-green-600" /><span className="text-[11px] font-black text-green-600 uppercase">모든 변경사항 저장됨</span></>}
              </div>
              <div className="flex gap-3">
                <button onClick={handleCloseModal} className="px-8 py-3 bg-slate-800 text-white rounded-xl font-black text-sm hover:bg-slate-900 shadow-md transition-all">닫기</button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* 🚀 조직 직접 추가 모달 */}
      {isOrgModalOpen && (
        <div 
          className="print:hidden fixed inset-0 bg-slate-900/60 backdrop-blur-sm z-[150] flex items-center justify-center p-4"
          onMouseDown={() => setIsOrgModalOpen(false)}
        >
          <div 
            className="bg-white rounded-3xl shadow-2xl w-full max-w-md animate-in zoom-in duration-200 overflow-hidden"
            onMouseDown={(e) => e.stopPropagation()}
          >
            <div className="px-6 py-4 border-b border-slate-100 flex justify-between items-center bg-slate-50">
              <h3 className="text-lg font-black text-slate-800 flex items-center gap-2"><Building size={20} className="text-blue-600"/> 조직 개별 등록</h3>
              <button onClick={() => setIsOrgModalOpen(false)} className="text-slate-400 hover:text-red-500 transition-all"><XCircle size={24}/></button>
            </div>
            <div className="p-6 space-y-6">
              <div className="flex bg-slate-100 p-1 rounded-xl">
                <button onClick={() => setOrgModalType('company')} className={`flex-1 py-2 text-sm font-bold rounded-lg transition-all ${orgModalType === 'company' ? 'bg-white text-blue-600 shadow-sm' : 'text-slate-500 hover:text-slate-700'}`}>회사 추가</button>
                <button onClick={() => setOrgModalType('division')} className={`flex-1 py-2 text-sm font-bold rounded-lg transition-all ${orgModalType === 'division' ? 'bg-white text-blue-600 shadow-sm' : 'text-slate-500 hover:text-slate-700'}`}>본부 추가</button>
                <button onClick={() => setOrgModalType('team')} className={`flex-1 py-2 text-sm font-bold rounded-lg transition-all ${orgModalType === 'team' ? 'bg-white text-blue-600 shadow-sm' : 'text-slate-500 hover:text-slate-700'}`}>팀 추가</button>
              </div>

              {orgModalType === 'company' && (
                <div className="space-y-4 animate-in fade-in">
                  <div>
                    <label className="text-xs font-black text-slate-500 mb-1 block">새로운 회사명</label>
                    <input type="text" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold focus:ring-2 focus:ring-blue-100 outline-none" placeholder="회사명 입력" value={orgModalForm.company} onChange={e => setOrgModalForm({...orgModalForm, company: e.target.value})} onKeyDown={e => e.key === 'Enter' && handleOrgModalSave()} />
                  </div>
                </div>
              )}
              {orgModalType === 'division' && (
                <div className="space-y-4 animate-in fade-in">
                  <div>
                    <label className="text-xs font-black text-slate-500 mb-1 block">소속 회사 선택</label>
                    <select className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold focus:ring-2 focus:ring-blue-100 outline-none" value={orgModalForm.company} onChange={e => setOrgModalForm({...orgModalForm, company: e.target.value})}>
                      <option value="">회사 선택</option>
                      {(localOrg?.companies || []).map(c => <option key={c} value={c}>{c}</option>)}
                    </select>
                  </div>
                  <div>
                    <label className="text-xs font-black text-slate-500 mb-1 block">새로운 본부명</label>
                    <input type="text" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold focus:ring-2 focus:ring-blue-100 outline-none" placeholder="본부명 입력" value={orgModalForm.division} onChange={e => setOrgModalForm({...orgModalForm, division: e.target.value})} onKeyDown={e => e.key === 'Enter' && handleOrgModalSave()} />
                  </div>
                  <div className="grid grid-cols-2 gap-3 pt-2 border-t border-slate-100">
                    <div>
                      <label className="text-[10px] font-black text-slate-400 mb-1 block uppercase">본부장 성명 (선택)</label>
                      <input type="text" className="w-full p-2.5 bg-slate-50 border border-slate-200 rounded-lg text-sm font-bold outline-none focus:ring-2 focus:ring-blue-100" placeholder="이름" value={orgModalForm.leaderName} onChange={e => setOrgModalForm({...orgModalForm, leaderName: e.target.value})} />
                    </div>
                    <div>
                      <label className="text-[10px] font-black text-slate-400 mb-1 block uppercase">본부장 이메일 (선택)</label>
                      <input type="text" className="w-full p-2.5 bg-slate-50 border border-slate-200 rounded-lg text-sm font-bold outline-none focus:ring-2 focus:ring-blue-100" placeholder="이메일" value={orgModalForm.leaderEmail} onChange={e => setOrgModalForm({...orgModalForm, leaderEmail: e.target.value})} />
                    </div>
                  </div>
                </div>
              )}
              {orgModalType === 'team' && (
                <div className="space-y-4 animate-in fade-in">
                  <div className="grid grid-cols-2 gap-3">
                    <div>
                      <label className="text-xs font-black text-slate-500 mb-1 block">소속 회사</label>
                      <select className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold focus:ring-2 focus:ring-blue-100 outline-none" value={orgModalForm.company} onChange={e => setOrgModalForm({...orgModalForm, company: e.target.value, division: ''})}>
                        <option value="">회사 선택</option>
                        {(localOrg?.companies || []).map(c => <option key={c} value={c}>{c}</option>)}
                      </select>
                    </div>
                    <div>
                      <label className="text-xs font-black text-slate-500 mb-1 block">소속 본부</label>
                      <select className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold focus:ring-2 focus:ring-blue-100 outline-none disabled:opacity-50" disabled={!orgModalForm.company} value={orgModalForm.division} onChange={e => setOrgModalForm({...orgModalForm, division: e.target.value})}>
                        <option value="">본부 선택</option>
                        {(localOrg?.divisions?.[orgModalForm.company] || []).map(d => <option key={d} value={d}>{d}</option>)}
                      </select>
                    </div>
                  </div>
                  <div>
                    <label className="text-xs font-black text-slate-500 mb-1 block">새로운 팀명</label>
                    <input type="text" className="w-full p-3 bg-slate-50 border border-slate-200 rounded-xl text-sm font-bold focus:ring-2 focus:ring-blue-100 outline-none" placeholder="팀명 입력" value={orgModalForm.team} onChange={e => setOrgModalForm({...orgModalForm, team: e.target.value})} onKeyDown={e => e.key === 'Enter' && handleOrgModalSave()} />
                  </div>
                  <div className="grid grid-cols-2 gap-3 pt-2 border-t border-slate-100">
                    <div>
                      <label className="text-[10px] font-black text-slate-400 mb-1 block uppercase">팀장 성명 (선택)</label>
                      <input type="text" className="w-full p-2.5 bg-slate-50 border border-slate-200 rounded-lg text-sm font-bold outline-none focus:ring-2 focus:ring-blue-100" placeholder="이름" value={orgModalForm.leaderName} onChange={e => setOrgModalForm({...orgModalForm, leaderName: e.target.value})} />
                    </div>
                    <div>
                      <label className="text-[10px] font-black text-slate-400 mb-1 block uppercase">팀장 이메일 (선택)</label>
                      <input type="text" className="w-full p-2.5 bg-slate-50 border border-slate-200 rounded-lg text-sm font-bold outline-none focus:ring-2 focus:ring-blue-100" placeholder="이메일" value={orgModalForm.leaderEmail} onChange={e => setOrgModalForm({...orgModalForm, leaderEmail: e.target.value})} />
                    </div>
                  </div>
                </div>
              )}
            </div>
            <div className="px-6 py-4 bg-slate-50 border-t border-slate-100 flex gap-3">
              <button onClick={() => setIsOrgModalOpen(false)} className="flex-1 py-3 bg-white border border-slate-200 text-slate-600 rounded-xl font-bold text-sm hover:bg-slate-100 transition-all">취소</button>
              <button onClick={handleOrgModalSave} className="flex-1 py-3 bg-blue-600 text-white rounded-xl font-black text-sm hover:bg-blue-700 transition-all">등록하기</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};

export default App;