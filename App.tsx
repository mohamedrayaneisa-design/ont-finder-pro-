import React, { useState, useMemo, useCallback, useEffect } from 'react';
import Header from './components/Header';
import StatsGrid from './components/StatsGrid';
import ActionBar from './components/ActionBar';
import DataTable from './components/DataTable';
import LoginForm from './components/LoginForm';
import LoadingOverlay from './components/LoadingOverlay';
import SearchDialog from './components/SearchDialog';
import AboutDialog from './components/AboutDialog';
import MessageDialog from './components/MessageDialog';
import SectionHeader from './components/SectionHeader';
import Sidebar from './components/Sidebar';
import ActiveFilters from './components/ActiveFilters';
import MassiveSearch from './components/MassiveSearch';
import SettingsPanel from './components/SettingsPanel';
import { parseExcelFile, exportToExcel } from './services/excelService';
import { soundService } from './services/soundService';
import { dbService } from './services/dbService';
import { ONTRecord, KPIStats, FilterState, ONTStatus, User } from './types';
import { Database, SearchX, Search, Upload, ShieldCheck, ListFilter, AlertTriangle, Activity, Settings } from 'lucide-react';

const DEMO_DATA: ONTRecord[] = [
    //{ id: 'demo-1', msan: '100737066', version: '26ABID', location: '1321/1 OMO HAS2', sn: 'ALCLB46C99A4', vendorId: 'ALCL', status: 'critical' },
    //{ id: 'demo-2', msan: '100739694', version: 'jhgbiojioh45', location: '421 OMO TOR', sn: '485754436FD99EB5', vendorId: 'HWTC', status: 'active' },
    //{ id: 'demo-3', msan: '100692117', version: 'kjh887', location: '1611/1 OMO SAM', sn: '485754436FD344B5', vendorId: 'HWTC', status: 'isolated' },
    //{ id: 'demo-4', msan: '100737934', version: 'r839010', location: '8221/2 IN OLT FNI', sn: '485754437EC74AB5', vendorId: 'HWTC', status: 'active' },
    //{ id: 'demo-5', msan: '100738710', version: 'MOHA010203', location: '121/2 OMO ACH', sn: '485754436FC7489B5', vendorId: 'HWTC', status: 'operational' },
];

const App: React.FC = () => {
  const [user, setUser] = useState<User | null>(null);
  const [data, setData] = useState<ONTRecord[]>([]);
  const [isLoading, setIsLoading] = useState(false);
  const [lastImportDate, setLastImportDate] = useState<string | null>(null);
  const [modalConfig, setModalConfig] = useState<{ results: ONTRecord[], title: string } | null>(null);
  const [showAbout, setShowAbout] = useState(false);
  const [showRepeatedInfo, setShowRepeatedInfo] = useState(false);
  
  // Sidebar state
  const [activeTab, setActiveTab] = useState('dashboard');
  const [isSidebarCollapsed, setIsSidebarCollapsed] = useState(false);
  const [sidebarToggleTrigger, setSidebarToggleTrigger] = useState(0);

  // Animation key for StatsGrid
  const [statsKey, setStatsKey] = useState(0);

  const [filters, setFilters] = useState<FilterState>({
    sn: '',
    location: '', 
    msan: '',
    status: null,
    showRepeated: false,
    massiveSns: []
  });

  // INITIALIZATION: Load session and saved data
  useEffect(() => {
    dbService.init();
    
    const savedUser = dbService.getCurrentUser();
    if (savedUser) setUser(savedUser);

    const savedData = dbService.getONTData();
    if (savedData.records.length > 0) {
      // Ensure DEMO_DATA is present for the demonstration if not already
      const hasDemoData = savedData.records.some(r => r.sn === 'ALCLB46C99A4');
      if (!hasDemoData) {
          const mergedData = [...DEMO_DATA, ...savedData.records];
          setData(mergedData);
      } else {
          setData(savedData.records);
      }

      if (savedData.lastUpdated) {
        setLastImportDate(savedData.lastUpdated);
      }
    } else {
        // If no data exists, initialize with DEMO_DATA
        setData(DEMO_DATA);
        dbService.saveONTData(DEMO_DATA);
    }
  }, []);

  // Compute SN counts map for duplicate detection
  const snCounts = useMemo(() => {
    const counts = new Map<string, number>();
    data.forEach(r => {
        const s = r.sn?.trim().toUpperCase();
        if(s) counts.set(s, (counts.get(s) || 0) + 1);
    });
    return counts;
  }, [data]);

  const filteredData = useMemo(() => {
    // 1. Common Status Filter (Applied on top of search results)
    // MODIFIED: Updated logic to treat ALCL Isolated as Critical for filtering
    const matchStatus = (item: ONTRecord) => {
        if (!filters.status) return true;

        let effectiveStatus = item.status;
        const vendorUpper = (item.vendorId || '').toUpperCase();
        
        // Logic mirroring DataTable.tsx: ALCL Isolated records are treated as Critical
        if (effectiveStatus === 'isolated' && vendorUpper.includes('ALCL')) {
            effectiveStatus = 'critical';
        }

        return effectiveStatus === filters.status;
    };

    // Filter for Repeated ONTs
    const matchRepeated = (item: ONTRecord) => {
        if (!filters.showRepeated) return true;
        const s = item.sn?.trim().toUpperCase();
        return (snCounts.get(s) || 0) > 1;
    };

    // 2. MASSIVE SEARCH MODE (Display Parsed Data with Lookup)
    // RULE: "afficher la 1 ligne sur colonne 'NETO' 2 ligne sur 'LOGIN' 3 ligne sur 'NOM MSAN' (Resultat) et 4 ligne sur 'SN' (Recherche)"
    if (activeTab === 'matrix') {
        if (!filters.massiveSns || filters.massiveSns.length === 0) {
            return []; 
        }
        
        const rawLines = filters.massiveSns;
        const generatedRecords: ONTRecord[] = [];

        // Pre-build a map for faster O(1) lookups
        // Key: Normalized SN, Value: Record
        const snMap = new Map<string, ONTRecord>();
        data.forEach(r => {
             if (r.sn) {
                 snMap.set(r.sn.trim().toUpperCase(), r);
             }
        });

        // Loop through lines in chunks of 4
        for (let i = 0; i < rawLines.length; i += 4) {
             // Create record only if we have at least the first line
             if (rawLines[i]) {
                 const inputLine1 = rawLines[i] || '';     // Line 1 -> NETO
                 const inputLine2 = rawLines[i+1] || '';   // Line 2 -> LOGIN (Unused in display now)
                 const inputLine3 = rawLines[i+2] || '';   // Line 3 -> NOM MSAN (Input placeholder)
                 const inputLine4 = rawLines[i+3] || '';   // Line 4 -> SN (Search Key)

                 // Perform Lookup
                 const searchKey = inputLine4.trim().toUpperCase();
                 const foundRecord = snMap.get(searchKey);
                 
                 // If found, use the MSAN from DB as the result for Col 3. 
                 // If not found, fallback to original line 3 or 'NON TROUVÉ'
                 const resultNomMsan = foundRecord ? foundRecord.msan : (inputLine3 || 'NON TROUVÉ');
                 
                 // Location Logic: Use DB location if found, else '---' (or inputLine2 if we wanted to show original login)
                 // User request: "afficher location dans la colonne 'POSITION'" -> Implies DB location
                 const resultLocation = foundRecord ? foundRecord.location : '---';
                 
                 // Vendor Logic
                 let vendorId = foundRecord ? foundRecord.vendorId : '';
                 // RULE: If 'SN (INPUT)' starts with 'ALCL', set 'VENDOR' to 'ALCL' regardless of whether it was found
                 if (inputLine4.trim().toUpperCase().startsWith('ALCL')) {
                     vendorId = 'ALCL';
                 }

                 // STATUS LOGIC
                 let status: ONTStatus = 'isolated'; // Default to isolated (Not Found)

                 if (foundRecord) {
                    status = foundRecord.status; // Use status from DB

                    // OVERRIDE RULE: If 'POSITION' is not empty AND 'VENDOR' is 'HWTC' or 'ALCL', set 'ETAT' to 'active' (formerly 'operational' / OK)
                    // This applies only if the record was FOUND (because resultLocation depends on foundRecord)
                    if (resultLocation && resultLocation !== '---' && resultLocation !== '--/--/--') {
                        // Use the resolved vendor ID (which might have been overridden to ALCL by Input SN)
                        const v = vendorId.toUpperCase();
                        if (v === 'HWTC' || v === 'ALCL') {
                            status = 'active';
                        }
                    }
                 } else {
                    // EXPLICIT RULE: If SN (Input) is not found in DB (Numero Serie), Status MUST be 'isolated'.
                    status = 'isolated';
                 }

                 const newRecord: ONTRecord = {
                     id: `gen-${i}-${Date.now()}`,
                     msan: inputLine1,               // Col 1: NETO
                     location: resultLocation,       // Col 4: POSITION (Shows Found Location)
                     sn: resultNomMsan,              // Col 3: NOM MSAN (The Result)
                     version: inputLine4,            // Col 2: SN (The Input)
                     vendorId: vendorId,
                     status: status
                 };
                 
                 // Apply status filter if active
                 if (matchStatus(newRecord)) {
                     generatedRecords.push(newRecord);
                 }
             }
        }
        return generatedRecords;
    }

    // 3. STANDARD SEARCH MODE (Recherche Avancée / Simple)
    return data.filter(item => {
      const cleanSnFilter = filters.sn.trim().toLowerCase();
      
      let matchSN = true;
      if (cleanSnFilter) {
          if (cleanSnFilter.length === 2) {
              matchSN = item.sn.toLowerCase().endsWith(cleanSnFilter);
          } else {
              matchSN = item.sn.toLowerCase().includes(cleanSnFilter);
          }
      }

      // MSAN TEXT SEARCH (Replaces Location Search)
      // The filter variable is still named 'location' from legacy, but now it searches the 'msan' field partially.
      const cleanMsanTextFilter = filters.location.trim().toLowerCase();
      const matchMsanText = !cleanMsanTextFilter || item.msan.toLowerCase().includes(cleanMsanTextFilter);

      // DROPDOWN MSAN FILTER (Strict match)
      const matchMsanStrict = filters.msan ? item.msan === filters.msan : true;

      return matchSN && matchMsanText && matchMsanStrict && matchStatus(item) && matchRepeated(item);
    });
  }, [data, filters, activeTab, snCounts]);

  const stats: KPIStats = useMemo(() => {
    const isMatrixMode = activeTab === 'matrix';

    if (isMatrixMode) {
        // MATRIX MODE STATS
        let activeCount = 0;
        let isolatedCount = 0;
        let criticalCount = 0;
        
        filteredData.forEach(r => {
             let effectiveStatus = r.status;
             const vendorUpper = (r.vendorId || '').toUpperCase();
             if (effectiveStatus === 'isolated' && vendorUpper.includes('ALCL')) {
                 effectiveStatus = 'critical';
             }

             if (effectiveStatus === 'active') activeCount++;
             else if (effectiveStatus === 'isolated') isolatedCount++;
             else if (effectiveStatus === 'critical') criticalCount++;
        });

        return {
            searched: activeCount, 
            total: filteredData.length,
            isolated: isolatedCount,
            critical: criticalCount,
            repeated: 0 // Repeated not implemented for Matrix mode generated view yet
        };
    }

    // STANDARD MODE STATS: Global DB stats for Isolated/Critical + Global Repeated
    const hasActiveFilters = 
        filters.sn.trim() !== '' || 
        filters.location.trim() !== '' || 
        filters.msan !== '' || 
        filters.status !== null ||
        filters.showRepeated;

    let globalIsolated = 0;
    let globalCritical = 0;
    let globalRepeated = 0;

    // Calculate duplicates count for global stats
    data.forEach(r => {
        // Status stats
        let effectiveStatus = r.status;
        const vendorUpper = (r.vendorId || '').toUpperCase();
        if (effectiveStatus === 'isolated' && vendorUpper.includes('ALCL')) {
            effectiveStatus = 'critical';
        }
        if (effectiveStatus === 'isolated') globalIsolated++;
        if (effectiveStatus === 'critical') globalCritical++;

        // Repeated stats
        const s = r.sn?.trim().toUpperCase();
        if ((snCounts.get(s) || 0) > 1) {
            globalRepeated++;
        }
    });

    return {
      searched: hasActiveFilters ? filteredData.length : 0,
      total: data.length,
      isolated: globalIsolated,
      critical: globalCritical,
      repeated: globalRepeated
    };
  }, [data, filteredData, filters, activeTab, snCounts]);

  const msanOptions = useMemo(() => {
    const uniqueMsans = new Set(data.map(d => d.msan));
    return Array.from(uniqueMsans).sort();
  }, [data]);

  const handleImport = useCallback(async (file: File) => {
    setIsLoading(true);
    try {
      await new Promise(r => setTimeout(r, 800)); 
      const { records, saveTime } = await parseExcelFile(file);
      
      // Update Data with Merge Logic to detect duplicates from "History"
      setData(prevData => {
          let shouldMerge = false;
          
          // If we have existing data, ask user if they want to merge to check for duplicates
          // or replace the current view.
          if (prevData.length > 0 && prevData.length < 50000) { // Safety check for huge datasets
              // Check if any demo data exists, if so, we treat it as empty for the prompt
              const isOnlyDemo = prevData.every(r => r.id.startsWith('demo-'));
              
              if (!isOnlyDemo) {
                  const confirmMerge = window.confirm(
                      "Des données existent déjà. Voulez-vous FUSIONNER avec l'existant pour détecter les ONTs RÉPÉTÉS (Doublons) ?\n\nOK = Fusionner (Détecter doublons)\nAnnuler = Remplacer (Nouvelle liste)"
                  );
                  shouldMerge = confirmMerge;
              }
          }

          let mergedRecords: ONTRecord[] = [];

          if (shouldMerge) {
              // Filter out Demo data to keep clean real data
              const realPrevData = prevData.filter(d => !d.id.startsWith('demo-'));
              mergedRecords = [...realPrevData, ...records];
              
              // Count duplicates for immediate feedback
              const existingSNs = new Set(realPrevData.map(d => d.sn?.trim().toUpperCase()));
              const duplicates = records.filter(r => existingSNs.has(r.sn?.trim().toUpperCase())).length;
              
              if (duplicates > 0) {
                  // Small delay to allow UI to render before alert, or just alert immediately
                  setTimeout(() => alert(`${duplicates} SN existants trouvés. Voir le compteur 'ONT RÉPÉTÉ'.`), 100);
              }
          } else {
              // Replace mode: Keep demo data logic for consistency if new records are empty (rare)
              // But generally just use records
              mergedRecords = [...records];
          }

          const displayTime = saveTime || new Date().toLocaleString();
          dbService.saveONTData(mergedRecords, displayTime);
          setLastImportDate(displayTime);
          
          return mergedRecords;
      });
      
      setFilters({ sn: '', location: '', msan: '', status: null, showRepeated: false, massiveSns: [] });
      setIsLoading(false);
      soundService.playSuccess();
    } catch (error) {
      console.error("Failed to import", error);
      soundService.playError();
      alert("Erreur lors de l'importation.");
      setIsLoading(false);
    }
  }, []);

  const handleExport = useCallback(() => {
    if (filteredData.length === 0) return;
    soundService.playClick();
    const fileName = `ONT_Finder_Export_${new Date().toISOString().slice(0,10)}.xlsx`;
    exportToExcel(filteredData, fileName);
    soundService.playSuccess();
  }, [filteredData]);

  // Standard Reset: Clears filters only
  const handleResetFilters = useCallback(() => {
    setFilters(prev => {
        if (activeTab === 'matrix') {
             // Preserve massive search input in Matrix mode, just clear secondary filters (status etc)
             return { ...prev, sn: '', location: '', msan: '', status: null, showRepeated: false };
        }
        return { sn: '', location: '', msan: '', status: null, showRepeated: false, massiveSns: [] };
    });
    soundService.playClick();
  }, [activeTab]);

  // Full Reset: Clears Data + Filters
  const handleFullReset = useCallback(() => {
      setFilters({ sn: '', location: '', msan: '', status: null, showRepeated: false, massiveSns: [] });
      setData([]);
      setLastImportDate(null);
      dbService.clearAllData();
      soundService.playClick();
  }, []);

  const handleMassiveSearch = useCallback((sns: string[]) => {
      setFilters(prev => ({ ...prev, massiveSns: sns }));
  }, []);

  const handleMassiveReset = useCallback(() => {
      setFilters(prev => ({ ...prev, massiveSns: [] }));
  }, []);

  const handleLogin = useCallback((loggedInUser: User) => {
      setUser(loggedInUser);
      dbService.setCurrentUser(loggedInUser);

      // Explicitly clear all data and filters to start fresh upon login
      setData([]);
      setFilters({ sn: '', location: '', msan: '', status: null, showRepeated: false, massiveSns: [] });
      setLastImportDate(null);
      dbService.clearAllData();
      
      // Ensure we start at the dashboard
      setActiveTab('dashboard');
  }, []);

  const handleLogout = useCallback(() => {
    setUser(null);
    dbService.setCurrentUser(null);
    soundService.playClick();
  }, []);

  const handleStatClick = useCallback((status: ONTStatus | 'total' | 'searched' | 'repeated') => {
    soundService.playClick();
    if (status === 'searched') {
        // In matrix mode, if we click "ONT ACTIFS", we might want to filter by 'active' status
        if (activeTab === 'matrix') {
             setFilters(prev => ({ ...prev, status: prev.status === 'active' ? null : 'active' }));
        } else {
             setModalConfig({ results: filteredData, title: filters.sn || 'Résultats actuels' });
        }
    } else if (status === 'total') {
        setFilters(prev => ({ ...prev, status: null, showRepeated: false }));
    } else if (status === 'repeated') {
        setFilters(prev => {
            if (!prev.showRepeated) {
                setShowRepeatedInfo(true);
                return { ...prev, status: null, showRepeated: true };
            } else {
                return { ...prev, status: null, showRepeated: false };
            }
        });
    } else {
        setFilters(prev => ({ ...prev, status: prev.status === status ? null : status, showRepeated: false }));
    }
  }, [filteredData, filters.sn, activeTab]);

  const handleRowClick = useCallback((row: ONTRecord) => {
    setModalConfig({ results: [row], title: row.sn });
  }, []);

  const handleTabChange = useCallback((tab: string) => {
    setActiveTab(tab);
    setFilters({ sn: '', msan: '', location: '', status: null, showRepeated: false, massiveSns: [] });
    
    // Trigger animation re-render when switching to 'Recherche simple' (dashboard)
    if (tab === 'dashboard') {
        setStatsKey(prev => prev + 1);
    }

    if (tab === 'alerts') {
        setFilters(prev => ({ ...prev, status: 'critical' }));
    } 
  }, []);

  const handleLogoClick = useCallback(() => {
    soundService.playHover();
    setSidebarToggleTrigger(prev => prev + 1);
  }, []);

  const getSectionTitle = () => {
    switch (activeTab) {
      case 'matrix': return 'TABLEAU DE BORD';
      case 'search': return 'TABLEAU DE BORD';
      case 'alerts': return 'TABLEAU DE BORD';
      case 'settings': return 'PARAMÉTRAGE SYSTÈME';
      case 'dashboard':
      default: return 'TABLEAU DE BORD';
    }
  };

  const getBadgeLabel = () => {
    switch (activeTab) {
      case 'dashboard': return 'RECHERCHE SIMPLE';
      case 'matrix': return 'RECHERCHE MASSIVE';
      case 'search': return 'RECHERCHE AVANCÉE';
      case 'alerts': return "CENTRE D'ALERTES";
      case 'settings': return "PARAMÉTRAGE";
      default: return 'STATUT OPÉRATIONNEL';
    }
  };

  const getBadgeIcon = () => {
     switch (activeTab) {
        case 'dashboard': return <Search className="w-3.5 h-3.5 text-cyan-400 animate-scale-pulse" />;
        case 'matrix': return <Database className="w-3.5 h-3.5 text-cyan-400 animate-scale-pulse" />;
        case 'search': return <ListFilter className="w-3.5 h-3.5 text-cyan-400 animate-scale-pulse" />;
        case 'alerts': return <AlertTriangle className="w-3.5 h-3.5 text-cyan-400 animate-scale-pulse" />;
        case 'settings': return <Settings className="w-3.5 h-3.5 text-cyan-400 animate-spin-slow" />;
        default: return <ShieldCheck className="w-3.5 h-3.5 text-cyan-400 animate-pulse-soft" />;
     }
  };

  if (!user) {
      return (
          <div className="h-screen bg-transparent font-sans text-slate-200">
             <LoginForm onLogin={handleLogin} />
          </div>
      );
  }

  // --- RENDER CONTENT LOGIC ---
  const renderMainContent = () => {
    if (activeTab === 'settings') {
        return <SettingsPanel />;
    }

    // 1. MATRIX MODE SPECIFIC LOGIC
    if (activeTab === 'matrix') {
        // NEW: Check if database is empty first
        if (data.length === 0) {
            return (
                <div className="flex-grow flex flex-col items-center justify-center opacity-70 select-none animate-fade-in-up">
                    <div className="relative mb-6">
                        <div className="absolute inset-0 bg-amber-500/10 blur-xl rounded-full"></div>
                        <Upload className="w-24 h-24 text-slate-600 relative z-10 animate-bounce" />
                    </div>
                    <h3 className="text-xl font-black text-slate-500 uppercase tracking-[0.1em] mb-2 text-center max-w-lg leading-relaxed">
                        Il faut tout d'abord extraire les données
                    </h3>
                </div>
            );
        }

        // State A: No search triggered yet (Waiting)
        if (!filters.massiveSns || filters.massiveSns.length === 0) {
            return (
                <div className="flex-grow flex flex-col items-center justify-center opacity-30 select-none pointer-events-none animate-fade-in-up">
                    <div className="relative mb-6">
                        <div className="absolute inset-0 bg-cyan-500/20 blur-xl rounded-full"></div>
                        <Database className="w-24 h-24 text-slate-700 relative z-10" />
                    </div>
                    <h3 className="text-xl font-black text-slate-700 uppercase tracking-[0.3em] mb-2">Zone de Résultats</h3>
                    <p className="text-xs text-slate-600 font-mono">Les données apparaîtront ici après analyse</p>
                </div>
            );
        }

        // State B: Search triggered but no results
        if (filteredData.length === 0) {
             return (
                <div className="flex-grow flex flex-col items-center justify-center animate-fade-in-up">
                    <div className="p-6 rounded-full bg-slate-900/50 border border-white/5 mb-4 shadow-xl">
                         <SearchX className="w-12 h-12 text-slate-600" />
                    </div>
                    <p className="text-sm font-bold text-slate-500 uppercase tracking-widest">Aucune donnée trouvée</p>
                    <p className="text-[10px] text-slate-600 mt-2 font-mono">Vérifiez le format des données (groupes de 4 lignes) ou les filtres actifs</p>
                </div>
            );
        }

        // State C: Results found - Explicit return to prevent fall-through
        return (
            <DataTable 
                data={filteredData} 
                searchTerm='MASSIVE' 
                msanFilter={filters.msan}
                onBannerClick={() => setModalConfig({ results: filteredData, title: (filters.sn || filters.msan) || 'Tous' })}
                onRowClick={handleRowClick}
                onClearFilter={handleResetFilters}
            />
        );
    }

    // 2. STANDARD SEARCH MODE - Show Data Always if available
    
    // Case A: No data in the system (and no demo data)
    if (data.length === 0) {
        return (
            <div className="flex-grow flex flex-col items-center justify-center opacity-30 select-none pointer-events-none animate-fade-in-up">
                <div className="relative mb-6">
                    <div className="absolute inset-0 bg-blue-500/10 blur-xl rounded-full"></div>
                    <Search className="w-24 h-24 text-slate-800 relative z-10" />
                </div>
                <h3 className="text-xl font-black text-slate-700 uppercase tracking-[0.3em] mb-2">Base de données vide</h3>
                <p className="text-xs text-slate-600 font-mono">Importez un fichier pour visualiser les données</p>
            </div>
        );
    }

    // Case B: Data exists but filters resulted in 0 matches
    if (filteredData.length === 0) {
        return (
            <div className="flex-grow flex flex-col items-center justify-center animate-fade-in-up">
                <div className="p-6 rounded-full bg-slate-900/50 border border-white/5 mb-4 shadow-xl">
                        <SearchX className="w-12 h-12 text-slate-600" />
                </div>
                <p className="text-sm font-bold text-slate-500 uppercase tracking-widest">Aucun résultat trouvé</p>
                <p className="text-[10px] text-slate-600 mt-2 font-mono">Essayez de modifier vos critères de recherche</p>
            </div>
        );
    }

    // Case C: Render Table
    return (
        <DataTable 
            data={filteredData} 
            searchTerm={filters.sn} 
            msanFilter={filters.msan}
            locationFilter={filters.location} // This now carries MSAN search text in standard mode
            onBannerClick={() => setModalConfig({ results: filteredData, title: (filters.sn || filters.msan) || 'Tous' })}
            onRowClick={handleRowClick}
            onClearFilter={handleResetFilters}
            isAlertsMode={activeTab === 'alerts'}
        />
    );
  };

  return (
    <div className="h-screen bg-transparent font-sans text-slate-200 flex overflow-hidden">
      <LoadingOverlay isVisible={isLoading} />
      
      <SearchDialog 
        isOpen={!!modalConfig} 
        onClose={() => setModalConfig(null)}
        results={modalConfig?.results || []}
        searchTerm={modalConfig?.title || ''}
      />

      <AboutDialog
        isOpen={showAbout}
        onClose={() => setShowAbout(false)}
      />
      
      <MessageDialog 
        isOpen={showRepeatedInfo} 
        onClose={() => setShowRepeatedInfo(false)}
        title="RESTRICTION SYSTÈME"
        message="En raison des restrictions de sécurité imposées par les navigateurs web modernes (Chrome, Edge, etc.), toute modification directe au sein d’un fichier d’archive est pour le moment impossible. L’hébergement du site avec un nom de domaine permettra ultérieurement, Incha’Allah, l’exploitation d’une base de données MySQL."
      />

      <Sidebar 
        activeTab={activeTab} 
        onTabChange={handleTabChange}
        isCollapsed={isSidebarCollapsed}
        onToggleCollapse={() => setIsSidebarCollapsed(!isSidebarCollapsed)}
        toggleTrigger={sidebarToggleTrigger}
        onLogout={handleLogout}
        user={user}
        onAboutClick={() => setShowAbout(true)}
        totalOntCount={stats.total}
        criticalOntCount={stats.critical}
        activeOntCount={stats.searched}
      />

      <div className="flex-1 flex flex-col h-full overflow-hidden relative transition-all duration-300">
        <Header 
          user={user} 
          isSidebarCollapsed={isSidebarCollapsed} 
          onLogoClick={handleLogoClick}
        />
        
        <main className="flex-1 flex flex-col max-w-[1920px] w-full mx-auto px-4 py-3 min-h-0">
          
          <>
            {/* Conditional Header and Stats Grid - Hide on Settings */}
            {activeTab !== 'settings' && (
                <>
                    {/* Section Header */}
                    <div className="shrink-0 z-10 relative">
                        <SectionHeader 
                            title={getSectionTitle()}
                            searchTerm={filters.sn} 
                            msanFilter={filters.msan}
                            locationFilter={filters.location}
                            onClearFilter={handleResetFilters}
                            isDataLoaded={data.length > 0}
                            isMassiveSearchEmpty={activeTab === 'matrix' && (!filters.massiveSns || filters.massiveSns.length === 0)}
                        />
                    </div>

                    {/* Fixed Stats Grid */}
                    <div className="shrink-0 z-10 relative">
                    <StatsGrid 
                        key={statsKey}
                        stats={stats} 
                        selectedStatus={filters.status} 
                        showRepeated={filters.showRepeated}
                        onStatClick={handleStatClick}
                        isMatrixMode={activeTab === 'matrix'}
                    />
                    </div>
                </>
            )}

            {/* Status Badge inserted here (Image 1 below Image 2) - ALIGNED LEFT - Hide on Settings */}
            {data.length > 0 && activeTab !== 'settings' && (
               <div className="flex justify-start px-6 mt-4 mb-2 animate-fade-in-up">
                   <div className="flex items-center gap-2 px-4 py-1.5 bg-slate-950 border border-cyan-500/30 rounded-full shadow-[0_0_15px_rgba(6,182,212,0.15)] group hover:border-cyan-400/50 hover:shadow-[0_0_20px_rgba(6,182,212,0.25)] transition-all cursor-help">
                      {getBadgeIcon()}
                      <span className="text-[9px] font-bold text-cyan-400 tracking-[0.2em] uppercase">
                      {getBadgeLabel()}
                      </span>
                  </div>
               </div>
            )}

            {/* Conditional Rendering: Matrix Input vs Standard Action Bar */}
            {activeTab === 'matrix' ? (
              <div className="shrink-0 z-10 relative">
                 <MassiveSearch 
                    onSearch={handleMassiveSearch} 
                    onClear={handleMassiveReset}
                    onExport={handleExport}
                    currentCount={filteredData.length}
                    totalDataCount={data.length}
                 />
              </div>
            ) : activeTab !== 'settings' ? (
              <div className="shrink-0 z-10 relative">
                  <ActionBar 
                  filters={filters}
                  msanOptions={msanOptions}
                  onFilterChange={(f) => setFilters(f)}
                  onImport={handleImport}
                  onExport={handleExport}
                  onReset={handleFullReset}
                  onOpenSearch={() => setModalConfig({ results: filteredData, title: filters.sn || 'Recherche' })}
                  isLoading={isLoading}
                  lastImportDate={lastImportDate}
                  isDataLoaded={data.length > 0}
                  simpleMode={activeTab === 'dashboard'}
                  />
              </div>
            ) : null}

            {/* Active Filters Banner - NOW VISIBLE IN ALL MODES (to support Status filtering in Matrix) */}
            {activeTab !== 'settings' && (
                <div className="shrink-0 z-10 relative">
                    <ActiveFilters 
                        searchTerm={filters.sn} 
                        msanFilter={filters.msan}
                        locationFilter={filters.location}
                        status={filters.status}
                        onClearFilter={handleResetFilters}
                        isDataLoaded={data.length > 0}
                    />
                </div>
            )}

            {/* Scrollable Table Area */}
            <div className="flex-grow overflow-hidden flex flex-col min-h-0 relative z-0">
                {renderMainContent()}
            </div>
          </>

        </main>

        <footer className="w-full text-center py-2 mt-auto border-t border-white/5 bg-slate-900/20 backdrop-blur-sm shrink-0 z-10">
          <div className="flex justify-center items-center gap-4">
              <p className="text-[9px] text-slate-500 font-mono tracking-widest uppercase opacity-70">
                  © 2026 . <span className="text-primary font-bold">ONT Finder Pro</span> Version 2.0.0 • Tous droits réservés
              </p>
          </div>
        </footer>
      </div>
    </div>
  );
};

export default App;