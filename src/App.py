import { Loader2, Sparkles, FileText, Download, UploadCloud, X, Box, LogIn, LogOut } from 'lucide-react';
import React, { useState, useRef, useEffect } from 'react';
import * as XLSX from 'xlsx';
import Papa from 'papaparse';
import { MOCK_LESSO_CATALOG } from './data';
import { QuotationItem, Product } from './types';
import { exportToExcel, exportToPDF } from './utils/export';
import { cn } from './lib/utils';
import { CONTAINER_CAPACITY } from './data';
import { auth, loginWithGoogle, logout, db } from './firebase';
import { onAuthStateChanged, User } from 'firebase/auth';
import { collection, onSnapshot, query, setDoc, doc, serverTimestamp, writeBatch } from 'firebase/firestore';

export default function App() {
  const [rawText, setRawText] = useState('');
  const [isParsing, setIsParsing] = useState(false);
  const [isImporting, setIsImporting] = useState(false);
  const [progressTask, setProgressTask] = useState<string | null>(null);
  const [progressPercent, setProgressPercent] = useState<number>(0);
  const [currency, setCurrency] = useState<'USD' | 'RMB'>('USD');
  const [globalProfitMargin, setGlobalProfitMargin] = useState<number>(15);
  const [quotationItems, setQuotationItems] = useState<QuotationItem[]>([]);
  const [catalog, setCatalog] = useState<Product[]>(MOCK_LESSO_CATALOG);
  const [unmappedErrors, setUnmappedErrors] = useState<string[]>([]);
  const [searchQuery, setSearchQuery] = useState('');
  const [showLoadingPlan, setShowLoadingPlan] = useState(false);
  const [user, setUser] = useState<User | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const reqInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    const unsubscribe = onAuthStateChanged(auth, (currentUser) => {
      setUser(currentUser);
      if (currentUser) {
        // Load products
        const q = query(collection(db, 'products'));
        const unsubscribeSnapshot = onSnapshot(q, (snapshot) => {
          const loadedProducts = snapshot.docs.map(doc => ({ id: doc.id, ...doc.data() } as Product));
          if (loadedProducts.length > 0) {
            setCatalog(loadedProducts);
          } else {
            setCatalog(MOCK_LESSO_CATALOG);
          }
        });
        return () => unsubscribeSnapshot();
      } else {
        setCatalog(MOCK_LESSO_CATALOG);
      }
    });
    return () => unsubscribe();
  }, []);

  const handleExport = async (type: 'excel' | 'pdf') => {
    setProgressTask(`Generating ${type.toUpperCase()} Report...`);
    setProgressPercent(0);
    
    let prog = 0;
    const intv = setInterval(() => {
      prog += 25;
      setProgressPercent(Math.min(prog, 90));
    }, 100);

    setTimeout(() => {
      clearInterval(intv);
      setProgressPercent(100);
      try {
        if (type === 'excel') {
          exportToExcel({ items: quotationItems, currency, totalPrice, totalVolume: totalCBM });
        } else {
          exportToPDF({ items: quotationItems, currency, totalPrice, totalVolume: totalCBM });
        }
      } catch (err) {
        console.error(err);
        alert('Export failed');
      }
      setTimeout(() => setProgressTask(null), 400);
    }, 600);
  };

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setIsImporting(true);
    setProgressTask('Initializing File Read...');
    setProgressPercent(0);
    const fileExt = file.name.split('.').pop()?.toLowerCase();

    // Use a small timeout to allow UI to update to loading state before blocking thread
    setTimeout(() => {
      if (fileExt === 'csv') {
        let rowsProcessed = 0;
        Papa.parse(file, {
          header: true,
          skipEmptyLines: true,
          chunk: (results) => {
             setProgressTask('Parsing CSV Data...');
             rowsProcessed += results.data.length;
             // Can't give exact % without counting lines first, but we will chunk the UI
          },
          complete: (results) => {
            processImportedData(results.data as any[]);
          }
        });
      } else if (fileExt === 'xlsx' || fileExt === 'xls') {
        const reader = new FileReader();
        reader.onprogress = (evt) => {
          if (evt.lengthComputable) {
            setProgressTask(`Loading File into Memory Object...`);
            setProgressPercent(Math.round((evt.loaded / evt.total) * 100));
          }
        };
        reader.onload = (evt) => {
          try {
            setProgressTask('Decoding Excel Data (This may freeze briefly)...');
            setProgressPercent(100);
            setTimeout(() => {
              const bstr = evt.target?.result;
              const wb = XLSX.read(bstr, { type: 'binary' });
              const wsname = wb.SheetNames[0];
              const ws = wb.Sheets[wsname];
              const data = XLSX.utils.sheet_to_json(ws);
              processImportedData(data);
            }, 100);
          } catch(e) {
            console.error(e);
            alert("Error parsing excel file.");
            setIsImporting(false);
            setProgressTask(null);
          }
        };
        reader.readAsBinaryString(file);
      } else {
        alert("Please upload a CSV or Excel file.");
        setIsImporting(false);
        setProgressTask(null);
      }
      
      // Reset input
      if (fileInputRef.current) {
          fileInputRef.current.value = '';
      }
    }, 100);
  };

  const processImportedData = async (data: any[]) => {
    setProgressTask('Importing Catalog Database...');
    setProgressPercent(0);
    try {
      const chunkSize = 1000;
      const newProducts: Product[] = [];
      const total = data.length;

      for (let i = 0; i < total; i += chunkSize) {
        const chunk = data.slice(i, i + chunkSize);
        const parsedChunk = chunk.map((row, idx) => {
          const index = i + idx;
          const sku = row['物料代码'] || row['SKU'] || row['Item Code'] || `UNK-SKU-${index}`;
          const name = row['物料名称'] || row['Name'] || row['Description'] || `Unknown Product ${index}`;
          const spec = row['规格'] || row['Spec'] || row['Specification'] || '-';
          const usdPrice = parseFloat(row['美金基准价'] || row['USD Price'] || row['Base Price'] || '0');
          const rmbPrice = parseFloat(row['RMB Price'] || '0');
          
          return {
            id: `imported-${Date.now()}-${index}`,
            sku: String(sku),
            name: String(name),
            category: 'Imported',
            material: 'Various',
            spec: String(spec),
            basePriceUSD: isNaN(usdPrice) ? 0 : usdPrice,
            basePriceRMB: isNaN(rmbPrice) ? 0 : rmbPrice,
            pcsPerBox: 1, // Defaulting to 1 for imported without packing info
            boxLengthM: 0,
            boxWidthM: 0,
            boxHeightM: 0,
            boxVolumeCBM: 0,
          };
        });
        
        newProducts.push(...parsedChunk);
        setProgressPercent(Math.min(100, Math.round(((i + chunkSize) / total) * 100)));
        await new Promise(r => setTimeout(r, 0));
      }

      if (newProducts.length > 0) {
        if (user) {
          setProgressTask('Saving to Database...');
          // Write directly to Firebase
          const batchSize = 400; // max batch is 500
          for (let i = 0; i < newProducts.length; i += batchSize) {
            const batch = writeBatch(db);
            const batchItems = newProducts.slice(i, i + batchSize);
            batchItems.forEach((p) => {
              const docRef = doc(collection(db, 'products'));
              batch.set(docRef, { ...p, ownerId: user.uid });
            });
            await batch.commit();
          }
          setTimeout(() => alert(`Successfully imported ${newProducts.length} products to the database.`), 100);
        } else {
          setCatalog(prev => [...newProducts, ...prev]);
          setTimeout(() => alert(`Successfully imported ${newProducts.length} products to the local catalog.`), 100);
        }
      } else {
        alert("No valid products found in the file.");
      }
    } catch(e) {
      console.error(e);
      alert("Error processing data.");
    } finally {
      setIsImporting(false);
      setProgressTask(null);
    }
  };

  const handleReqFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setProgressTask('Initializing File Read...');
    setProgressPercent(0);
    const fileExt = file.name.split('.').pop()?.toLowerCase();

    const processData = async (data: any[]) => {
      setProgressTask('AI Analyzing Excel Data...');
      setProgressPercent(100);
      handleParse(undefined, data);
    };

    setTimeout(() => {
      if (fileExt === 'csv') {
        Papa.parse(file, {
          header: true,
          skipEmptyLines: true,
          complete: (results) => {
            processData(results.data as any[]);
          }
        });
      } else if (fileExt === 'xlsx' || fileExt === 'xls') {
        const reader = new FileReader();
        reader.onprogress = (evt) => {
          if (evt.lengthComputable) {
            setProgressTask(`Loading File into Memory Object...`);
            setProgressPercent(Math.round((evt.loaded / evt.total) * 100));
          }
        };
        reader.onload = (evt) => {
          try {
            setProgressTask('Decoding Excel Data (This may freeze briefly)...');
            setProgressPercent(100);
            setTimeout(() => {
              const bstr = evt.target?.result;
              const wb = XLSX.read(bstr, { type: 'binary' });
              const wsname = wb.SheetNames[0];
              const ws = wb.Sheets[wsname];
              const data = XLSX.utils.sheet_to_json(ws);
              processData(data);
            }, 100);
          } catch(e) {
             console.error(e);
             alert("Error reading excel file.");
             setProgressTask(null);
          }
        };
        reader.readAsBinaryString(file);
      } else {
        alert("Please upload a CSV or Excel file.");
        setProgressTask(null);
      }
      
      if (reqInputRef.current) {
          reqInputRef.current.value = '';
      }
    }, 100);
  };

  const handleParse = async (overrideText?: string | React.MouseEvent, excelData?: any[]) => {
    const textToProcess = typeof overrideText === 'string' ? overrideText : rawText;
    if (!textToProcess.trim() && (!excelData || excelData.length === 0)) return;
    setIsParsing(true);
    setProgressTask('Connecting to AI Engine...');
    setProgressPercent(0);
    setUnmappedErrors([]);

    const payload = JSON.stringify({ rawText: textToProcess, excelData, catalog });

    const xhr = new XMLHttpRequest();
    xhr.open('POST', '/api/parse-requirements', true);
    xhr.setRequestHeader('Content-Type', 'application/json');

    // Upload progress (Sending data to server)
    xhr.upload.onprogress = (e) => {
      if (e.lengthComputable) {
        setProgressTask('Transmitting Data to AI...');
        const percent = Math.round((e.loaded / e.total) * 40); // Upload takes up to 40%
        setProgressPercent(percent);
      }
    };

    let aiSimInterval: any;

    xhr.onreadystatechange = () => {
      if (xhr.readyState === 2 || xhr.readyState === 3) {
        // Headers received / Loading (Waiting for AI to process)
        if (!aiSimInterval) {
          setProgressTask('AI is Analyzing & Matching Requirements...');
          let simProgress = 40;
          aiSimInterval = setInterval(() => {
            simProgress += (90 - simProgress) * 0.05; // Ease towards 90%
            setProgressPercent(simProgress);
          }, 300);
        }
      } else if (xhr.readyState === 4) {
        // Done
        if (aiSimInterval) clearInterval(aiSimInterval);
        
        if (xhr.status === 200) {
          try {
            setProgressTask('Finalizing Matches...');
            setProgressPercent(95);
            const data = JSON.parse(xhr.responseText);
            
            if (data.matchedProducts) {
              const newItems: QuotationItem[] = data.matchedProducts.map((match: any) => ({
                id: crypto.randomUUID(),
                product: match.product,
                quantity: match.suggestedQuantity || 0,
                profitMargin: globalProfitMargin,
                currency: currency,
              }));
              
              setQuotationItems(prev => [...prev, ...newItems]);
            }

            if (data.newCatalogProducts && data.newCatalogProducts.length > 0) {
              const newProductsFormatted: Product[] = data.newCatalogProducts.map((p: any, idx: number) => ({
                id: `ai-extracted-${Date.now()}-${idx}`,
                sku: p.sku || `NEW-SKU-${Date.now()}-${idx}`,
                name: p.name || 'Unknown Extracted Product',
                category: '暂无查找到该商品',
                material: '',
                spec: p.spec || '-',
                basePriceUSD: p.basePriceUSD || 0,
                basePriceRMB: p.basePriceRMB || 0,
                pcsPerBox: 1,
                boxLengthM: 0,
                boxWidthM: 0,
                boxHeightM: 0,
                boxVolumeCBM: 0,
              }));
              
              if (user) {
                // Write directly to Firebase
                const batch = writeBatch(db);
                newProductsFormatted.forEach((p) => {
                  const docRef = doc(collection(db, 'products'));
                  batch.set(docRef, { ...p, ownerId: user.uid });
                });
                batch.commit().catch(err => console.error("Firebase write error", err));
              } else {
                setCatalog(prev => [...newProductsFormatted, ...prev]);
              }

              const newQuoteItems: QuotationItem[] = data.newCatalogProducts.map((p: any, idx: number) => ({
                id: crypto.randomUUID(),
                product: newProductsFormatted[idx],
                quantity: p.suggestedQuantity || 0,
                profitMargin: globalProfitMargin,
                currency: currency,
              }));

              setQuotationItems(prev => [...prev, ...newQuoteItems]);
              
              setUnmappedErrors(data.newCatalogProducts.map((p: any) => `Auto-added to catalog: ${p.name || 'Unknown'} (${p.spec || '-'})`));
            } else if (data.unmappedRequirements) {
              setUnmappedErrors(data.unmappedRequirements);
            }
            
            setProgressPercent(100);
            setTimeout(() => setProgressTask(null), 300);
          } catch (err) {
            console.error(err);
            alert('Failed to parse AI response.');
            setProgressTask(null);
          }
        } else {
          console.error('Server error', xhr.responseText);
          alert('Failed to parse requirements. Please ensure you are online and try again.');
          setProgressTask(null);
        }
        setIsParsing(false);
      }
    };

    xhr.onerror = () => {
      if (aiSimInterval) clearInterval(aiSimInterval);
      console.error('Network error');
      alert('Failed to connect to the server.');
      setIsParsing(false);
      setProgressTask(null);
    };

    xhr.send(payload);
  };

  const addItemDirectly = (product: Product) => {
    setQuotationItems(prev => [
      ...prev,
      {
        id: crypto.randomUUID(),
        product,
        quantity: 1,
        profitMargin: globalProfitMargin,
        currency,
      }
    ]);
  };

  const updateItemQty = (id: string, qty: number) => {
    setQuotationItems(prev => prev.map(item => item.id === id ? { ...item, quantity: Math.max(0, qty) } : item));
  };

  const updateItemProfitMargin = (id: string, margin: number) => {
    setQuotationItems(prev => prev.map(item => item.id === id ? { ...item, profitMargin: Math.max(0, margin) } : item));
  };

  const removeItem = (id: string) => {
    setQuotationItems(prev => prev.filter(item => item.id !== id));
  };

  const applyGlobalMargin = () => {
    setQuotationItems(prev => prev.map(item => ({ ...item, profitMargin: globalProfitMargin })));
  };

  // Calculations
  const calcTotalVolume = () => {
    return quotationItems.reduce((acc, item) => {
      const numberOfBoxes = Math.ceil(item.quantity / item.product.pcsPerBox);
      return acc + (item.product.boxVolumeCBM * numberOfBoxes);
    }, 0);
  };

  const calcTotalPrice = () => {
    return quotationItems.reduce((acc, item) => {
      const p = item.product[`basePrice${currency}` as keyof Product] as number;
      const margin = 1 + (item.profitMargin / 100);
      return acc + (p * margin) * item.quantity;
    }, 0);
  };

  const totalCBM = calcTotalVolume();
  const totalPrice = calcTotalPrice();
  
  const est20GP = (totalCBM / CONTAINER_CAPACITY['20GP']).toFixed(1);
  const est40HQ = (totalCBM / CONTAINER_CAPACITY['40HQ']).toFixed(1);

  let remainingVol = totalCBM;
  const full40HQCount = Math.floor(remainingVol / CONTAINER_CAPACITY['40HQ']);
  remainingVol -= full40HQCount * CONTAINER_CAPACITY['40HQ'];
  const partial20GPCount = Math.ceil(remainingVol / CONTAINER_CAPACITY['20GP']);

  const filteredCatalog = React.useMemo(() => {
    if (!searchQuery) return catalog;
    const q = searchQuery.toLowerCase();
    return catalog.filter(p =>  
      p.name.toLowerCase().includes(q) || 
      p.sku.toLowerCase().includes(q)
    );
  }, [catalog, searchQuery]);

  return (
    <div className="min-h-screen bg-[#020617] text-slate-300 font-sans selection:bg-blue-500/30 flex flex-col">
      {/* Header */}
      <header className="h-16 flex items-center justify-between px-6 lg:px-8 bg-[#0f172a] border-b border-slate-700/50 shadow-2xl sticky top-0 z-20">
        <div className="flex items-center gap-3">
          <div className="w-8 h-8 bg-blue-600 rounded-sm flex items-center justify-center font-bold text-white">L</div>
          <span className="text-lg font-semibold tracking-wider text-white uppercase flex items-center">
            Lesso Quoting System <span className="text-xs text-blue-400 opacity-70 ml-2 italic hidden sm:inline-block">v4.2.0-PRO</span>
          </span>
        </div>
        <div className="flex items-center gap-6">
          <div className="hidden sm:flex flex-col items-end">
            <span className="text-[10px] uppercase text-slate-500 tracking-widest">Base Price Mode</span>
            <span className="text-xs font-mono text-emerald-400 font-bold">TABLE-FIXED</span>
          </div>
          <div className="hidden sm:block h-8 w-px bg-slate-700"></div>
          {user ? (
            <div className="flex items-center gap-2">
              <span className="text-[10px] text-slate-400 max-w-[100px] truncate">{user.email}</span>
              <button onClick={logout} className="p-1.5 bg-slate-800 border border-slate-600 rounded hover:bg-slate-700 text-white flex items-center justify-center transition" title="Log Out">
                <LogOut className="w-3 h-3" />
              </button>
            </div>
          ) : (
            <button onClick={loginWithGoogle} className="px-3 py-1.5 bg-blue-600 hover:bg-blue-500 text-white text-[10px] uppercase font-bold tracking-widest rounded transition flex items-center gap-2 shadow-lg shadow-blue-500/20">
              <LogIn className="w-3 h-3" /> Sign In
            </button>
          )}
          <div className="flex items-center gap-4 text-sm font-medium">
            <select
              value={currency}
              onChange={(e) => setCurrency(e.target.value as 'USD' | 'RMB')}
              className="bg-slate-950 border border-slate-700 p-1.5 text-xs text-white rounded focus:border-blue-500 outline-none cursor-pointer"
            >
              <option value="USD">USD ($)</option>
              <option value="RMB">RMB (¥)</option>
            </select>
            {quotationItems.length > 0 && (
              <div className="hidden md:flex space-x-2">
                <button onClick={() => handleExport('excel')} className="px-3 py-1.5 bg-slate-800 border border-slate-600 text-[10px] text-white rounded hover:bg-slate-700 transition-colors uppercase font-bold tracking-tighter flex items-center gap-1"><Download className="w-3 h-3" /> Excel</button>
                <button onClick={() => handleExport('pdf')} className="px-3 py-1.5 bg-slate-800 border border-slate-600 text-[10px] text-white rounded hover:bg-slate-700 transition-colors uppercase font-bold tracking-tighter flex items-center gap-1"><Download className="w-3 h-3" /> PDF</button>
              </div>
            )}
          </div>
        </div>
      </header>

      <main className="flex-1 w-full p-4 lg:p-6 grid grid-cols-1 xl:grid-cols-12 gap-4 lg:gap-6 bg-gradient-to-br from-[#020617] to-[#0f172a] overflow-auto">
        
        {/* Left Sidebar Control */}
        <aside className="xl:col-span-3 space-y-4">
          
          {/* File Upload Module */}
          <div className="bg-slate-900/60 p-4 border border-slate-800 rounded-lg backdrop-blur-md">
            <h3 className="text-[10px] uppercase tracking-widest text-[#f59e0b] mb-3 font-bold flex items-center justify-between">
              <span>Catalog Database</span>
              <span className="text-[8px] px-1.5 py-0.5 bg-slate-800 text-slate-400 rounded">{catalog.length} Items</span>
            </h3>
            <p className="text-[10px] text-slate-500 mb-3 leading-tight">
              Import base prices table (CSV / Excel). Make sure columns include: <span className="font-mono text-slate-400">物料代码, 物料名称, 规格, 美金基准价</span>.
            </p>
            <input 
              type="file" 
              accept=".csv, .xlsx, .xls"
              className="hidden" 
              ref={fileInputRef}
              onChange={handleFileUpload}
            />
            <button 
              disabled={isImporting}
              onClick={() => fileInputRef.current?.click()}
              className="w-full py-2 bg-slate-800 border border-slate-700 hover:bg-slate-700 hover:border-slate-500 disabled:opacity-50 disabled:cursor-not-allowed text-white text-[10px] font-bold uppercase rounded transition-colors flex items-center justify-center gap-2"
            >
              {isImporting ? <Loader2 className="w-3 h-3 text-[#f59e0b] animate-spin" /> : <UploadCloud className="w-3 h-3 text-[#f59e0b]" />} 
              {isImporting ? 'Importing...' : 'Import Price List'}
            </button>
          </div>

          <div className="bg-slate-900/60 p-4 border border-slate-800 rounded-lg backdrop-blur-md">
            <h3 className="text-[10px] uppercase tracking-widest text-blue-400 mb-3 font-bold">Customer Requirement Parser</h3>
            <textarea
              className="w-full h-32 bg-slate-950 border border-slate-700 rounded p-2 text-xs text-slate-300 leading-relaxed outline-none focus:border-blue-500 resize-none placeholder:text-slate-600 font-mono"
              placeholder="Paste client requirements here..."
              value={rawText}
              onChange={(e) => setRawText(e.target.value)}
            />
            
            <div className="flex gap-2 mt-2">
              <input 
                type="file" 
                accept=".csv, .xlsx, .xls"
                className="hidden" 
                ref={reqInputRef}
                onChange={handleReqFileUpload}
              />
              <button 
                onClick={() => reqInputRef.current?.click()}
                className="flex-1 py-2 bg-slate-800 border border-slate-700 hover:bg-slate-700 text-white text-[10px] font-bold uppercase rounded transition-colors flex items-center justify-center gap-2"
              >
                <UploadCloud className="w-3 h-3 text-emerald-400" />
                Upload Excel
              </button>
            </div>

            {unmappedErrors.length > 0 && (
              <div className="mt-3 p-3 bg-emerald-900/30 text-emerald-400 rounded border border-emerald-800/50 text-xs">
                <span className="font-bold uppercase tracking-widest block mb-1 text-[10px]">AI Auto-Analyzed & Added Products:</span>
                <ul className="list-disc pl-4 space-y-1 font-mono text-[10px]">
                  {unmappedErrors.map((err, i) => <li key={i}>{err}</li>)}
                </ul>
              </div>
            )}
            <button
              disabled={isParsing || (!rawText.trim() && !fileInputRef.current?.value)}
              onClick={handleParse}
              className="w-full mt-2 py-2 bg-blue-600 hover:bg-blue-500 text-white text-[11px] font-bold uppercase rounded shadow-lg shadow-blue-900/20 disabled:opacity-50 disabled:cursor-not-allowed transition-colors flex items-center justify-center gap-2"
            >
              {isParsing ? <Loader2 className="w-3 h-3 animate-spin" /> : <Sparkles className="w-3 h-3" />}
              {isParsing ? 'Processing...' : 'Extract & Filter Products'}
            </button>
          </div>

          <div className="bg-slate-900/60 p-4 border border-slate-800 rounded-lg backdrop-blur-md flex flex-col h-[500px]">
             <h3 className="text-[10px] uppercase tracking-widest text-blue-400 mb-3 font-bold">Manual Product Search</h3>
            <input 
              type="text" 
              placeholder="Search products..." 
              value={searchQuery}
              onChange={(e) => setSearchQuery(e.target.value)}
              className="w-full bg-slate-950 border border-slate-700 p-2 text-xs text-white rounded outline-none focus:border-blue-500 mb-4 font-mono pb-2" 
            />
            <div className="flex-1 overflow-y-auto space-y-1 pr-2 custom-scrollbar">
              {filteredCatalog.slice(0, 50).map(product => (
                 <div key={product.id} className="border-b border-slate-800/50 p-3 hover:bg-blue-900/10 transition-colors bg-transparent flex justify-between items-center group cursor-pointer" onClick={() => addItemDirectly(product)}>
                  <div>
                    <h3 className="font-mono text-[11px] text-blue-400 font-bold leading-tight uppercase">{product.name}</h3>
                    <p className="font-mono text-[10px] text-slate-500 mt-1 uppercase">{product.sku} | {product.spec}</p>
                  </div>
                  <button className="text-blue-500 font-bold text-[10px] uppercase opacity-0 group-hover:opacity-100 transition-opacity">
                    + Add
                  </button>
                </div>
              ))}
              {filteredCatalog.length > 50 && (
                <div className="text-center py-4 text-[9px] uppercase tracking-widest text-slate-500 font-bold bg-slate-900/50 rounded mt-2">
                  Showing top 50 results. Please refine your search.
                </div>
              )}
              {filteredCatalog.length === 0 && (
                <div className="text-center py-6 text-[10px] uppercase tracking-widest font-bold text-slate-600">No products found.</div>
              )}
            </div>
          </div>
        </aside>

        {/* Right Content Space */}
        <section className="xl:col-span-9 flex flex-col space-y-4">
          <div className="flex-1 bg-slate-900/60 border border-slate-800 rounded-lg flex flex-col overflow-hidden">
            <div className="p-4 border-b border-slate-800 flex flex-wrap items-center justify-between sticky top-0 bg-slate-950/80 backdrop-blur-md z-10 gap-4">
              <h2 className="text-[10px] uppercase tracking-widest text-blue-400 font-bold">Active Quotation</h2>
              
              <div className="flex items-center gap-4">
                <div className="flex items-center gap-2 text-xs bg-slate-950 px-3 py-1.5 rounded border border-slate-700">
                  <span className="text-[10px] uppercase text-slate-500 font-bold">Global Profit:</span>
                  <input
                    type="number"
                    value={globalProfitMargin}
                    onChange={(e) => setGlobalProfitMargin(Number(e.target.value))}
                    className="w-12 bg-transparent border-none text-right font-mono font-bold focus:ring-0 p-0 text-emerald-400 outline-none"
                  />
                  <span className="font-mono text-emerald-400 text-xs">%</span>
                  <button 
                    onClick={applyGlobalMargin}
                    className="ml-2 text-[10px] text-blue-400 hover:text-blue-300 font-bold uppercase tracking-widest transition-colors"
                  >
                    Apply All
                  </button>
                </div>
              </div>
            </div>

            <div className="flex-1 overflow-auto">
              <table className="w-full text-left border-collapse">
                <thead className="bg-slate-950/80 sticky top-0 z-10">
                  <tr className="text-[9px] uppercase tracking-widest text-slate-500 border-b border-slate-800">
                    <th className="p-3 font-medium w-[25%]">Product / Code</th>
                    <th className="p-3 font-medium">Specs</th>
                    <th className="p-3 font-medium text-right">Base ({currency})</th>
                    <th className="p-3 font-medium w-24 text-center">Qty</th>
                    <th className="p-3 font-medium w-24 text-center">Margin</th>
                    <th className="p-3 font-medium text-right text-blue-400">Unit P.</th>
                    <th className="p-3 font-medium text-right text-white">Total P.</th>
                    <th className="p-3 font-medium text-center">Action</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-800/50 font-mono text-[11px]">
                  {quotationItems.length === 0 ? (
                    <tr>
                      <td colSpan={8} className="text-center py-24 text-slate-600 max-w-sm mx-auto font-sans text-xs uppercase tracking-widest font-bold">
                        <div className="flex flex-col items-center justify-center gap-4">
                          <FileText className="w-8 h-8 opacity-20" />
                          <p>Drag products or parse text<br/>to build quotation.</p>
                        </div>
                      </td>
                    </tr>
                  ) : (
                    quotationItems.map((item) => {
                      const basePrice = item.product[`basePrice${currency}` as keyof Product] as number;
                      const finalUnit = basePrice * (1 + item.profitMargin / 100);
                      const itemTotal = finalUnit * item.quantity;
                      
                      return (
                        <tr key={item.id} className="hover:bg-blue-900/10 transition-colors">
                          <td className="p-3 align-middle">
                            <div className="font-bold text-blue-400 leading-tight uppercase">{item.product.name}</div>
                            <div className="text-[10px] text-slate-500 uppercase mt-1 tracking-wider">{item.product.sku}</div>
                            {item.product.category === '暂无查找到该商品' ? (
                              <div className="text-[9px] text-rose-400 bg-rose-900/30 border border-rose-800 rounded px-1.5 py-0.5 inline-block mt-1 uppercase font-bold tracking-widest">{item.product.category}</div>
                            ) : (
                              <div className="text-[9px] text-slate-500 bg-slate-900 rounded px-1.5 py-0.5 inline-block mt-1 uppercase">{item.product.category}</div>
                            )}
                          </td>
                          <td className="p-3 align-middle">
                            <span className="text-[10px] bg-slate-800 text-slate-400 inline-block px-1.5 py-0.5 rounded">{item.product.spec}</span>
                          </td>
                          <td className="p-3 align-middle text-right text-slate-400">
                            {currency === 'USD' ? '$' : '¥'}{basePrice.toFixed(2)}
                          </td>
                          <td className="p-3 align-middle text-center">
                            <input
                              type="number"
                              min="1"
                              value={item.quantity}
                              onChange={(e) => updateItemQty(item.id, Number(e.target.value))}
                              className="w-16 p-1 text-xs bg-slate-950 border border-slate-700 rounded text-white focus:border-blue-500 outline-none font-mono text-center"
                            />
                          </td>
                          <td className="p-3 align-middle text-center">
                            <div className="flex items-center justify-center">
                              <input
                                type="number"
                                value={item.profitMargin}
                                onChange={(e) => updateItemProfitMargin(item.id, Number(e.target.value))}
                                className="w-12 p-1 text-xs bg-slate-950 border border-slate-700 rounded-l text-emerald-400 focus:border-blue-500 outline-none font-mono text-center"
                              />
                              <span className="bg-slate-800 border-y border-r border-slate-700 px-2 py-1 text-slate-500 rounded-r text-xs">%</span>
                            </div>
                          </td>
                          <td className="p-3 align-middle text-right font-medium text-blue-400">
                            {currency === 'USD' ? '$' : '¥'}{finalUnit.toFixed(2)}
                          </td>
                          <td className="p-3 align-middle text-right font-bold text-white">
                            {currency === 'USD' ? '$' : '¥'}{itemTotal.toFixed(2)}
                          </td>
                          <td className="p-3 align-middle text-center">
                            <button
                              onClick={() => removeItem(item.id)}
                              className="text-[10px] uppercase tracking-widest text-slate-600 hover:text-red-400 font-bold transition-colors"
                            >
                              Del
                            </button>
                          </td>
                        </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>
          </div>
          
          {/* Summary Panel */}
          <div className="bg-gradient-to-b from-blue-900/20 to-slate-900/60 p-6 border border-blue-500/30 rounded-lg flex flex-col md:flex-row shadow-[0_0_50px_rgba(30,58,138,0.2)] justify-between gap-6 overflow-hidden relative">
            <div className="absolute top-0 left-0 w-full h-1 bg-gradient-to-r from-blue-600 to-emerald-500"></div>
            
            <div className="grid grid-cols-2 md:grid-cols-3 gap-6 w-full md:w-1/2">
              <div className="space-y-1">
                <div className="text-[10px] text-slate-500 uppercase font-bold tracking-widest">Total Volume</div>
                <div className="text-xl font-mono text-white font-bold">{totalCBM.toFixed(3)} <span className="text-xs text-blue-400">m³</span></div>
              </div>
              <div className="space-y-1">
                <div className="text-[10px] text-slate-500 uppercase font-bold tracking-widest">~ 20' GP Load</div>
                <div className="text-xl font-mono text-white font-bold">{est20GP} <span className="text-xs text-slate-500">CTNs</span></div>
              </div>
              <div className="space-y-1">
                <div className="text-[10px] text-slate-500 uppercase font-bold tracking-widest">~ 40' HQ Load</div>
                <div className="text-xl font-mono text-emerald-400 font-bold">{est40HQ} <span className="text-xs text-emerald-700">CTNs</span></div>
                <button
                  onClick={() => setShowLoadingPlan(true)}
                  className="mt-2 text-[9px] uppercase tracking-widest bg-blue-600/20 text-blue-400 hover:bg-blue-600/40 px-2 py-1 rounded transition-colors flex items-center gap-1"
                >
                  <Box className="w-3 h-3" /> View Plan
                </button>
              </div>
            </div>

            <div className="flex flex-col items-end gap-2 w-full md:w-auto text-right">
              <div className="flex flex-col">
                <span className="text-[10px] text-blue-400 uppercase font-bold mb-1">Final Quotation ({currency})</span>
                <div className="text-4xl font-mono text-white font-black tracking-tighter">
                  {currency === 'USD' ? '$' : '¥'}{totalPrice.toFixed(2)}
                </div>
              </div>
              
              <div className="md:hidden flex gap-2 mt-4">
                 <button onClick={() => handleExport('excel')} className="px-4 py-2 bg-slate-800 text-white shadow-lg text-xs font-bold uppercase tracking-widest rounded transition flex items-center justify-center gap-2 flex-1"><Download className="w-3 h-3" /> Excel</button>
                 <button onClick={() => handleExport('pdf')} className="px-4 py-2 bg-slate-800 text-white shadow-lg text-xs font-bold uppercase tracking-widest rounded transition flex items-center justify-center gap-2 flex-1"><Download className="w-3 h-3" /> PDF</button>
              </div>
            </div>
          </div>
        </section>
      </main>

      <footer className="h-8 px-4 bg-slate-950 flex items-center justify-between text-[9px] text-slate-600 font-mono mt-auto border-t border-slate-800">
        <div>SYSTEM STATUS: ONLINE</div>
        <div className="flex space-x-4 uppercase font-bold">
          <span>AI Engine</span>
          <span className="text-emerald-500">Connected</span>
        </div>
      </footer>

      {/* Loading Plan Modal */}
      {showLoadingPlan && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-black/60 backdrop-blur-sm">
          <div className="bg-[#0f172a] border border-slate-700 rounded-lg shadow-2xl w-full max-w-2xl overflow-hidden flex flex-col">
            <div className="flex items-center justify-between p-4 border-b border-slate-800 bg-slate-900/50">
              <h2 className="text-sm font-bold text-white uppercase tracking-widest flex items-center gap-2">
                <Box className="w-4 h-4 text-emerald-400" />
                Container Loading Plan
              </h2>
              <button 
                onClick={() => setShowLoadingPlan(false)}
                className="text-slate-400 hover:text-white transition-colors"
              >
                <X className="w-5 h-5" />
              </button>
            </div>
            <div className="p-6 overflow-y-auto max-h-[70vh]">
              <div className="grid grid-cols-2 gap-4 mb-6">
                <div className="bg-slate-900 border border-slate-800 p-4 rounded-lg text-center">
                  <div className="text-[10px] text-slate-500 uppercase tracking-widest font-bold mb-1">Total Estimated Volume</div>
                  <div className="text-2xl font-mono text-blue-400 font-bold">{totalCBM.toFixed(3)} CBM</div>
                </div>
                <div className="bg-slate-900 border border-slate-800 p-4 rounded-lg text-center">
                  <div className="text-[10px] text-slate-500 uppercase tracking-widest font-bold mb-1">Shipping Suggestion</div>
                  <div className="text-lg font-mono text-emerald-400 font-bold">
                    {full40HQCount}x 40HQ + {partial20GPCount}x 20GP
                  </div>
                </div>
              </div>

              <div className="space-y-4">
                <h3 className="text-xs uppercase text-slate-400 font-bold tracking-widest border-b border-slate-800 pb-2">Item Breakdown</h3>
                {quotationItems.length === 0 ? (
                  <div className="text-center py-4 text-slate-500 text-xs">No items in quotation to load.</div>
                ) : (
                  <table className="w-full text-left text-xs text-slate-300">
                    <thead>
                      <tr className="border-b border-slate-800 text-slate-500">
                        <th className="py-2 font-medium">SKU</th>
                        <th className="py-2 font-medium">Name</th>
                        <th className="py-2 font-medium text-center">Qty</th>
                        <th className="py-2 font-medium text-right">Vol (CBM)</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-800 font-mono">
                      {quotationItems.map(item => {
                        const boxCbm = item.product.boxVolumeCBM || 0;
                        const itemCartons = item.quantity / (item.product.pcsPerBox || 1);
                        const itemTotalCBM = itemCartons * boxCbm;
                        return (
                          <tr key={item.id}>
                            <td className="py-2 text-blue-400">{item.product.sku}</td>
                            <td className="py-2 font-sans truncate max-w-[200px]">{item.product.name}</td>
                            <td className="py-2 text-center">{item.quantity}</td>
                            <td className="py-2 text-right">{itemTotalCBM.toFixed(4)}</td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                )}
              </div>
            </div>
            <div className="p-4 border-t border-slate-800 bg-slate-900/50 flex justify-end">
              <button
                onClick={() => {
                  setShowLoadingPlan(false);
                  handleExport('excel');
                }}
                className="px-4 py-2 bg-blue-600 hover:bg-blue-500 text-white text-xs font-bold uppercase tracking-widest rounded transition flex items-center gap-2"
              >
                <Download className="w-4 h-4" /> Export Report (With Plan)
              </button>
            </div>
          </div>
        </div>
      )}
      {/* Progress Overlay */}
      {progressTask && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-black/80 backdrop-blur-sm">
          <div className="bg-[#0f172a] border border-slate-700 rounded-lg p-6 w-full max-w-sm space-y-4 shadow-2xl">
            <h3 className="text-sm font-bold text-white tracking-widest uppercase flex items-center gap-2">
              <Loader2 className="w-4 h-4 text-emerald-400 animate-spin" />
              {progressTask}
            </h3>
            <div className="h-2 w-full bg-slate-900 rounded-full overflow-hidden border border-slate-800">
              <div 
                className="h-full bg-blue-500 transition-all duration-300"
                style={{ width: `${Math.max(5, progressPercent)}%` }}
              />
            </div>
            <div className="text-xs text-slate-500 font-mono text-right font-bold">{progressPercent.toFixed(0)}%</div>
          </div>
        </div>
      )}
    </div>
  );
}
