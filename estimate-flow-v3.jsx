import React, { useState, useRef, useEffect } from 'react';
import * as XLSX from 'xlsx';

// 見積書パターン
const ESTIMATE_PATTERNS = {
  webSiteConstruction: {
    id: 'webSiteConstruction',
    name: 'Webサイト構築',
    description: 'サイト戦略設計・実制作・CMS構築',
    defaultItems: [
      { category: 'プランニング', content: 'コミュニケーションデザイン', role: 'Executive Producer', quantity: 6, unit: '人日', unitPrice: 150000, note: 'ヒアリング・調査・分析・UX設計' },
      { category: 'プランニング', content: 'カスタマージャーニー設計', role: 'Consultant', quantity: 6, unit: '人日', unitPrice: 90000, note: 'カスタマージャーニー作成' },
      { category: 'プランニング', content: 'サイト設計', role: 'Executive Director', quantity: 4, unit: '人日', unitPrice: 80000, note: '企画・サイトマップ作成' },
      { category: 'プランニング', content: 'UI設計', role: 'Senior Director', quantity: 16, unit: '人日', unitPrice: 55000, note: 'ワイヤーフレーム設計' },
      { category: 'デザイン', content: 'トップページデザイン', role: 'Art Director', quantity: 5, unit: '人日', unitPrice: 60000, note: 'PC/SP対応' },
      { category: 'デザイン', content: '下層ページデザイン', role: 'Designer', quantity: 20, unit: '人日', unitPrice: 45000, note: '各ページデザイン' },
      { category: 'コーディング', content: 'htmlコーディング', role: 'Coder', quantity: 30, unit: '人日', unitPrice: 40000, note: 'PC/SP対応' },
      { category: 'PM', content: '制作進行管理', role: 'Project Manager', quantity: 1, unit: '式', unitPrice: 300000, note: '全体進行管理' },
    ]
  },
  contentWriting: {
    id: 'contentWriting',
    name: 'コンテンツ制作',
    description: 'ライティング・記事制作',
    defaultItems: [
      { category: 'コンテンツ', content: 'コンテンツライティング', role: 'Writer', quantity: 10, unit: '本', unitPrice: 150000, note: '記事制作' },
      { category: 'コンテンツ', content: 'htmlコーディング', role: 'Coder', quantity: 6, unit: '人日', unitPrice: 80000, note: '記事コーディング' },
      { category: 'PM', content: '品質管理', role: 'QA Engineer', quantity: 1, unit: '式', unitPrice: 200000, note: '実制作総工数の約10%' },
      { category: 'PM', content: '制作進行管理', role: 'Project Manager', quantity: 1, unit: '式', unitPrice: 200000, note: '全体進行管理' },
    ]
  },
  adOperation: {
    id: 'adOperation',
    name: '広告運用',
    description: '広告配信・運用管理',
    defaultItems: [
      { category: '広告配信', content: '広告配信（YDA・YouTube）', role: '-', quantity: 1, unit: 'ヶ月', unitPrice: 4000000, note: '手数料20%含む' },
      { category: '制作', content: 'バナー制作', role: 'Designer', quantity: 5, unit: '点', unitPrice: 30000, note: '各サイズ対応' },
      { category: '運用', content: '運用レポート', role: 'Analyst', quantity: 1, unit: '式', unitPrice: 100000, note: '月次レポート' },
    ]
  },
  seoService: {
    id: 'seoService',
    name: 'SEO対策',
    description: 'SEOコンテンツ・分析・施策',
    defaultItems: [
      { category: 'SEO', content: 'キーワード分析', role: 'SEO Specialist', quantity: 1, unit: '式', unitPrice: 200000, note: '競合分析含む' },
      { category: 'SEO', content: 'コンテンツ企画', role: 'Consultant', quantity: 5, unit: '人日', unitPrice: 90000, note: '記事構成案作成' },
      { category: 'SEO', content: 'SEO記事制作', role: 'Writer', quantity: 10, unit: '本', unitPrice: 80000, note: '3000字程度/本' },
      { category: 'SEO', content: '効果測定・改善', role: 'Analyst', quantity: 1, unit: '式', unitPrice: 150000, note: '月次レポート' },
    ]
  },
  videoProduction: {
    id: 'videoProduction',
    name: '動画制作',
    description: '企業PR・商品紹介動画',
    defaultItems: [
      { category: '企画', content: '企画構成', role: 'Director', quantity: 1, unit: '式', unitPrice: 300000, note: '絵コンテ含む' },
      { category: '撮影', content: '撮影', role: 'Videographer', quantity: 2, unit: '日', unitPrice: 200000, note: '機材費込み' },
      { category: '編集', content: '動画編集', role: 'Editor', quantity: 5, unit: '人日', unitPrice: 80000, note: 'カット編集・テロップ' },
      { category: 'PM', content: '制作進行管理', role: 'Project Manager', quantity: 1, unit: '式', unitPrice: 150000, note: '全体進行管理' },
    ]
  },
};

const ROLE_PRICES = {
  'Executive Producer': 150000, 'Senior Producer': 125000, 'Producer': 110000,
  'Consultant': 90000, 'Executive Director': 80000, 'Senior Director': 55000,
  'Art Director': 60000, 'Director': 55000, 'Designer': 45000, 'Senior Designer': 50000,
  'Coder': 40000, 'Senior Coder': 50000, 'Project Manager': 100000, 'QA Engineer': 80000,
  'Writer': 50000, 'SEO Specialist': 80000, 'Analyst': 70000, 'Videographer': 100000, 'Editor': 80000,
};

const COMPANY_INFO = {
  name: '株式会社デジタルアイデンティティ',
  zipCode: '〒150-0022',
  address: '東京都渋谷区恵比寿南1-15-1 A-PLACE恵比寿南5F',
  tel: 'TEL：03-5794-3741',
  fax: 'FAX：03-5794-3742',
};

const DEFAULT_NOTES = [
  '本見積書の有効期限は発行日より14日間とさせていただきます。',
  '上記金額には消費税が含まれておりません。',
  '仕様の変更・追加が生じた場合は、別途お見積りとなります。',
];

// デフォルト支払条件
const DEFAULT_PAYMENT_TERMS = '毎月末日締め翌月末日銀行振込';

const formatCurrency = (amount) => new Intl.NumberFormat('ja-JP', { style: 'currency', currency: 'JPY', maximumFractionDigits: 0 }).format(amount);
const formatNumber = (amount) => new Intl.NumberFormat('ja-JP').format(amount);
const formatDate = (date) => { const d = new Date(date); return `${d.getFullYear()}年${d.getMonth() + 1}月${d.getDate()}日`; };
const formatDateSlash = (date) => { const d = new Date(date); return `${d.getFullYear()}/${d.getMonth() + 1}/${d.getDate()}`; };

// 有効期限計算（発行日から14日後）
const calcValidUntil = (issueDate) => {
  const d = new Date(issueDate);
  d.setDate(d.getDate() + 14);
  return d.toISOString().split('T')[0];
};

// LocalStorage キー
const STORAGE_KEY = 'estimateflow_projects';

// Excel エクスポート
const exportToExcel = (estimate, showRole) => {
  const subtotal = estimate.items.reduce((sum, item) => sum + (item.quantity * item.unitPrice), 0);
  const discountedSubtotal = estimate.discount > 0 ? subtotal - estimate.discount : subtotal;
  const tax = Math.floor(discountedSubtotal * 0.1);
  const total = discountedSubtotal + tax;

  const wsData = [
    ['概算御見積書', '', '', '', '', '', '', formatDate(estimate.issueDate)],
    [],
    [estimate.clientName || '〇〇株式会社', '', '', '御中', '', '', '', '', COMPANY_INFO.name],
    ['下記のとおり御見積り致します。', '', '', '', '', '', '', '', COMPANY_INFO.zipCode],
    ['ご検討の程、よろしくお願い申し上げます。', '', '', '', '', '', '', '', COMPANY_INFO.address],
    ['', '', '', '', '', '', '', '', COMPANY_INFO.tel],
    [],
    ['件名', estimate.subject || '概算御見積'],
    [],
    ['支払方法', estimate.paymentTerms, '', '', '見積有効期限', formatDateSlash(estimate.validUntil)],
    [],
    ['御見積金額（税抜）', '', discountedSubtotal, '', '', '御見積金額（税込）', '', total],
    [],
  ];

  // ヘッダー行
  if (showRole) {
    wsData.push(['内容', 'ロール', '数量', '単位', '単価', '金額', '備考']);
  } else {
    wsData.push(['内容', '数量', '単位', '単価', '金額', '備考']);
  }

  const groupedItems = estimate.items.reduce((acc, item) => {
    const category = item.category || 'その他';
    if (!acc[category]) acc[category] = [];
    acc[category].push(item);
    return acc;
  }, {});

  Object.entries(groupedItems).forEach(([category, items]) => {
    if (showRole) {
      wsData.push([category, '', '', '', '', '', '']);
    } else {
      wsData.push([category, '', '', '', '', '']);
    }
    items.forEach(item => {
      if (showRole) {
        wsData.push([item.content, item.role, item.quantity, item.unit, item.unitPrice, item.quantity * item.unitPrice, item.note]);
      } else {
        wsData.push([item.content, item.quantity, item.unit, item.unitPrice, item.quantity * item.unitPrice, item.note]);
      }
    });
  });

  wsData.push([]);
  const colOffset = showRole ? 5 : 4;
  if (showRole) {
    wsData.push(['', '', '', '', '小計', subtotal, '']);
    if (estimate.discount > 0) {
      wsData.push(['', '', '', '', '出精値引き', -estimate.discount, '']);
    }
    wsData.push(['', '', '', '', '消費税（10%）', tax, '']);
    wsData.push(['', '', '', '', '合計', total, '']);
  } else {
    wsData.push(['', '', '', '小計', subtotal, '']);
    if (estimate.discount > 0) {
      wsData.push(['', '', '', '出精値引き', -estimate.discount, '']);
    }
    wsData.push(['', '', '', '消費税（10%）', tax, '']);
    wsData.push(['', '', '', '合計', total, '']);
  }
  wsData.push([]);
  wsData.push(['【備考】']);
  estimate.notes.split('\n').forEach(note => wsData.push(['・' + note]));
  wsData.push(['', '', '', '', '', '', '以上']);

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(wsData);
  ws['!cols'] = showRole 
    ? [{ wch: 30 }, { wch: 18 }, { wch: 8 }, { wch: 8 }, { wch: 12 }, { wch: 14 }, { wch: 40 }, { wch: 5 }, { wch: 35 }]
    : [{ wch: 35 }, { wch: 8 }, { wch: 8 }, { wch: 12 }, { wch: 14 }, { wch: 40 }, { wch: 5 }, { wch: 35 }];
  XLSX.utils.book_append_sheet(wb, ws, '御見積書');
  XLSX.writeFile(wb, `御見積書_${estimate.clientName || '見積'}_${estimate.issueDate}.xlsx`);
};

// CSV エクスポート
const exportToCSV = (estimate, showRole) => {
  const subtotal = estimate.items.reduce((sum, item) => sum + (item.quantity * item.unitPrice), 0);
  const discountedSubtotal = estimate.discount > 0 ? subtotal - estimate.discount : subtotal;
  const tax = Math.floor(discountedSubtotal * 0.1);
  const total = discountedSubtotal + tax;

  const csvData = [
    ['概算御見積書'], ['発行日', formatDate(estimate.issueDate)],
    ['宛名', estimate.clientName || '〇〇株式会社'], ['件名', estimate.subject || '概算御見積'],
    ['支払方法', estimate.paymentTerms], ['見積有効期限', formatDateSlash(estimate.validUntil)],
    [],
  ];
  
  if (showRole) {
    csvData.push(['カテゴリ', '内容', 'ロール', '数量', '単位', '単価', '金額', '備考']);
    estimate.items.forEach(item => csvData.push([item.category, item.content, item.role, item.quantity, item.unit, item.unitPrice, item.quantity * item.unitPrice, item.note]));
    csvData.push([]);
    csvData.push(['', '', '', '', '', '小計', subtotal]);
    if (estimate.discount > 0) csvData.push(['', '', '', '', '', '出精値引き', -estimate.discount]);
    csvData.push(['', '', '', '', '', '消費税（10%）', tax]);
    csvData.push(['', '', '', '', '', '合計', total]);
  } else {
    csvData.push(['カテゴリ', '内容', '数量', '単位', '単価', '金額', '備考']);
    estimate.items.forEach(item => csvData.push([item.category, item.content, item.quantity, item.unit, item.unitPrice, item.quantity * item.unitPrice, item.note]));
    csvData.push([]);
    csvData.push(['', '', '', '', '小計', subtotal]);
    if (estimate.discount > 0) csvData.push(['', '', '', '', '出精値引き', -estimate.discount]);
    csvData.push(['', '', '', '', '消費税（10%）', tax]);
    csvData.push(['', '', '', '', '合計', total]);
  }

  const ws = XLSX.utils.aoa_to_sheet(csvData);
  const csv = XLSX.utils.sheet_to_csv(ws);
  const blob = new Blob(['\uFEFF' + csv], { type: 'text/csv;charset=utf-8;' });
  const link = document.createElement('a');
  link.href = URL.createObjectURL(blob);
  link.download = `御見積書_${estimate.clientName || '見積'}_${estimate.issueDate}.csv`;
  link.click();
};

// PrintableEstimate コンポーネント
const PrintableEstimate = React.forwardRef(({ estimate, showRole }, ref) => {
  const subtotal = estimate.items.reduce((sum, item) => sum + (item.quantity * item.unitPrice), 0);
  const discountedSubtotal = estimate.discount > 0 ? subtotal - estimate.discount : subtotal;
  const tax = Math.floor(discountedSubtotal * 0.1);
  const total = discountedSubtotal + tax;

  const groupedItems = estimate.items.reduce((acc, item) => {
    const category = item.category || 'その他';
    if (!acc[category]) acc[category] = [];
    acc[category].push(item);
    return acc;
  }, {});

  return (
    <div ref={ref} style={{ width: '100%', padding: '32px', background: '#fff', fontFamily: 'serif', fontSize: '12px', color: '#1a1f36', boxSizing: 'border-box' }}>
      <h1 style={{ textAlign: 'center', fontSize: '22px', fontWeight: '700', letterSpacing: '0.2em', marginBottom: '24px', borderBottom: '2px solid #1a1f36', paddingBottom: '12px' }}>概算御見積書</h1>
      <div style={{ display: 'flex', justifyContent: 'space-between', marginBottom: '24px' }}>
        <div>
          <p style={{ fontSize: '11px', marginBottom: '6px', color: '#666' }}>{formatDate(estimate.issueDate)}</p>
          <p style={{ fontSize: '15px', fontWeight: '600' }}>{estimate.clientName || '〇〇株式会社'}<span style={{ marginLeft: '8px', fontSize: '13px' }}>御中</span></p>
        </div>
        <div style={{ textAlign: 'right', fontSize: '10px', color: '#666', lineHeight: '1.6' }}>
          <p style={{ fontWeight: '600', color: '#1a1f36', marginBottom: '2px' }}>{COMPANY_INFO.name}</p>
          <p>{COMPANY_INFO.zipCode}</p>
          <p>{COMPANY_INFO.address}</p>
          <p>{COMPANY_INFO.tel}</p>
        </div>
      </div>
      <p style={{ fontSize: '11px', color: '#374151', marginBottom: '16px', lineHeight: '1.6' }}>下記のとおり御見積り致します。ご検討の程、よろしくお願い申し上げます。</p>
      
      {/* 支払条件・有効期限 */}
      <div style={{ display: 'flex', marginBottom: '16px', fontSize: '11px', background: '#f0f4ff', borderRadius: '4px', overflow: 'hidden' }}>
        <div style={{ display: 'flex', alignItems: 'center', flex: 1 }}>
          <span style={{ background: '#1a1f36', color: '#fff', padding: '8px 12px', fontWeight: '600' }}>支払方法</span>
          <span style={{ padding: '8px 12px' }}>{estimate.paymentTerms}</span>
        </div>
        <div style={{ display: 'flex', alignItems: 'center' }}>
          <span style={{ background: '#1a1f36', color: '#fff', padding: '8px 12px', fontWeight: '600' }}>見積有効期限</span>
          <span style={{ padding: '8px 12px' }}>{formatDateSlash(estimate.validUntil)}</span>
        </div>
      </div>

      <div style={{ marginBottom: '16px', padding: '10px 14px', background: '#f8f9fa', borderLeft: '3px solid #667eea' }}>
        <span style={{ fontSize: '10px', color: '#666' }}>件名：</span>
        <span style={{ fontSize: '12px', fontWeight: '600' }}>{estimate.subject || '概算御見積'}</span>
      </div>
      <div style={{ textAlign: 'center', marginBottom: '20px', padding: '16px', border: '2px double #1a1f36' }}>
        <p style={{ fontSize: '10px', color: '#666', marginBottom: '4px' }}>御見積金額（税込）</p>
        <p style={{ fontSize: '22px', fontWeight: '700' }}>{formatCurrency(total)}</p>
      </div>
      <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '10px', marginBottom: '20px' }}>
        <thead>
          <tr style={{ background: '#1a1f36', color: '#fff' }}>
            <th style={{ padding: '6px', textAlign: 'left', fontWeight: '600' }}>内容</th>
            {showRole && <th style={{ padding: '6px', textAlign: 'left', fontWeight: '600', width: '70px' }}>ロール</th>}
            <th style={{ padding: '6px', textAlign: 'right', fontWeight: '600', width: '40px' }}>数量</th>
            <th style={{ padding: '6px', textAlign: 'center', fontWeight: '600', width: '35px' }}>単位</th>
            <th style={{ padding: '6px', textAlign: 'right', fontWeight: '600', width: '60px' }}>単価</th>
            <th style={{ padding: '6px', textAlign: 'right', fontWeight: '600', width: '70px' }}>金額</th>
          </tr>
        </thead>
        <tbody>
          {Object.entries(groupedItems).map(([category, items]) => (
            <React.Fragment key={category}>
              <tr style={{ background: '#f3f4f6' }}>
                <td colSpan={showRole ? 6 : 5} style={{ padding: '5px 6px', fontWeight: '600', color: '#374151', borderBottom: '1px solid #e5e7eb' }}>{category}</td>
              </tr>
              {items.map((item, idx) => (
                <tr key={idx} style={{ borderBottom: '1px solid #e5e7eb' }}>
                  <td style={{ padding: '6px', color: '#374151' }}>{item.content}</td>
                  {showRole && <td style={{ padding: '6px', color: '#666', fontSize: '9px' }}>{item.role}</td>}
                  <td style={{ padding: '6px', textAlign: 'right' }}>{item.quantity}</td>
                  <td style={{ padding: '6px', textAlign: 'center' }}>{item.unit}</td>
                  <td style={{ padding: '6px', textAlign: 'right' }}>{formatNumber(item.unitPrice)}</td>
                  <td style={{ padding: '6px', textAlign: 'right', fontWeight: '600' }}>{formatNumber(item.quantity * item.unitPrice)}</td>
                </tr>
              ))}
            </React.Fragment>
          ))}
        </tbody>
        <tfoot>
          <tr style={{ borderTop: '2px solid #1a1f36' }}>
            <td colSpan={showRole ? 5 : 4} style={{ padding: '6px', textAlign: 'right', fontWeight: '600' }}>小計</td>
            <td style={{ padding: '6px', textAlign: 'right', fontWeight: '600' }}>{formatNumber(subtotal)}</td>
          </tr>
          {estimate.discount > 0 && (
            <tr>
              <td colSpan={showRole ? 5 : 4} style={{ padding: '6px', textAlign: 'right', color: '#dc2626' }}>出精値引き</td>
              <td style={{ padding: '6px', textAlign: 'right', color: '#dc2626' }}>-{formatNumber(estimate.discount)}</td>
            </tr>
          )}
          <tr>
            <td colSpan={showRole ? 5 : 4} style={{ padding: '6px', textAlign: 'right' }}>消費税（10%）</td>
            <td style={{ padding: '6px', textAlign: 'right' }}>{formatNumber(tax)}</td>
          </tr>
          <tr style={{ background: '#f9fafb' }}>
            <td colSpan={showRole ? 5 : 4} style={{ padding: '8px 6px', textAlign: 'right', fontWeight: '700', fontSize: '12px' }}>合計</td>
            <td style={{ padding: '8px 6px', textAlign: 'right', fontWeight: '700', fontSize: '12px' }}>{formatNumber(total)}</td>
          </tr>
        </tfoot>
      </table>
      <div style={{ padding: '10px 12px', background: '#f9fafb', borderRadius: '4px', fontSize: '9px', color: '#666', lineHeight: '1.6' }}>
        <p style={{ fontWeight: '600', marginBottom: '4px', color: '#374151' }}>【備考】</p>
        {estimate.notes.split('\n').map((line, idx) => <p key={idx}>・{line}</p>)}
      </div>
      <p style={{ textAlign: 'right', marginTop: '20px', fontSize: '11px', color: '#666' }}>以上</p>
    </div>
  );
});

export default function EstimateFlow() {
  const [selectedPattern, setSelectedPattern] = useState('webSiteConstruction');
  const [projects, setProjects] = useState([]);
  const [showSaved, setShowSaved] = useState(false);
  const [activeTab, setActiveTab] = useState('edit');
  const [showRole, setShowRole] = useState(true);
  const printRef = useRef();

  // LocalStorageから読み込み
  useEffect(() => {
    try {
      const saved = localStorage.getItem(STORAGE_KEY);
      if (saved) setProjects(JSON.parse(saved));
    } catch (e) {}
  }, []);

  // LocalStorageへ保存
  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(projects));
    } catch (e) {}
  }, [projects]);

  const createEstimate = (patternId) => {
    const pattern = ESTIMATE_PATTERNS[patternId];
    const today = new Date().toISOString().split('T')[0];
    return {
      id: Date.now().toString(),
      patternId,
      clientName: '',
      projectName: '', // 案件名
      issueDate: today,
      validUntil: calcValidUntil(today),
      paymentTerms: DEFAULT_PAYMENT_TERMS,
      subject: '',
      items: pattern.defaultItems.map(item => ({ ...item })),
      discount: 0, // 出精値引き
      notes: DEFAULT_NOTES.join('\n'),
      createdAt: null,
      updatedAt: null,
    };
  };

  const [estimate, setEstimate] = useState(createEstimate('webSiteConstruction'));

  const handleSelectPattern = (patternId) => {
    setSelectedPattern(patternId);
    setEstimate(createEstimate(patternId));
  };

  const handleItemChange = (index, field, value) => {
    const newItems = [...estimate.items];
    newItems[index] = { ...newItems[index], [field]: value };
    setEstimate({ ...estimate, items: newItems });
  };

  const addItem = () => {
    setEstimate({ ...estimate, items: [...estimate.items, { category: '', content: '', role: '', quantity: 1, unit: '式', unitPrice: 0, note: '' }] });
  };

  const removeItem = (index) => {
    setEstimate({ ...estimate, items: estimate.items.filter((_, i) => i !== index) });
  };

  const handleSave = () => {
    const now = new Date().toISOString();
    const existingIndex = projects.findIndex(p => p.id === estimate.id);
    
    if (existingIndex >= 0) {
      // 既存案件を更新
      const updated = [...projects];
      updated[existingIndex] = { ...estimate, updatedAt: now };
      setProjects(updated);
      alert('✅ 案件を更新しました');
    } else {
      // 新規案件として保存
      const newProject = { ...estimate, createdAt: now, updatedAt: now };
      setProjects([newProject, ...projects]);
      setEstimate(newProject);
      alert('✅ 新規案件として保存しました');
    }
  };

  const handleLoadProject = (project) => {
    setEstimate(project);
    setSelectedPattern(project.patternId);
    setShowSaved(false);
  };

  const handleDeleteProject = (id) => {
    if (confirm('この案件を削除しますか？')) {
      setProjects(projects.filter(p => p.id !== id));
    }
  };

  const handleExport = (format) => {
    if (format === 'excel') exportToExcel(estimate, showRole);
    else if (format === 'csv') exportToCSV(estimate, showRole);
    else if (format === 'pdf') window.print();
  };

  // 発行日変更時に有効期限も更新
  const handleIssueDateChange = (date) => {
    setEstimate({ ...estimate, issueDate: date, validUntil: calcValidUntil(date) });
  };

  const subtotal = estimate.items.reduce((sum, item) => sum + (item.quantity * item.unitPrice), 0);
  const discountedSubtotal = estimate.discount > 0 ? subtotal - estimate.discount : subtotal;
  const tax = Math.floor(discountedSubtotal * 0.1);
  const total = discountedSubtotal + tax;

  return (
    <div style={{ display: 'flex', height: '100vh', fontFamily: 'system-ui, -apple-system, sans-serif' }}>
      {/* 左ペイン */}
      <div style={{ width: '260px', minWidth: '260px', background: 'linear-gradient(180deg, #1a1f36 0%, #0d1117 100%)', borderRight: '1px solid rgba(255,255,255,0.08)', display: 'flex', flexDirection: 'column', overflow: 'hidden' }}>
        <div style={{ padding: '20px 16px', borderBottom: '1px solid rgba(255,255,255,0.08)' }}>
          <h1 style={{ fontSize: '16px', fontWeight: '700', color: '#fff', margin: 0 }}>見積書作成ツール</h1>
          <p style={{ fontSize: '11px', color: 'rgba(255,255,255,0.5)', margin: '6px 0 0 0' }}>EstimateFlow v3.0</p>
        </div>
        <div style={{ display: 'flex', padding: '10px 12px', gap: '6px', borderBottom: '1px solid rgba(255,255,255,0.08)' }}>
          <button onClick={() => setShowSaved(false)} style={{ flex: 1, padding: '8px', border: 'none', borderRadius: '6px', fontSize: '12px', fontWeight: '600', cursor: 'pointer', background: !showSaved ? 'linear-gradient(135deg, #667eea 0%, #764ba2 100%)' : 'rgba(255,255,255,0.05)', color: !showSaved ? '#fff' : 'rgba(255,255,255,0.6)' }}>📋 パターン</button>
          <button onClick={() => setShowSaved(true)} style={{ flex: 1, padding: '8px', border: 'none', borderRadius: '6px', fontSize: '12px', fontWeight: '600', cursor: 'pointer', background: showSaved ? 'linear-gradient(135deg, #667eea 0%, #764ba2 100%)' : 'rgba(255,255,255,0.05)', color: showSaved ? '#fff' : 'rgba(255,255,255,0.6)' }}>📁 案件 ({projects.length})</button>
        </div>
        <div style={{ flex: 1, overflow: 'auto', padding: '12px' }}>
          {!showSaved ? (
            <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
              {Object.values(ESTIMATE_PATTERNS).map((pattern) => (
                <button key={pattern.id} onClick={() => handleSelectPattern(pattern.id)} style={{ padding: '12px', border: selectedPattern === pattern.id ? '2px solid #667eea' : '1px solid rgba(255,255,255,0.1)', borderRadius: '10px', background: selectedPattern === pattern.id ? 'rgba(102, 126, 234, 0.15)' : 'rgba(255,255,255,0.03)', cursor: 'pointer', textAlign: 'left' }}>
                  <div style={{ fontSize: '13px', fontWeight: '600', color: selectedPattern === pattern.id ? '#667eea' : '#fff', marginBottom: '2px' }}>{pattern.name}</div>
                  <div style={{ fontSize: '10px', color: 'rgba(255,255,255,0.5)' }}>{pattern.description}</div>
                </button>
              ))}
            </div>
          ) : (
            <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
              {projects.length === 0 ? (
                <div style={{ padding: '30px 16px', textAlign: 'center', color: 'rgba(255,255,255,0.4)', fontSize: '12px' }}>保存された案件がありません</div>
              ) : (
                projects.map((proj) => (
                  <div key={proj.id} style={{ padding: '12px', border: estimate.id === proj.id ? '2px solid #667eea' : '1px solid rgba(255,255,255,0.1)', borderRadius: '8px', background: estimate.id === proj.id ? 'rgba(102, 126, 234, 0.15)' : 'rgba(255,255,255,0.03)' }}>
                    <div onClick={() => handleLoadProject(proj)} style={{ cursor: 'pointer' }}>
                      <div style={{ fontSize: '12px', fontWeight: '600', color: '#fff', marginBottom: '2px', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{proj.projectName || proj.clientName || '未設定'}</div>
                      <div style={{ fontSize: '10px', color: 'rgba(255,255,255,0.5)' }}>{proj.subject || '件名未設定'}</div>
                      <div style={{ fontSize: '9px', color: 'rgba(255,255,255,0.35)', marginTop: '4px' }}>更新: {formatDate(proj.updatedAt)}</div>
                    </div>
                    <button onClick={() => handleDeleteProject(proj.id)} style={{ marginTop: '6px', padding: '4px 8px', border: 'none', borderRadius: '4px', background: 'rgba(239,68,68,0.2)', color: '#ef4444', fontSize: '10px', cursor: 'pointer' }}>削除</button>
                  </div>
                ))
              )}
            </div>
          )}
        </div>
      </div>

      {/* 右ペイン */}
      <div style={{ flex: 1, background: '#f5f7fa', display: 'flex', flexDirection: 'column', overflow: 'hidden' }}>
        {/* ツールバー */}
        <div style={{ padding: '12px 20px', background: '#fff', borderBottom: '1px solid #e5e7eb', display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: '8px' }}>
          <div style={{ display: 'flex', gap: '6px', alignItems: 'center' }}>
            <button onClick={() => setActiveTab('edit')} style={{ padding: '8px 16px', border: 'none', borderRadius: '6px', fontSize: '12px', fontWeight: '600', cursor: 'pointer', background: activeTab === 'edit' ? '#1a1f36' : '#f3f4f6', color: activeTab === 'edit' ? '#fff' : '#374151' }}>✏️ 編集</button>
            <button onClick={() => setActiveTab('preview')} style={{ padding: '8px 16px', border: 'none', borderRadius: '6px', fontSize: '12px', fontWeight: '600', cursor: 'pointer', background: activeTab === 'preview' ? '#1a1f36' : '#f3f4f6', color: activeTab === 'preview' ? '#fff' : '#374151' }}>👁️ プレビュー</button>
            <label style={{ display: 'flex', alignItems: 'center', gap: '6px', marginLeft: '12px', fontSize: '12px', color: '#6b7280', cursor: 'pointer' }}>
              <input type="checkbox" checked={showRole} onChange={(e) => setShowRole(e.target.checked)} style={{ cursor: 'pointer' }} />
              ロール表示
            </label>
          </div>
          <div style={{ display: 'flex', gap: '6px' }}>
            <button onClick={handleSave} style={{ padding: '8px 14px', border: 'none', borderRadius: '6px', fontSize: '12px', fontWeight: '600', cursor: 'pointer', background: 'linear-gradient(135deg, #10b981 0%, #059669 100%)', color: '#fff' }}>💾 保存</button>
            <button onClick={() => handleExport('excel')} style={{ padding: '8px 12px', border: 'none', borderRadius: '6px', fontSize: '12px', fontWeight: '600', cursor: 'pointer', background: 'linear-gradient(135deg, #22c55e 0%, #16a34a 100%)', color: '#fff' }}>📊 Excel</button>
            <button onClick={() => handleExport('csv')} style={{ padding: '8px 12px', border: 'none', borderRadius: '6px', fontSize: '12px', fontWeight: '600', cursor: 'pointer', background: 'linear-gradient(135deg, #f59e0b 0%, #d97706 100%)', color: '#fff' }}>📝 CSV</button>
            <button onClick={() => handleExport('pdf')} style={{ padding: '8px 12px', border: 'none', borderRadius: '6px', fontSize: '12px', fontWeight: '600', cursor: 'pointer', background: 'linear-gradient(135deg, #ef4444 0%, #dc2626 100%)', color: '#fff' }}>📄 PDF</button>
          </div>
        </div>

        {/* メインコンテンツ */}
        <div style={{ flex: 1, overflow: 'auto', padding: '20px' }}>
          {activeTab === 'edit' ? (
            <div style={{ maxWidth: '900px', margin: '0 auto', background: '#fff', borderRadius: '12px', boxShadow: '0 2px 16px rgba(0,0,0,0.06)', padding: '24px' }}>
              {/* 基本情報 */}
              <div style={{ marginBottom: '24px' }}>
                <h2 style={{ fontSize: '14px', fontWeight: '700', color: '#1a1f36', marginBottom: '16px', display: 'flex', alignItems: 'center', gap: '8px' }}>
                  <span style={{ background: 'linear-gradient(135deg, #667eea 0%, #764ba2 100%)', width: '3px', height: '16px', borderRadius: '2px' }}></span>
                  基本情報
                </h2>
                <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '12px' }}>
                  <div>
                    <label style={{ display: 'block', fontSize: '11px', color: '#6b7280', marginBottom: '4px' }}>案件名（管理用）</label>
                    <input type="text" value={estimate.projectName} onChange={(e) => setEstimate({ ...estimate, projectName: e.target.value })} placeholder="〇〇プロジェクト" style={{ width: '100%', padding: '10px 12px', border: '1px solid #e5e7eb', borderRadius: '6px', fontSize: '13px', outline: 'none', boxSizing: 'border-box' }} />
                  </div>
                  <div>
                    <label style={{ display: 'block', fontSize: '11px', color: '#6b7280', marginBottom: '4px' }}>宛名（クライアント名）</label>
                    <input type="text" value={estimate.clientName} onChange={(e) => setEstimate({ ...estimate, clientName: e.target.value })} placeholder="株式会社〇〇" style={{ width: '100%', padding: '10px 12px', border: '1px solid #e5e7eb', borderRadius: '6px', fontSize: '13px', outline: 'none', boxSizing: 'border-box' }} />
                  </div>
                  <div>
                    <label style={{ display: 'block', fontSize: '11px', color: '#6b7280', marginBottom: '4px' }}>発行日</label>
                    <input type="date" value={estimate.issueDate} onChange={(e) => handleIssueDateChange(e.target.value)} style={{ width: '100%', padding: '10px 12px', border: '1px solid #e5e7eb', borderRadius: '6px', fontSize: '13px', outline: 'none', boxSizing: 'border-box' }} />
                  </div>
                  <div>
                    <label style={{ display: 'block', fontSize: '11px', color: '#6b7280', marginBottom: '4px' }}>見積有効期限</label>
                    <input type="date" value={estimate.validUntil} onChange={(e) => setEstimate({ ...estimate, validUntil: e.target.value })} style={{ width: '100%', padding: '10px 12px', border: '1px solid #e5e7eb', borderRadius: '6px', fontSize: '13px', outline: 'none', boxSizing: 'border-box' }} />
                  </div>
                  <div style={{ gridColumn: '1 / -1' }}>
                    <label style={{ display: 'block', fontSize: '11px', color: '#6b7280', marginBottom: '4px' }}>件名</label>
                    <input type="text" value={estimate.subject} onChange={(e) => setEstimate({ ...estimate, subject: e.target.value })} placeholder="〇〇様　Webサイト構築　概算御見積" style={{ width: '100%', padding: '10px 12px', border: '1px solid #e5e7eb', borderRadius: '6px', fontSize: '13px', outline: 'none', boxSizing: 'border-box' }} />
                  </div>
                  <div style={{ gridColumn: '1 / -1' }}>
                    <label style={{ display: 'block', fontSize: '11px', color: '#6b7280', marginBottom: '4px' }}>支払方法</label>
                    <input type="text" value={estimate.paymentTerms} onChange={(e) => setEstimate({ ...estimate, paymentTerms: e.target.value })} placeholder="毎月末日締め翌月末日銀行振込" style={{ width: '100%', padding: '10px 12px', border: '1px solid #e5e7eb', borderRadius: '6px', fontSize: '13px', outline: 'none', boxSizing: 'border-box' }} />
                  </div>
                </div>
              </div>

              {/* 明細 */}
              <div style={{ marginBottom: '24px' }}>
                <h2 style={{ fontSize: '14px', fontWeight: '700', color: '#1a1f36', marginBottom: '16px', display: 'flex', alignItems: 'center', gap: '8px' }}>
                  <span style={{ background: 'linear-gradient(135deg, #667eea 0%, #764ba2 100%)', width: '3px', height: '16px', borderRadius: '2px' }}></span>
                  見積明細
                </h2>
                <div style={{ border: '1px solid #e5e7eb', borderRadius: '10px', overflow: 'hidden', overflowX: 'auto' }}>
                  <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '12px', minWidth: '700px' }}>
                    <thead>
                      <tr style={{ background: '#f9fafb' }}>
                        <th style={{ padding: '10px 8px', textAlign: 'left', fontWeight: '600', color: '#374151', borderBottom: '1px solid #e5e7eb', width: '70px' }}>カテゴリ</th>
                        <th style={{ padding: '10px 8px', textAlign: 'left', fontWeight: '600', color: '#374151', borderBottom: '1px solid #e5e7eb' }}>内容</th>
                        {showRole && <th style={{ padding: '10px 8px', textAlign: 'left', fontWeight: '600', color: '#374151', borderBottom: '1px solid #e5e7eb', width: '90px' }}>ロール</th>}
                        <th style={{ padding: '10px 8px', textAlign: 'right', fontWeight: '600', color: '#374151', borderBottom: '1px solid #e5e7eb', width: '50px' }}>数量</th>
                        <th style={{ padding: '10px 8px', textAlign: 'left', fontWeight: '600', color: '#374151', borderBottom: '1px solid #e5e7eb', width: '45px' }}>単位</th>
                        <th style={{ padding: '10px 8px', textAlign: 'right', fontWeight: '600', color: '#374151', borderBottom: '1px solid #e5e7eb', width: '80px' }}>単価</th>
                        <th style={{ padding: '10px 8px', textAlign: 'right', fontWeight: '600', color: '#374151', borderBottom: '1px solid #e5e7eb', width: '90px' }}>金額</th>
                        <th style={{ padding: '10px 8px', width: '32px', borderBottom: '1px solid #e5e7eb' }}></th>
                      </tr>
                    </thead>
                    <tbody>
                      {estimate.items.map((item, index) => (
                        <tr key={index} style={{ borderBottom: '1px solid #f3f4f6' }}>
                          <td style={{ padding: '4px' }}><input type="text" value={item.category} onChange={(e) => handleItemChange(index, 'category', e.target.value)} style={{ width: '100%', padding: '6px', border: '1px solid transparent', borderRadius: '4px', fontSize: '11px', background: 'transparent', outline: 'none', boxSizing: 'border-box' }} /></td>
                          <td style={{ padding: '4px' }}><input type="text" value={item.content} onChange={(e) => handleItemChange(index, 'content', e.target.value)} style={{ width: '100%', padding: '6px', border: '1px solid transparent', borderRadius: '4px', fontSize: '11px', background: 'transparent', outline: 'none', boxSizing: 'border-box' }} /></td>
                          {showRole && (
                            <td style={{ padding: '4px' }}>
                              <select value={item.role} onChange={(e) => { const role = e.target.value; handleItemChange(index, 'role', role); if (ROLE_PRICES[role]) handleItemChange(index, 'unitPrice', ROLE_PRICES[role]); }} style={{ width: '100%', padding: '6px', border: '1px solid transparent', borderRadius: '4px', fontSize: '10px', background: 'transparent', outline: 'none' }}>
                                <option value="">選択</option>
                                {Object.keys(ROLE_PRICES).map(role => <option key={role} value={role}>{role}</option>)}
                                <option value="-">-</option>
                              </select>
                            </td>
                          )}
                          <td style={{ padding: '4px' }}><input type="number" value={item.quantity} onChange={(e) => handleItemChange(index, 'quantity', parseFloat(e.target.value) || 0)} style={{ width: '100%', padding: '6px', border: '1px solid transparent', borderRadius: '4px', fontSize: '11px', textAlign: 'right', background: 'transparent', outline: 'none', boxSizing: 'border-box' }} /></td>
                          <td style={{ padding: '4px' }}>
                            <select value={item.unit} onChange={(e) => handleItemChange(index, 'unit', e.target.value)} style={{ width: '100%', padding: '6px', border: '1px solid transparent', borderRadius: '4px', fontSize: '11px', background: 'transparent', outline: 'none' }}>
                              <option value="人日">人日</option><option value="式">式</option><option value="本">本</option><option value="点">点</option><option value="P">P</option><option value="ヶ月">ヶ月</option>
                            </select>
                          </td>
                          <td style={{ padding: '4px' }}><input type="number" value={item.unitPrice} onChange={(e) => handleItemChange(index, 'unitPrice', parseInt(e.target.value) || 0)} style={{ width: '100%', padding: '6px', border: '1px solid transparent', borderRadius: '4px', fontSize: '11px', textAlign: 'right', background: 'transparent', outline: 'none', boxSizing: 'border-box' }} /></td>
                          <td style={{ padding: '8px', textAlign: 'right', fontWeight: '600', color: '#1a1f36', fontSize: '11px' }}>{formatCurrency(item.quantity * item.unitPrice)}</td>
                          <td style={{ padding: '4px', textAlign: 'center' }}><button onClick={() => removeItem(index)} style={{ width: '24px', height: '24px', border: 'none', borderRadius: '4px', background: '#fef2f2', color: '#ef4444', cursor: 'pointer', fontSize: '12px' }}>×</button></td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
                <button onClick={addItem} style={{ marginTop: '10px', padding: '8px 16px', border: '2px dashed #e5e7eb', borderRadius: '6px', background: 'transparent', color: '#6b7280', fontSize: '12px', fontWeight: '600', cursor: 'pointer', width: '100%' }}>＋ 項目を追加</button>
              </div>

              {/* 金額サマリー */}
              <div style={{ background: '#f9fafb', borderRadius: '10px', padding: '20px', marginBottom: '24px' }}>
                <div style={{ display: 'flex', justifyContent: 'flex-end', marginBottom: '8px' }}>
                  <div style={{ width: '280px', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                    <span style={{ color: '#6b7280', fontSize: '13px' }}>小計</span>
                    <span style={{ fontWeight: '600', fontSize: '13px' }}>{formatCurrency(subtotal)}</span>
                  </div>
                </div>
                <div style={{ display: 'flex', justifyContent: 'flex-end', marginBottom: '8px' }}>
                  <div style={{ width: '280px', display: 'flex', justifyContent: 'space-between', alignItems: 'center', gap: '8px' }}>
                    <span style={{ color: '#dc2626', fontSize: '13px' }}>出精値引き</span>
                    <div style={{ display: 'flex', alignItems: 'center', gap: '4px' }}>
                      <span style={{ color: '#dc2626' }}>-¥</span>
                      <input 
                        type="number" 
                        value={estimate.discount} 
                        onChange={(e) => setEstimate({ ...estimate, discount: parseInt(e.target.value) || 0 })} 
                        style={{ width: '100px', padding: '6px 8px', border: '1px solid #fca5a5', borderRadius: '4px', fontSize: '13px', textAlign: 'right', outline: 'none', background: '#fef2f2' }} 
                      />
                    </div>
                  </div>
                </div>
                <div style={{ display: 'flex', justifyContent: 'flex-end', marginBottom: '8px' }}>
                  <div style={{ width: '280px', display: 'flex', justifyContent: 'space-between' }}>
                    <span style={{ color: '#6b7280', fontSize: '13px' }}>消費税（10%）</span>
                    <span style={{ fontWeight: '600', fontSize: '13px' }}>{formatCurrency(tax)}</span>
                  </div>
                </div>
                <div style={{ display: 'flex', justifyContent: 'flex-end', paddingTop: '10px', borderTop: '2px solid #e5e7eb' }}>
                  <div style={{ width: '280px', display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
                    <span style={{ color: '#1a1f36', fontSize: '14px', fontWeight: '700' }}>合計</span>
                    <span style={{ fontWeight: '700', fontSize: '20px', color: '#667eea' }}>{formatCurrency(total)}</span>
                  </div>
                </div>
              </div>

              {/* 注意事項 */}
              <div>
                <h2 style={{ fontSize: '14px', fontWeight: '700', color: '#1a1f36', marginBottom: '12px', display: 'flex', alignItems: 'center', gap: '8px' }}>
                  <span style={{ background: 'linear-gradient(135deg, #667eea 0%, #764ba2 100%)', width: '3px', height: '16px', borderRadius: '2px' }}></span>
                  注意事項
                </h2>
                <textarea value={estimate.notes} onChange={(e) => setEstimate({ ...estimate, notes: e.target.value })} rows={3} style={{ width: '100%', padding: '12px', border: '1px solid #e5e7eb', borderRadius: '6px', fontSize: '12px', resize: 'vertical', outline: 'none', lineHeight: '1.6', boxSizing: 'border-box' }} />
              </div>
            </div>
          ) : (
            <div style={{ maxWidth: '700px', margin: '0 auto', boxShadow: '0 4px 24px rgba(0,0,0,0.1)' }}>
              <PrintableEstimate ref={printRef} estimate={estimate} showRole={showRole} />
            </div>
          )}
        </div>
      </div>

      <style>{`
        @media print {
          body * { visibility: hidden; }
          .print-area, .print-area * { visibility: visible; }
          .print-area { position: absolute; left: 0; top: 0; width: 100%; }
        }
      `}</style>
    </div>
  );
}
