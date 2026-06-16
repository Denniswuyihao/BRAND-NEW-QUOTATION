import * as XLSX from 'xlsx';
import jsPDF from 'jspdf';
import autoTable from 'jspdf-autotable';
import { QuotationItem } from '../types';

interface ExportData {
  items: QuotationItem[];
  currency: 'USD' | 'RMB';
  totalPrice: number;
  totalVolume: number;
}

export function exportToExcel({ items, currency, totalPrice, totalVolume }: ExportData) {
  const dateStr = new Date().toISOString().split('T')[0];
  const aoa: any[][] = [];

  // Row 1: Title
  aoa.push(['LESSO 联盟外贸报价单', '', '', '', '', '', '', '', '', '', '', '']);
  
  // Row 2: Customer info headers
  aoa.push(['客户', '', '报价单号', '', '日期', dateStr, '价格规则', '原价 / Original Price', '', '', '', '']);
  
  // Row 3: Table Headers
  aoa.push([
    'SAP号', 
    '分类', 
    '品名型号', 
    '图片', 
    '描述', 
    '单位', 
    '单价', 
    '数量', 
    '金额', 
    'Qty/CTN', 
    'CBM', 
    'CBM'
  ]);

  let totalQty = 0;
  let totalBoxCbmSum = 0;

  items.forEach((item) => {
    const finalPrice = Number(item.product[`basePrice${currency}` as keyof typeof item.product] || 0) * (1 + item.profitMargin / 100);
    const itemTotal = finalPrice * item.quantity;
    
    const boxCbm = item.product.boxVolumeCBM || 0;
    const itemCartons = item.quantity / (item.product.pcsPerBox || 1);
    const itemTotalCBM = itemCartons * boxCbm;

    totalQty += item.quantity;
    totalBoxCbmSum += boxCbm;

    const classification = item.product.material ? `${item.product.material} / ${item.product.category}` : item.product.category;
    const desc = `${item.product.name} ${item.product.spec}`;

    aoa.push([
      item.product.sku,                                    // SAP号
      classification,                                      // 分类
      desc,                                                // 品名型号
      '',                                                  // 图片 
      desc,                                                // 描述
      'PC',                                                // 单位
      `${currency} ${finalPrice.toFixed(2)}`,              // 单价
      item.quantity,                                       // 数量
      `${currency} ${itemTotal.toFixed(2)}`,               // 金额
      item.product.pcsPerBox === 1 && Math.abs(boxCbm) < 0.0001 ? '#N/A' : (item.product.pcsPerBox || '#N/A'), // Qty/CTN
      boxCbm.toFixed(4),                                   // Box CBM
      itemTotalCBM.toFixed(4)                              // Total CBM
    ]);
  });

  // Footer Row
  aoa.push([
    '合计', '', '', '', '', '', '', 
    totalQty,                                             // 数量
    `${currency} ${totalPrice.toFixed(2)}`,               // 金额 Total
    '',                                                   // Qty/CTN
    totalBoxCbmSum.toFixed(4),                            // CBM Box sum
    totalVolume.toFixed(4)                                // Total CBM sum
  ]);

  const worksheet = XLSX.utils.aoa_to_sheet(aoa);

  if(!worksheet['!merges']) worksheet['!merges'] = [];
  worksheet['!merges'].push(
    { s: { r: 0, c: 0 }, e: { r: 0, c: 11 } },                     // Title A1:L1
    { s: { r: aoa.length - 1, c: 0 }, e: { r: aoa.length - 1, c: 6 } } // "合计" Span
  );

  worksheet['!cols'] = [
    { wch: 15 }, // SAP号
    { wch: 20 }, // 分类
    { wch: 35 }, // 品名型号
    { wch: 8 },  // 图片
    { wch: 35 }, // 描述
    { wch: 6 },  // 单位
    { wch: 12 }, // 单价
    { wch: 8 },  // 数量
    { wch: 14 }, // 金额
    { wch: 10 }, // Qty/CTN
    { wch: 10 }, // CBM Box
    { wch: 10 }, // CBM Total
  ];

  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, worksheet, 'Quotation');
  
  // --- Create Container Loading Plan Sheet ("装柜方案") ---
  const planAoa: any[][] = [];
  planAoa.push(['LESSO 装柜方案 (Container Loading Plan)', '', '', '', '']);
  planAoa.push(['日期', dateStr, '', '总预计体积 (Total CBM):', totalVolume.toFixed(4)]);
  planAoa.push([]);

  // Simple greedy calculation based on 68 CBM for 40HQ and 28 CBM for 20GP
  const containerHQCap = 68;
  const containerGPCap = 28;
  let remainingVolume = totalVolume;
  
  const num40HQ = Math.floor(remainingVolume / containerHQCap);
  remainingVolume -= num40HQ * containerHQCap;
  
  const num20GP = Math.ceil(remainingVolume / containerGPCap);

  planAoa.push(['装运建议 (Shipping Suggestion):', `需要 ${num40HQ} 个 40HQ 和 ${num20GP} 个 20GP`, '', '', '']);
  planAoa.push([]);

  planAoa.push(['SAP号', '品名型号', '数量', '外箱体积 (CBM/Box)', '总计体积 (Total CBM)']);
  
  items.forEach((item) => {
    const boxCbm = item.product.boxVolumeCBM || 0;
    const itemCartons = item.quantity / (item.product.pcsPerBox || 1);
    const itemTotalCBM = itemCartons * boxCbm;

    const desc = `${item.product.name} ${item.product.spec}`;
    planAoa.push([
      item.product.sku,
      desc,
      item.quantity,
      boxCbm.toFixed(4),
      itemTotalCBM.toFixed(4)
    ]);
  });

  const planWorksheet = XLSX.utils.aoa_to_sheet(planAoa);
  if(!planWorksheet['!merges']) planWorksheet['!merges'] = [];
  planWorksheet['!merges'].push(
    { s: { r: 0, c: 0 }, e: { r: 0, c: 4 } },
    { s: { r: 3, c: 1 }, e: { r: 3, c: 3 } }
  );
  planWorksheet['!cols'] = [
    { wch: 15 },
    { wch: 40 },
    { wch: 10 },
    { wch: 20 },
    { wch: 20 },
  ];

  XLSX.utils.book_append_sheet(workbook, planWorksheet, '装柜方案');

  XLSX.writeFile(workbook, `LESSO_Quotation_${dateStr}.xlsx`);
}

export function exportToPDF({ items, currency, totalPrice, totalVolume }: ExportData) {
  const doc = new jsPDF();
  
  doc.setFontSize(18);
  doc.text('Lesso Smart Quotation', 14, 22);

  doc.setFontSize(10);
  doc.text(`Date: ${new Date().toLocaleDateString()}`, 14, 30);
  doc.text(`Currency: ${currency}`, 14, 35);
  doc.text(`Expected Total Volume: ${totalVolume.toFixed(3)} CBM`, 14, 40);

  const tableColumn = ["SKU", "Product Name", "Spec", "Qty", `Price (${currency})`, `Total (${currency})`];
  const tableRows: any[][] = [];

  items.forEach(item => {
    const finalPrice = (item.product[`basePrice${currency}` as keyof typeof item.product] as number) * (1 + item.profitMargin / 100);
    const itemData = [
      item.product.sku,
      item.product.name,
      item.product.spec,
      item.quantity,
      finalPrice.toFixed(2),
      (finalPrice * item.quantity).toFixed(2),
    ];
    tableRows.push(itemData);
  });

  tableRows.push(['', '', '', '', 'Grand Total', totalPrice.toFixed(2)]);

  autoTable(doc, {
    head: [tableColumn],
    body: tableRows,
    startY: 45,
    styles: { fontSize: 8 },
    headStyles: { fillColor: [200, 30, 30] } // Lesso red-ish
  });

  doc.save(`Quotation_${new Date().getTime()}.pdf`);
}
