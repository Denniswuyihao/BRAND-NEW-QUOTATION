import { Product } from './types';

// Helper to calculate volume
const calcCBM = (l: number, w: number, h: number) => Number((l * w * h).toFixed(4));

export const MOCK_LESSO_CATALOG: Product[] = [
  // PVC-U Drainage
  {
    id: 'pvc-drain-110',
    sku: 'LESSO-DRAIN-110',
    name: 'PVC-U Drainage Pipe',
    category: 'Pipe',
    material: 'PVC',
    spec: '110x3.2mm',
    basePriceUSD: 2.50,
    basePriceRMB: 18.00,
    pcsPerBox: 10,
    boxLengthM: 4.0,
    boxWidthM: 0.25,
    boxHeightM: 0.12,
    boxVolumeCBM: calcCBM(4.0, 0.25, 0.12)
  },
  {
    id: 'pvc-drain-160',
    sku: 'LESSO-DRAIN-160',
    name: 'PVC-U Drainage Pipe',
    category: 'Pipe',
    material: 'PVC',
    spec: '160x4.0mm',
    basePriceUSD: 5.20,
    basePriceRMB: 37.50,
    pcsPerBox: 5,
    boxLengthM: 4.0,
    boxWidthM: 0.35,
    boxHeightM: 0.18,
    boxVolumeCBM: calcCBM(4.0, 0.35, 0.18)
  },
  {
    id: 'pvc-elbow-110',
    sku: 'LESSO-FIT-E110',
    name: 'PVC-U 90° Elbow',
    category: 'Fitting',
    material: 'PVC',
    spec: '110mm',
    basePriceUSD: 1.10,
    basePriceRMB: 7.90,
    pcsPerBox: 40,
    boxLengthM: 0.5,
    boxWidthM: 0.4,
    boxHeightM: 0.4,
    boxVolumeCBM: calcCBM(0.5, 0.4, 0.4)
  },
  // PPR Water Supply
  {
    id: 'ppr-water-20',
    sku: 'LESSO-PPR-20',
    name: 'PPR Hot Water Pipe PN20',
    category: 'Pipe',
    material: 'PPR',
    spec: '20x3.4mm',
    basePriceUSD: 1.05,
    basePriceRMB: 7.50,
    pcsPerBox: 50,
    boxLengthM: 4.0,
    boxWidthM: 0.15,
    boxHeightM: 0.15,
    boxVolumeCBM: calcCBM(4.0, 0.15, 0.15)
  },
  {
    id: 'ppr-water-25',
    sku: 'LESSO-PPR-25',
    name: 'PPR Hot Water Pipe PN20',
    category: 'Pipe',
    material: 'PPR',
    spec: '25x4.2mm',
    basePriceUSD: 1.65,
    basePriceRMB: 11.80,
    pcsPerBox: 40,
    boxLengthM: 4.0,
    boxWidthM: 0.18,
    boxHeightM: 0.18,
    boxVolumeCBM: calcCBM(4.0, 0.18, 0.18)
  },
  {
    id: 'ppr-valve-25',
    sku: 'LESSO-VALVE-25',
    name: 'PPR Stop Valve',
    category: 'Valve',
    material: 'PPR',
    spec: '25mm',
    basePriceUSD: 2.80,
    basePriceRMB: 20.00,
    pcsPerBox: 60,
    boxLengthM: 0.45,
    boxWidthM: 0.35,
    boxHeightM: 0.3,
    boxVolumeCBM: calcCBM(0.45, 0.35, 0.3)
  },
  // PE Gas/Water
  {
    id: 'pe-water-63',
    sku: 'LESSO-PE-63',
    name: 'HDPE Water Pipe PN16',
    category: 'Pipe',
    material: 'PE',
    spec: '63x5.8mm',
    basePriceUSD: 4.50,
    basePriceRMB: 32.40,
    pcsPerBox: 1, // Usually sold in rolls or single 6m lengths, assuming 5.8m straight length for calculation here
    boxLengthM: 5.8,
    boxWidthM: 0.063,
    boxHeightM: 0.063,
    boxVolumeCBM: calcCBM(5.8, 0.063, 0.063)
  }
];

export const CONTAINER_CAPACITY = {
  '20GP': 28, // approx CBM
  '40HQ': 68, // approx CBM
};
