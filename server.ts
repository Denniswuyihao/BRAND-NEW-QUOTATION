import express from 'express';
import path from 'path';
import { createServer as createViteServer } from 'vite';
import { GoogleGenAI } from '@google/genai';
import dotenv from 'dotenv';
import { MOCK_LESSO_CATALOG } from './src/data.js';

dotenv.config();

const app = express();
const PORT = 3000;

app.use(express.json({ limit: '50mb' }));

app.post('/api/parse-requirements', async (req, res) => {
  try {
    const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY });
    const { rawText, excelData, catalog } = req.body;
    const activeCatalog = catalog && catalog.length > 0 ? catalog : MOCK_LESSO_CATALOG;

    if (!rawText && (!excelData || excelData.length === 0)) {
      return res.status(400).json({ error: 'Text requirement or file data is required' });
    }

    const systemInstruction = `
      You are an expert sales assistant and data analyst for Lesso (联塑) products.
      The user will provide requirements either as raw text or as a raw JSON array representing diverse Excel rows with unpredictable/messy headers.

      Task 1: Use your AI capability to interpret diverse headers. Identify product requirements (name, specs, models) and quantities.
      Task 2: Compare each extracted requirement to the provided Internal Catalog.
      Task 3: If a product exists in the Internal Catalog, map it into "matchedProducts".
      Task 4: If a product is NOT in the Internal Catalog (or significantly different), extract it into "newCatalogProducts" so it can be added to the system's product library. Give it a generated SKU if missing. Assume a base price of 0 if unknown. Include the suggested quantity for the quotation.

      Internal Catalog Summary:
      ${JSON.stringify(activeCatalog.map((p: any) => ({ id: p.id, sku: p.sku, name: p.name, spec: p.spec })), null, 2)}
      
      Reply STRICTLY in JSON format matching this schema:
      {
        "matchedProducts": [
          {
            "id": "Matching Internal Catalog Product ID",
            "suggestedQuantity": 100,
            "confidence": "High|Medium|Low",
            "reason": "Brief explanation"
          }
        ],
        "newCatalogProducts": [
          {
            "sku": "Extracted or Generated SKU",
            "name": "Extracted Product Name",
            "spec": "Extracted Specifications",
            "suggestedQuantity": 50,
            "category": "Inferred Category",
            "basePriceUSD": 0,
            "basePriceRMB": 0
          }
        ]
      }
    `;

    const contentToAnalyze = excelData ? JSON.stringify(excelData) : rawText;

    const response = await ai.models.generateContent({
      model: 'gemini-2.5-pro',
      contents: contentToAnalyze,
      config: {
        systemInstruction,
        responseMimeType: 'application/json',
      }
    });

    if (!response.text) {
      throw new Error('Failed to parse from AI.');
    }

    const resultData = JSON.parse(response.text);

    // Map the returned IDs back to full product objects
    const enrichedMatchedProducts = (resultData.matchedProducts || []).map((match: any) => {
      return {
        ...match,
        product: activeCatalog.find((p: any) => p.id === match.id) || null
      };
    }).filter((m: any) => m.product !== null);

    res.json({
      matchedProducts: enrichedMatchedProducts,
      newCatalogProducts: resultData.newCatalogProducts || []
    });

  } catch (error) {
    console.error('Error processing requirements:', error);
    res.status(500).json({ error: 'Failed to process requirements.' });
  }
});

async function startServer() {
  if (process.env.NODE_ENV !== 'production') {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distPath = path.join(process.cwd(), 'dist');
    app.use(express.static(distPath));
    app.get('*', (req, res) => {
      res.sendFile(path.join(distPath, 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Server running on http://localhost:${PORT}`);
  });
}

startServer();
