/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import { GoogleGenAI, Type } from "@google/genai";

const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY || "" });

export interface Placeholder {
  key: string; 
  originalText: string; 
  pageIndex: number;
  x: number; 
  y: number; 
}

export interface ExtractedData {
  [key: string]: string;
}

/**
 * Detect placeholders in the template images
 */
export async function detectPlaceholders(pageImages: string[]): Promise<Placeholder[]> {
  const prompt = `
    Analyze the following document pages and identify all text placeholders that are enclosed in double curly braces, like {{PlaceholderName}} or {{Key}}.
    For each placeholder found, return the key, original text, page index, and coordinates.
  `;

  const imageParts = pageImages.map(img => ({
    inlineData: {
      data: img.split(',')[1],
      mimeType: "image/jpeg"
    }
  }));

  try {
    const response = await ai.models.generateContent({
      model: "gemini-3.5-flash",
      contents: {
        parts: [
          { text: prompt },
          ...imageParts
        ]
      },
      config: {
        responseMimeType: "application/json",
        responseSchema: {
          type: Type.ARRAY,
          items: {
            type: Type.OBJECT,
            properties: {
              key: { type: Type.STRING, description: "The text key inside the curly braces" },
              originalText: { type: Type.STRING, description: "The full text including braces" },
              pageIndex: { type: Type.NUMBER, description: "0-based page index" },
              x: { type: Type.NUMBER, description: "Horizontal position (0-100)" },
              y: { type: Type.NUMBER, description: "Vertical position (0-100)" }
            },
            required: ["key", "originalText", "pageIndex", "x", "y"]
          }
        }
      }
    });

    const text = response.text || "[]";
    console.log("Detected placeholders JSON:", text);
    return JSON.parse(text);
  } catch (e) {
    console.error("Failed to detect placeholders:", e);
    return [];
  }
}

/**
 * Extract data from source images based on the target placeholders
 */
export async function extractDataForPlaceholders(sourceImages: string[], placeholders: string[]): Promise<ExtractedData> {
  if (placeholders.length === 0) return {};

  console.log("Extracting for placeholders:", placeholders);

  // Define dynamic schema
  const properties: any = {};
  placeholders.forEach(key => {
    properties[key] = { type: Type.STRING };
  });

  const prompt = `
    # ROLE: Lead Document Analyst & Semantic Extraction Specialist
    # TASK: Extract data from construction/engineering documents by mapping content to placeholders: ${placeholders.join(", ")}.

    # REFERENCE PATTERNS (Ground Truth Examples):
    - **Project**: Should be a full descriptive title. 
      *Example: "Replacement of anaesthetic gas scavenging system in Wai Shun Block of Caritas Medical Centre"*
    - **Method Statement**: Only extract if a step-by-step technical methodology (procedure) is present.
      *Example (if missing): "N/A"*
    - **Description of Work**: Often a specific instruction or high-level scope from a Work Order or Site Instruction.
      *Example: "You are instructed to carry out the works as per the attached supplementary description of works and drawings."*

    # CONTEXTUAL INFERENCE ENGINE:
    - **Semantic Hierarchy**: 
      1. **Project** -> Look for the most prominent descriptive title or text following "Subject:", "Project Name:", or "Contract Title:". 
      2. **Description of Work** -> Look for the core instruction block, often starting with "You are instructed to..." or under a "Scope of Work" header.
      3. **Method Statement** -> Look for a *Procedure* section. If the document is just a Work Order/Instruction without a procedure list, this should likely be "N/A".
    - **Document Topology**: Understand the structure (Header -> Section -> Table -> Paragraph). 
    - **Inference Strategy**: Analyze labels in both English and Traditional Chinese (工程/名稱/工作說明/施工方法).

    # EXTRACTION RULES:
    1. **Strict Mapping**: Map values based on the *intent* of the field name. 
       - If the field is "Project", do not fill it with a generic category (e.g., "General Works"), use the specific project title.
       - If the field is "Description of Work", capture the specific mandate or instruction text.
    2. **Bilingual Logic**: Support HK/TW style documents where English and Chinese appear together.
    3. **Data Formatting**: Preserve technical IDs, dates, and currency symbols exactly as found.
    4. **N/A Fallback**: If a field asked for a "Method Statement" but the document only has a "Work Description", do not duplicate the text; return "N/A" for the missing field.

    # OUTPUT:
    Return a valid JSON object with keys matching requested placeholders. Preserve original formatting.
  `;

  const imageParts = sourceImages.map(img => ({
    inlineData: {
      data: img.split(',')[1],
      mimeType: "image/jpeg"
    }
  }));

  try {
    const response = await ai.models.generateContent({
      model: "gemini-3.5-flash",
      contents: {
        parts: [
          { text: prompt },
          ...imageParts
        ]
      },
      config: {
        responseMimeType: "application/json",
        responseSchema: {
          type: Type.OBJECT,
          properties: properties,
          required: placeholders
        }
      }
    });

    const text = response.text || "{}";
    console.log("Extracted data JSON:", text);
    return JSON.parse(text);
  } catch (e) {
    console.error("Failed to extract data:", e);
    return {};
  }
}
