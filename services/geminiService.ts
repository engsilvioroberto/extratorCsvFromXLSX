
import { GoogleGenAI, Type } from "@google/genai";
import { TransformationResponse } from "../types";

export const transformDataWithAI = async (
  prompt: string,
  grid: any[][]
): Promise<TransformationResponse> => {
  const ai = new GoogleGenAI({ apiKey: process.env.API_KEY || '' });
  
  // Amostra para contexto (primeiras 100 linhas incluindo o cabeçalho atual)
  const dataSample = grid.slice(0, 100);

  const response = await ai.models.generateContent({
    model: "gemini-3-flash-preview",
    contents: `
      Você é um assistente especializado em limpeza e estruturação de dados.
      
      DADOS ATUAIS (Grade):
      ${JSON.stringify(dataSample)}
      
      INSTRUÇÃO DO USUÁRIO:
      "${prompt}"
      
      REGRAS ESTRITAS:
      1. A primeira linha da grade fornecida é o CABEÇALHO ATUAL.
      2. Retorne uma nova grade completa (JSON).
      3. A primeira linha do array "grid" no seu JSON deve conter os cabeçalhos (novos ou mantidos).
      4. As linhas seguintes devem conter os dados correspondentes.
      5. Mantenha a consistência: se você alterar o número de colunas no cabeçalho, todas as linhas de dados devem refletir essa alteração.
    `,
    config: {
      responseMimeType: "application/json",
      responseSchema: {
        type: Type.OBJECT,
        properties: {
          grid: {
            type: Type.ARRAY,
            items: {
              type: Type.ARRAY,
              items: { type: Type.STRING },
            },
            description: "A grade completa de dados, onde a primeira linha [0] são os cabeçalhos."
          },
          explanation: {
            type: Type.STRING,
            description: "Um resumo breve das transformações aplicadas."
          }
        },
        required: ["grid", "explanation"]
      }
    }
  });

  const result = JSON.parse(response.text || '{}');
  return result as TransformationResponse;
};
