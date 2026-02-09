import fs from "fs";
import { pdf } from "pdf-to-img";
import Tesseract from "tesseract.js";
import axios from "axios";
import { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, BorderStyle } from "docx";

// -------------------------------------------------------------
// CONFIG
// -------------------------------------------------------------
const MODEL_LLM = "gpt-oss:120b-cloud";
const OLLAMA_URL = "http://localhost:11434/api/chat";

// -------------------------------------------------------------
// LLM CLEANING FUNCTION
// -------------------------------------------------------------
async function corregirAmbLLM(textBrut) {
    console.log("   - 🧠 Refinant amb Ollama...");
    const prompt = `
Actua com un corrector expert. El següent text prové d'un OCR i té errors.
Corregeix faltes, puntuació i redacció en català/castellà.
Elimina marques d'escaneig com "CamScanner" o elements innecessaris.
Torna només el text net, sense cap comentari ni anotació.

TEXT ORIGINAL:
${textBrut}
    `;
    
    try {
        const response = await axios.post(
            OLLAMA_URL,
            {
                model: MODEL_LLM,
                messages: [{ role: "user", content: prompt }],
                stream: false,
            },
            { timeout: 300000 }
        );
        return response.data?.message?.content?.trim() || textBrut;
    } catch (error) {
        console.error("⚠️ Error en la comunicació amb Ollama:", error.message);
        return textBrut;
    }
}

// -------------------------------------------------------------
// GENERATE DOCX
// -------------------------------------------------------------
async function generarDOCX(titol, pagines, outputPath) {
    const children = [];
    
    // Header section (like the PDF)
    children.push(
        new Paragraph({
            children: [
                new TextRun({ text: "Lengua Castellana", size: 24 }),
                new TextRun({ text: "\t\t\t\t", size: 24 }),
                new TextRun({ text: "Comprensión lectora", size: 24 })
            ],
            spacing: { after: 200 },
            border: {
                bottom: {
                    color: "000000",
                    space: 1,
                    style: BorderStyle.SINGLE,
                    size: 6
                }
            }
        }),
        new Paragraph({
            children: [
                new TextRun({ text: "Nombre y apellidos: ", size: 22 }),
                new TextRun({ text: "…………………………………………………………", size: 22 })
            ],
            spacing: { after: 100 }
        }),
        new Paragraph({
            children: [
                new TextRun({ text: "Fecha: ", size: 22 }),
                new TextRun({ text: "……………………………………………………………..", size: 22 })
            ],
            spacing: { after: 400 }
        })
    );
    
    // Title (Arial Rounded 20pt equivalent)
    children.push(
        new Paragraph({
            children: [
                new TextRun({
                    text: titol,
                    size: 40, // 20pt
                    bold: true,
                    color: "2c5f9e"
                })
            ],
            heading: HeadingLevel.HEADING_1,
            alignment: AlignmentType.CENTER,
            spacing: { before: 200, after: 400 }
        })
    );
    
    // Content (all pages combined, no page numbers)
    for (const texto of pagines) {
        const lineas = texto.split('\n');
        for (const linea of lineas) {
            if (linea.trim()) {
                children.push(
                    new Paragraph({
                        children: [
                            new TextRun({
                                text: linea,
                                size: 28, // 14pt
                                font: "Arial"
                            })
                        ],
                        spacing: { after: 200, line: 360 }, // 1.8 line spacing
                        alignment: AlignmentType.JUSTIFIED
                    })
                );
            }
        }
    }
    
    const doc = new Document({
        sections: [{
            properties: {
                page: {
                    margin: {
                        top: 1440,    // 1 inch
                        right: 1440,
                        bottom: 1440,
                        left: 1440
                    }
                }
            },
            children: children
        }]
    });
    
    const buffer = await Packer.toBuffer(doc);
    fs.writeFileSync(outputPath, buffer);
}

// -------------------------------------------------------------
// PROCESS A SINGLE PDF
// -------------------------------------------------------------
async function processarPDF(fitxer) {
    console.log(`\n🚀 Processant: ${fitxer}`);
    let textFinal = "";
    const paginesArray = [];
    const nomBase = fitxer.replace(/\.pdf$/i, "");
    const outputTXT = `${nomBase}.txt`;
    const outputDOCX = `${nomBase}.docx`;
    
    try {
        const document = await pdf(fitxer, { scale: 3 });
        
        let pagina = 1;
        for await (const imatge of document) {
            console.log(`   - 📄 Pàgina ${pagina}: executant OCR (cat+spa)...`);
            
            let textOCR = "";
            try {
                const imageBuffer = Buffer.from(imatge);
                const tempImagePath = `temp_page_${pagina}.png`;
                fs.writeFileSync(tempImagePath, imageBuffer);
                console.log(`      Imatge guardada: ${tempImagePath} (${Math.round(imageBuffer.length / 1024)} KB)`);
                
                const result = await Tesseract.recognize(
                    tempImagePath, 
                    "cat+spa",
                    {
                        logger: m => {
                            if (m.status === 'recognizing text') {
                                process.stdout.write(`\r      Progrés OCR: ${Math.round(m.progress * 100)}%`);
                            }
                        }
                    }
                );
                console.log("");
                textOCR = result.data.text;
                fs.unlinkSync(tempImagePath);
                
            } catch (ocrErr) {
                console.error(`❌ Error OCR pàgina ${pagina}:`, ocrErr.message);
                pagina++;
                continue;
            }
            
            if (!textOCR.trim()) {
                console.log(`      ⚠️ Pàgina ${pagina} no té text reconegut`);
                pagina++;
                continue;
            }
            
            console.log(`      ✓ Text extret: ${textOCR.length} caràcters`);
            
            const textNet = await corregirAmbLLM(textOCR);
            textFinal += `\n--- PÀGINA ${pagina} ---\n${textNet}\n`;
            paginesArray.push(textNet);
            pagina++;
        }
        
        if (textFinal.trim()) {
            // Save TXT
            fs.writeFileSync(outputTXT, textFinal, "utf8");
            console.log(`✅ TXT guardat a: ${outputTXT}`);
            
            // Save DOCX
            await generarDOCX(nomBase, paginesArray, outputDOCX);
            console.log(`✅ DOCX guardat a: ${outputDOCX}`);
            console.log(`   → Ara pots arrossegar ${outputDOCX} directament a Google Docs!`);
        } else {
            console.log("⚠️ No s'ha extret cap text del PDF");
        }
    } catch (err) {
        console.error("❌ Error general processant el PDF:", err?.message || err);
    }
}

// -------------------------------------------------------------
// MAIN
// -------------------------------------------------------------
async function main() {
    const fitxers = fs.readdirSync(".")
        .filter((f) => f.toLowerCase().endsWith(".pdf"));
    
    if (fitxers.length === 0) {
        console.log("❌ No s'han trobat fitxers PDF.");
        return;
    }
    
    console.log(`📚 S'han trobat ${fitxers.length} PDF(s).`);
    
    for (const fitxer of fitxers) {
        await processarPDF(fitxer);
    }
    
    console.log("\n🏁 Procés completat!");
}

main();