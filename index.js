const axios = require('axios');
const express = require("express");
const fs = require("fs");
const { exec } = require("child_process");
const Groq = require("groq-sdk");
const path = require("path");
const app = express();

app.use(express.json());
app.use(express.static(__dirname));

// --- API KEYS ---
require('dotenv').config();

const UNSPLASH_KEY = process.env.UNSPLASH_KEY;
const groq = new Groq({ apiKey: process.env.GROQ_API_KEY });

app.post("/generate", async (req, res) => {
    try {
        const { topic, grade, position, theme, style, region, language } = req.body;
        console.log(`\n🚀 STARTING GENERATION: ${topic} | Grade Level: ${grade}`);

        // STEP 1: AI (Now explicitly generates an 8-slide presentation with a Quiz)
        console.log(`⏳ 1. Adapting language complexity and generating Quiz...`);
        const chat = await groq.chat.completions.create({
            messages: [
                { 
                    role: "system", 
                    content: `You are an expert presentation creator and educational designer. 
                    Structure: Exactly 8 Slides organized logically:
                    1. TITLE SLIDE (is_special_slide: true, NO image_keyword)
                    2. Introduction
                    3. Main Content
                    4. Deep Dive
                    5. Local Example specific to ${region}
                    6. Summary
                    7. POP QUIZ (Title: 'Knowledge Check'. Test the audience on the material you just generated.)
                    8. THANK YOU SLIDE (is_special_slide: true, NO image_keyword)
                    
                    CRITICAL PROFICIENCY RULES:
                    - Target Audience: ${grade} level. 
                    - You MUST strictly adapt your vocabulary, sentence length, and concept complexity to perfectly match the reading and comprehension level of a ${grade} audience.
                    
                    FORMATTING RULES:
                    - 'content_points' MUST be an exact JSON array of EXACTLY 4 string sentences. NEVER send a single paragraph.
                    - For the POP QUIZ slide, the 'content_points' array MUST contain exactly 3 short questions (Bullets 1-3) and an Answer Key (Bullet 4).
                    - 'image_keyword' MUST be 1 very simple, common word (e.g., "office", "computer", "nature").
                    - Tone and Style: ${style}. Language: ${language}.` 
                },
                { 
                    role: "user", 
                    content: `Create a presentation on ${topic} tailored specifically for ${position} at a ${grade} proficiency level. 
                    Return ONLY valid JSON following this exact structure: 
                    {"slides": [{"title": "...", "content_points": ["Point 1", "Point 2", "Point 3", "Point 4"], "is_special_slide": false, "image_keyword": "..."}]}`
                }
            ],
            model: "llama-3.3-70b-versatile",
            response_format: { type: "json_object" }
        });

        console.log("✅ 1. AI finished writing adapted content!");
        let slides = JSON.parse(chat.choices[0].message.content).slides;

        // STEP 2: Pure Unsplash Images
        console.log("⏳ 2. Fetching photos from Unsplash...");
        for (let s of slides) {
            if (!s.is_special_slide) {
                let keyword = s.image_keyword || topic; 
                try {
                    // For the Quiz slide, grab a thinking/question-related image
                    if (s.title && s.title.includes("Knowledge Check")) {
                        keyword = "question";
                    }

                    let imgRes = await axios.get(`https://api.unsplash.com/search/photos?query=${keyword}&per_page=1&client_id=${UNSPLASH_KEY}`);
                    if (imgRes.data.results.length > 0) {
                        s.image_url = imgRes.data.results[0].urls.regular;
                    } else {
                        let fallbackRes = await axios.get(`https://api.unsplash.com/search/photos?query=${topic}&per_page=1&client_id=${UNSPLASH_KEY}`);
                        if (fallbackRes.data.results.length > 0) {
                            s.image_url = fallbackRes.data.results[0].urls.regular;
                        } else {
                            let safeRes = await axios.get(`https://api.unsplash.com/search/photos?query=abstract&per_page=1&client_id=${UNSPLASH_KEY}`);
                            s.image_url = safeRes.data.results[0]?.urls?.regular || "";
                        }
                    }
                } catch (e) { 
                    s.image_url = ""; 
                }
            }
        }
        console.log("✅ 2. Photos fetched!");

        // STEP 3: Save Data
        fs.writeFileSync("slides_data.json", JSON.stringify(slides));
        console.log("✅ 3. Data saved!");

        // STEP 4: Python
        console.log("⏳ 4. Running Python script to build the PowerPoint...");
        exec(`python ppt.py "${theme}" "${style}"`, (err, stdout, stderr) => {
            if (err) return res.status(500).send({ message: "Python script failed", error: stderr });
            console.log("✅ 4. Python success! PowerPoint created.");
            res.send({ status: "ok" });
        });
    } catch (err) {
        console.error("❌ FATAL SERVER ERROR:", err.message);
        res.status(500).send({ message: err.message });
    }
});

app.get("/download", (req, res) => res.download(path.join(__dirname, "output.pptx")));

app.listen(3000, () => console.log("🚀 SERVER LIVE: http://localhost:3000"));