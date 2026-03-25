const express = require("express");
const cors = require("cors");
const { generatePresentation } = require("./generator");

const app = express();
app.use(cors());
app.use(express.json());

app.get("/", (req, res) => {
  res.json({ status: "Orbii PPTX Service running" });
});

app.post("/generate", async (req, res) => {
  const { prompt, apiKey } = req.body;
  if (!prompt) return res.status(400).json({ error: "prompt is required" });

  const key = apiKey || process.env.ANTHROPIC_API_KEY;
  if (!key) return res.status(400).json({ error: "No API key provided" });

  try {
    const { pptxBuffer, slideData } = await generatePresentation(prompt, key);
    res.set({
      "Content-Type": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
      "Content-Disposition": 'attachment; filename="orbii-presentation.pptx"',
      "X-Slide-Data": encodeURIComponent(JSON.stringify(slideData)),
    });
    res.send(pptxBuffer);
  } catch (err) {
    console.error(err);
    res.status(500).json({ error: err.message });
  }
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`Orbii PPTX Service on port ${PORT}`));
