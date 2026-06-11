import { useState, useRef } from "react";

// Model explicitly requested for this app (vision-capable).
const MODEL = "claude-sonnet-4-20250514";
const ACCEPTED_TYPES = ["image/jpeg", "image/png", "image/gif", "image/webp"];

const QUIZ_PROMPT = `You are a chemistry teacher creating a vocabulary quiz for a student.

First, carefully analyze the attached image. It is chemistry-related — it may show a diagram, a molecule, a section of the periodic table, lab equipment, a reaction scheme, structural formulas, or similar content. Identify what is shown as precisely as possible.

Then generate exactly 5 multiple choice questions based on the content of this image. The questions must focus on chemistry vocabulary: element names, compound names, reaction types, apparatus names, structural formulas, states of matter, functional groups, and similar terminology that is visible in or directly relevant to the image.

Rules:
- Each question has exactly 4 answer options: 1 correct answer and 3 plausible distractors (real chemistry terms that could be confused with the correct one).
- Write the questions, options, and explanations in the SAME LANGUAGE as the labels/text in the image (German if German labels, English if English). If the image has no text, use English.
- Each explanation should be 1-2 sentences explaining why the answer is correct.
- Vary the position of the correct answer across questions.

Return ONLY a JSON array, no markdown, no explanation:
[
  {
    "question": "...",
    "options": ["A", "B", "C", "D"],
    "correct": 0,
    "explanation": "..."
  }
]
where "correct" is the index (0–3) of the correct answer.`;

function extractQuestions(text) {
  // Model may wrap the JSON in markdown fences despite instructions — strip them.
  let cleaned = text.trim().replace(/^```(?:json)?\s*/i, "").replace(/```\s*$/, "");
  const start = cleaned.indexOf("[");
  const end = cleaned.lastIndexOf("]");
  if (start === -1 || end === -1) throw new Error("No JSON array found in response");
  const parsed = JSON.parse(cleaned.slice(start, end + 1));
  if (!Array.isArray(parsed) || parsed.length === 0) throw new Error("Empty question list");
  return parsed.slice(0, 5).map((q) => {
    if (
      typeof q.question !== "string" ||
      !Array.isArray(q.options) ||
      q.options.length !== 4 ||
      typeof q.correct !== "number" ||
      q.correct < 0 ||
      q.correct > 3
    ) {
      throw new Error("Malformed question object");
    }
    return {
      question: q.question,
      options: q.options.map(String),
      correct: q.correct,
      explanation: typeof q.explanation === "string" ? q.explanation : "",
    };
  });
}

export default function ChemistryVocabQuiz() {
  const [apiKey, setApiKey] = useState("");
  const [image, setImage] = useState(null); // { dataUrl, base64, mediaType, name }
  const [questions, setQuestions] = useState([]);
  const [current, setCurrent] = useState(0);
  const [selected, setSelected] = useState(null);
  const [answers, setAnswers] = useState([]); // per-question: true if answered correctly
  const [phase, setPhase] = useState("upload"); // upload | loading | quiz | results
  const [error, setError] = useState(null);
  const [dragging, setDragging] = useState(false);
  const fileInputRef = useRef(null);

  const score = answers.filter(Boolean).length;

  const handleFile = (file) => {
    setError(null);
    if (!file) return;
    if (!ACCEPTED_TYPES.includes(file.type)) {
      setError("Please upload a JPEG, PNG, GIF or WebP image.");
      return;
    }
    const reader = new FileReader();
    reader.onload = () => {
      const dataUrl = reader.result;
      setImage({
        dataUrl,
        base64: dataUrl.split(",")[1],
        mediaType: file.type,
        name: file.name,
      });
    };
    reader.onerror = () => setError("Could not read the file. Please try again.");
    reader.readAsDataURL(file);
  };

  const startQuiz = async () => {
    if (!image || !apiKey.trim()) return;
    setPhase("loading");
    setError(null);
    try {
      const res = await fetch("https://api.anthropic.com/v1/messages", {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "x-api-key": apiKey.trim(),
          "anthropic-version": "2023-06-01",
          "anthropic-dangerous-direct-browser-access": "true",
        },
        body: JSON.stringify({
          model: MODEL,
          max_tokens: 4096,
          messages: [
            {
              role: "user",
              content: [
                {
                  type: "image",
                  source: {
                    type: "base64",
                    media_type: image.mediaType,
                    data: image.base64,
                  },
                },
                { type: "text", text: QUIZ_PROMPT },
              ],
            },
          ],
        }),
      });

      if (!res.ok) {
        const body = await res.json().catch(() => null);
        const msg = body?.error?.message || `Request failed (HTTP ${res.status})`;
        throw new Error(msg);
      }

      const data = await res.json();
      if (data.stop_reason === "refusal") {
        throw new Error("The model declined to process this image. Please try a different one.");
      }
      const text = (data.content || [])
        .filter((b) => b.type === "text")
        .map((b) => b.text)
        .join("");
      const qs = extractQuestions(text);
      setQuestions(qs);
      setCurrent(0);
      setSelected(null);
      setAnswers([]);
      setPhase("quiz");
    } catch (e) {
      setError(e.message || "Something went wrong while generating the quiz.");
      setPhase("upload");
    }
  };

  const selectOption = (idx) => {
    if (selected !== null) return; // already answered
    setSelected(idx);
    setAnswers((prev) => [...prev, idx === questions[current].correct]);
  };

  const nextQuestion = () => {
    if (current + 1 >= questions.length) {
      setPhase("results");
    } else {
      setCurrent((c) => c + 1);
      setSelected(null);
    }
  };

  const reset = () => {
    setImage(null);
    setQuestions([]);
    setCurrent(0);
    setSelected(null);
    setAnswers([]);
    setError(null);
    setPhase("upload");
    if (fileInputRef.current) fileInputRef.current.value = "";
  };

  const q = questions[current];

  return (
    <div className="min-h-screen bg-gradient-to-br from-slate-50 to-indigo-50 py-10 px-4">
      <div className="max-w-2xl mx-auto">
        {/* Header */}
        <header className="text-center mb-8">
          <div className="text-5xl mb-2">⚗️</div>
          <h1 className="text-3xl font-bold text-slate-800">Chemistry Vocab Quiz</h1>
          <p className="text-slate-500 mt-1">
            Upload a chemistry image and test your vocabulary with AI-generated questions
          </p>
        </header>

        {/* Upload phase */}
        {phase === "upload" && (
          <div className="bg-white rounded-2xl shadow-lg p-6 space-y-5">
            <div>
              <label className="block text-sm font-medium text-slate-700 mb-1">
                Anthropic API key
              </label>
              <input
                type="password"
                value={apiKey}
                onChange={(e) => setApiKey(e.target.value)}
                placeholder="sk-ant-..."
                className="w-full rounded-lg border border-slate-300 px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-indigo-400"
              />
              <p className="text-xs text-slate-400 mt-1">
                Used only in your browser to call the Anthropic API — never stored or sent elsewhere.
              </p>
            </div>

            <div
              onDragOver={(e) => {
                e.preventDefault();
                setDragging(true);
              }}
              onDragLeave={() => setDragging(false)}
              onDrop={(e) => {
                e.preventDefault();
                setDragging(false);
                handleFile(e.dataTransfer.files[0]);
              }}
              onClick={() => fileInputRef.current?.click()}
              className={`cursor-pointer rounded-xl border-2 border-dashed p-8 text-center transition-colors ${
                dragging
                  ? "border-indigo-400 bg-indigo-50"
                  : "border-slate-300 hover:border-indigo-300 hover:bg-slate-50"
              }`}
            >
              <input
                ref={fileInputRef}
                type="file"
                accept={ACCEPTED_TYPES.join(",")}
                className="hidden"
                onChange={(e) => handleFile(e.target.files[0])}
              />
              {image ? (
                <div className="space-y-3">
                  <img
                    src={image.dataUrl}
                    alt="Uploaded chemistry"
                    className="max-h-64 mx-auto rounded-lg shadow"
                  />
                  <p className="text-sm text-slate-500">{image.name} — click to change</p>
                </div>
              ) : (
                <div className="space-y-2">
                  <div className="text-4xl">🧪</div>
                  <p className="font-medium text-slate-700">
                    Drop a chemistry image here, or click to browse
                  </p>
                  <p className="text-sm text-slate-400">
                    Diagrams, molecules, periodic table sections, lab equipment…
                  </p>
                </div>
              )}
            </div>

            {error && (
              <div className="rounded-lg bg-red-50 border border-red-200 text-red-700 text-sm px-4 py-3">
                {error}
              </div>
            )}

            <button
              onClick={startQuiz}
              disabled={!image || !apiKey.trim()}
              className="w-full rounded-xl bg-indigo-600 text-white font-semibold py-3 transition-colors hover:bg-indigo-700 disabled:bg-slate-300 disabled:cursor-not-allowed"
            >
              Generate Quiz
            </button>
          </div>
        )}

        {/* Loading phase */}
        {phase === "loading" && (
          <div className="bg-white rounded-2xl shadow-lg p-10 text-center space-y-4">
            <div className="w-12 h-12 mx-auto border-4 border-indigo-200 border-t-indigo-600 rounded-full animate-spin" />
            <p className="font-medium text-slate-700">Analyzing your image…</p>
            <p className="text-sm text-slate-400">
              Claude is identifying the chemistry content and writing 5 questions
            </p>
          </div>
        )}

        {/* Quiz phase */}
        {phase === "quiz" && q && (
          <div className="bg-white rounded-2xl shadow-lg overflow-hidden">
            <img
              src={image.dataUrl}
              alt="Quiz subject"
              className="w-full max-h-72 object-contain bg-slate-100"
            />
            <div className="p-6 space-y-4">
              <div className="flex items-center justify-between text-sm text-slate-500">
                <span>
                  Question {current + 1} / {questions.length}
                </span>
                <span>
                  Score: {score} / {answers.length}
                </span>
              </div>
              <div className="h-1.5 bg-slate-100 rounded-full overflow-hidden">
                <div
                  className="h-full bg-indigo-500 rounded-full transition-all"
                  style={{ width: `${((current + (selected !== null ? 1 : 0)) / questions.length) * 100}%` }}
                />
              </div>

              <h2 className="text-lg font-semibold text-slate-800">{q.question}</h2>

              <div className="space-y-2">
                {q.options.map((opt, idx) => {
                  let style =
                    "border-slate-200 hover:border-indigo-300 hover:bg-indigo-50";
                  if (selected !== null) {
                    if (idx === q.correct) {
                      style = "border-green-500 bg-green-50 text-green-800";
                    } else if (idx === selected) {
                      style = "border-red-500 bg-red-50 text-red-800";
                    } else {
                      style = "border-slate-200 opacity-50";
                    }
                  }
                  return (
                    <button
                      key={idx}
                      onClick={() => selectOption(idx)}
                      disabled={selected !== null}
                      className={`w-full text-left rounded-xl border-2 px-4 py-3 transition-colors flex items-center gap-3 ${style} ${
                        selected !== null ? "cursor-default" : "cursor-pointer"
                      }`}
                    >
                      <span className="w-7 h-7 shrink-0 rounded-full bg-slate-100 flex items-center justify-center text-sm font-semibold text-slate-600">
                        {String.fromCharCode(65 + idx)}
                      </span>
                      <span>{opt}</span>
                      {selected !== null && idx === q.correct && <span className="ml-auto">✓</span>}
                      {selected !== null && idx === selected && idx !== q.correct && (
                        <span className="ml-auto">✗</span>
                      )}
                    </button>
                  );
                })}
              </div>

              {selected !== null && (
                <>
                  <div
                    className={`rounded-xl px-4 py-3 text-sm ${
                      selected === q.correct
                        ? "bg-green-50 border border-green-200 text-green-800"
                        : "bg-amber-50 border border-amber-200 text-amber-800"
                    }`}
                  >
                    <span className="font-semibold">
                      {selected === q.correct ? "Correct! " : "Not quite. "}
                    </span>
                    {q.explanation}
                  </div>
                  <button
                    onClick={nextQuestion}
                    className="w-full rounded-xl bg-indigo-600 text-white font-semibold py-3 hover:bg-indigo-700 transition-colors"
                  >
                    {current + 1 >= questions.length ? "See Results" : "Next Question"}
                  </button>
                </>
              )}
            </div>
          </div>
        )}

        {/* Results phase */}
        {phase === "results" && (
          <div className="bg-white rounded-2xl shadow-lg p-8 text-center space-y-6">
            <div className="text-5xl">
              {score === questions.length ? "🏆" : score >= 3 ? "🎉" : "📚"}
            </div>
            <div>
              <h2 className="text-2xl font-bold text-slate-800">
                {score} out of {questions.length} correct
              </h2>
              <p className="text-slate-500 mt-1">
                {score === questions.length
                  ? "Perfect score — excellent chemistry vocabulary!"
                  : score >= 3
                    ? "Well done! Keep practicing to master the rest."
                    : "Keep studying — try another image to practice more."}
              </p>
            </div>

            <div className="flex justify-center gap-2">
              {answers.map((correct, i) => (
                <span
                  key={i}
                  className={`w-9 h-9 rounded-full flex items-center justify-center text-sm font-semibold text-white ${
                    correct ? "bg-green-500" : "bg-red-400"
                  }`}
                >
                  {i + 1}
                </span>
              ))}
            </div>

            <button
              onClick={reset}
              className="w-full rounded-xl bg-indigo-600 text-white font-semibold py-3 hover:bg-indigo-700 transition-colors"
            >
              New Image
            </button>
          </div>
        )}
      </div>
    </div>
  );
}
