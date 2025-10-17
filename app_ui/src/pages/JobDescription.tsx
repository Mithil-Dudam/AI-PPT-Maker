import { useState } from "react";
import api from "../Api";

function JobDescription() {
  const [jd, setJd] = useState("");
  const [error, setError] = useState<string | null>(null);
  const [spinner, setSpinner] = useState(false);
  const [pptReady, setPptReady] = useState(false);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    setError(null);
    setSpinner(true);
    setPptReady(false);
    try {
      await api.post("/set-job-description", { user_input: jd });
      await api.post("/generate-presentation");
      setPptReady(true);
    } catch (err) {
      setError("Failed to generate presentation. Please try again.");
    } finally {
      setSpinner(false);
    }
  };

  const handleDownload = () => {
    // Use the full backend URL to avoid React Router 404
    window.open("http://localhost:8000/download-pptx", "_blank");
  };

  return (
    <div className="min-h-screen w-full bg-gradient-to-br from-black via-gray-900 to-red-950 flex flex-col items-center justify-center">
      <h1 className="text-4xl font-extrabold text-white drop-shadow-lg tracking-tight mb-8 mt-10 text-center">
        <span className="border-b-4 border-red-600 pb-2 px-4 rounded">Paste Job Description</span>
      </h1>
      <form onSubmit={handleSubmit} className="bg-black/80 border border-red-900 rounded-2xl shadow-2xl p-10 w-full max-w-xl flex flex-col gap-6 animate-fade-in">
        <label className="block text-white text-lg font-semibold mb-2" htmlFor="jd-textarea">Job Description</label>
        <textarea
          id="jd-textarea"
          className="w-full h-48 p-3 rounded-lg border border-red-900 bg-black/60 text-white focus:outline-none focus:border-red-600 focus:ring-2 focus:ring-red-900 resize-vertical"
          placeholder="Paste the job description here..."
          value={jd}
          onChange={e => setJd(e.target.value)}
          disabled={spinner}
          required
        />
        <button
          type="submit"
          className={`bg-gradient-to-r from-red-700 to-red-500 px-5 py-2 text-lg text-white rounded-lg shadow hover:from-red-600 hover:to-red-400 font-bold transition ${spinner ? 'cursor-not-allowed' : 'cursor-pointer'}`}
          disabled={spinner || !jd.trim()}
          style={spinner ? { opacity: 0.6, cursor: 'not-allowed' } : {}}
        >
          {spinner ? "Generating..." : "Generate Slides"}
        </button>
        {spinner && <p className="text-white text-center mt-2">Generating your presentation. This may take up to a minute...</p>}
        {pptReady && (
          <>
            <button
              type="button"
              onClick={handleDownload}
              className="bg-green-600 hover:bg-green-700 text-white font-semibold px-4 py-2 rounded mt-4 shadow"
            >
              Download PowerPoint
            </button>
            <button
              type="button"
              onClick={() => window.location.href = "/"}
              className="bg-blue-600 hover:bg-blue-700 text-white font-semibold px-4 py-2 rounded mt-4 shadow ml-4"
            >
              Back to Home
            </button>
          </>
        )}
        {error && <p className="text-red-400 text-center mt-4 font-semibold">{error}</p>}
      </form>
    </div>
  );
}

export default JobDescription;
