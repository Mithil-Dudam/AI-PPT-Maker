import { useState, useRef } from "react";
import { useNavigate } from "react-router-dom";
import { Upload } from "lucide-react";
import api from "../Api";

function Home() {
  const [file, setFile] = useState<File | null>(null);
  const [spinner, setSpinner] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);
  const navigate = useNavigate();

  const uploadAndCreateVectorDB = async () => {
    if (!file) return;
    setSpinner(true);
    setError(null);
    try {
      const formData = new FormData();
      formData.append("file", file);
      await api.post("/upload-file", formData, {
        headers: { "Content-Type": "multipart/form-data" },
      });
      await api.post("/create-vector-database");
      setFile(null);
      navigate("/job-description");
    } catch (err) {
      setError("Upload or vector DB creation failed.");
    } finally {
      setSpinner(false);
    }
  };

  return (
    <div className="min-h-screen w-full bg-gradient-to-br from-black via-gray-900 to-red-950 flex flex-col items-center justify-center">
      <h1 className="text-6xl font-extrabold text-white drop-shadow-lg tracking-tight mb-10 mt-10 text-center">
        <span className="border-b-4 border-red-600 pb-2 px-4 rounded">Local RAG Assistant</span>
      </h1>
      <div className="bg-black/80 border border-red-900 rounded-2xl shadow-2xl p-10 w-full max-w-xl flex flex-col gap-6 animate-fade-in">
        <label className="block text-white text-lg font-semibold mb-2">Upload PDF</label>
        <input
          type="file"
          accept=".pdf"
          ref={fileInputRef}
          style={{ display: "none" }}
          onChange={e => setFile(e.target.files?.[0] || null)}
          disabled={spinner}
        />
        <button
          type="button"
          className={`w-full flex items-center gap-3 justify-center bg-black/60 border border-red-900 rounded-lg px-3 py-4 text-white text-left focus:outline-none focus:border-red-600 focus:ring-2 focus:ring-red-900 transition font-semibold text-lg ${spinner ? 'opacity-60 cursor-not-allowed' : 'cursor-pointer hover:bg-red-950'} mb-2`}
          onClick={() => {
            if (!spinner && fileInputRef.current) fileInputRef.current.click();
          }}
          disabled={spinner}
        >
          <Upload className="text-2xl text-red-400" />
          {file ? file.name : "Click or drag a PDF file here to upload"}
        </button>
        <p className="text-gray-400 text-sm mb-4 text-center">Only PDF files are supported. Max size: 10MB.</p>
        <button
          className={`bg-gradient-to-r from-red-700 to-red-500 px-5 py-2 text-lg text-white rounded-lg shadow hover:from-red-600 hover:to-red-400 font-bold transition ${spinner ? 'cursor-not-allowed' : 'cursor-pointer'}`}
          onClick={uploadAndCreateVectorDB}
          disabled={spinner || !file}
          style={spinner ? { opacity: 0.6, cursor: 'not-allowed' } : {}}
        >
          {spinner ? "Processing..." : "Upload & Create Vector DB"}
        </button>
        {error && <p className="text-red-400 text-center mt-4 font-semibold">{error}</p>}
        {spinner && (
          <div className="flex justify-center items-center my-4">
            <svg
              className="animate-spin h-6 w-6 text-white"
              xmlns="http://www.w3.org/2000/svg"
              fill="none"
              viewBox="0 0 24 24"
            >
              <circle
                className="opacity-25"
                cx="12"
                cy="12"
                r="10"
                stroke="currentColor"
                strokeWidth="4"
              ></circle>
              <path
                className="opacity-75"
                fill="currentColor"
                d="M4 12a8 8 0 018-8v8H4z"
              ></path>
            </svg>
            <p className="ml-2 text-white">Processing...</p>
          </div>
        )}
      </div>
    </div>
  );
}

export default Home;
