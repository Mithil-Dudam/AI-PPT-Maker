import React, { useState } from "react";
import api from "../Api";
import { useNavigate } from "react-router-dom";
import DownloadPPTXButton from "../components/DownloadPPTXButton";

const ChatPage: React.FC = () => {
  const [input, setInput] = useState("");
  const [messages, setMessages] = useState<Array<{ role: string; content: string }>>([]);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");
  const navigate = useNavigate();

  const sendMessage = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!input.trim()) return;
    setLoading(true);
    setError("");
    setMessages((prev) => [...prev, { role: "user", content: input }]);
    try {
      const res = await api.post("/chat", { user_input: input });
      const aiMsg = res.data.summary || "(No response)";
      setMessages((prev) => [...prev, { role: "ai", content: aiMsg }]);
      setInput("");
    } catch (err) {
      setError("Failed to get response from AI agent.");
    } finally {
      setLoading(false);
    }
  };

  return (
    <div className="min-h-screen bg-gray-900 flex flex-col items-center justify-center p-4">
      <div className="w-full max-w-2xl bg-gray-800 rounded-lg shadow-lg p-6">
        <h2 className="text-2xl font-bold text-white mb-4">Chat with AI Agent</h2>
        <div className="h-80 overflow-y-auto bg-gray-700 rounded p-4 mb-4">
          {messages.length === 0 && (
            <div className="text-gray-400">Start the conversation by typing below.</div>
          )}
          {messages.map((msg, idx) => (
            <div key={idx} className={`mb-2 ${msg.role === "user" ? "text-blue-300 text-right" : "text-green-300 text-left"}`}>
              <span className="block whitespace-pre-line">{msg.content}</span>
            </div>
          ))}
        </div>
        <form onSubmit={sendMessage} className="flex gap-2">
          <input
            className="flex-1 rounded px-3 py-2 bg-gray-600 text-white focus:outline-none"
            type="text"
            value={input}
            onChange={e => setInput(e.target.value)}
            placeholder="Type your message..."
            disabled={loading}
            autoFocus
          />
          <button
            type="submit"
            className="bg-red-600 hover:bg-red-700 text-white font-semibold px-4 py-2 rounded"
            disabled={loading || !input.trim()}
          >
            {loading ? "Sending..." : "Send"}
          </button>
        </form>
        {error && <div className="text-red-400 mt-2">{error}</div>}
        <DownloadPPTXButton />
      </div>
    </div>
  );
};

export default ChatPage;
