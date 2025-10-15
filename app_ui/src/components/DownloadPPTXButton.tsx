import React from "react";

const DownloadPPTXButton: React.FC = () => {
  const handleDownload = () => {
    window.open("/download-pptx", "_blank");
  };

  return (
    <button
      onClick={handleDownload}
      className="bg-green-600 hover:bg-green-700 text-white font-semibold px-4 py-2 rounded mt-4 shadow"
    >
      Download PowerPoint
    </button>
  );
};

export default DownloadPPTXButton;
