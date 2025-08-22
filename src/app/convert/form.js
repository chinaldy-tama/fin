"use client";
import { useState } from "react";

export default function ConvertForm() {
  const [loading, setLoading] = useState(false);

  const handleSubmit = async (e) => {
    e.preventDefault();
    setLoading(true);

    const formData = new FormData(e.target);

    try {
      const res = await fetch("/api/convert", {
        method: "POST",
        body: formData,
      });

      if (!res.ok) {
        alert("Gagal convert file");
        setLoading(false);
        return;
      }

      // ambil hasil binary
      const blob = await res.blob();
      const url = window.URL.createObjectURL(blob);

      // bikin element download
      const a = document.createElement("a");
      a.href = url;
      a.download = "hasil.xlsx";
      document.body.appendChild(a);
      a.click();
      a.remove();
      window.URL.revokeObjectURL(url);
    } catch (err) {
      console.error(err);
      alert("Error convert file");
    }

    setLoading(false);
  };

  return (
    <form onSubmit={handleSubmit} className="p-4 border rounded">
      <input type="file" name="file" accept=".csv" required />
      <button
        type="submit"
        disabled={loading}
        className="ml-2 px-4 py-2 bg-blue-500 text-white rounded"
      >
        {loading ? "Mengubah..." : "Convert"}
      </button>
    </form>
  );
}
