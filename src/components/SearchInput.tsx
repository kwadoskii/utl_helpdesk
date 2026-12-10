import { useEffect, useRef } from "react";
import { Search } from "lucide-react";

export default function SearchInput({
  query,
  setQuery,
  placeholder = "Search tickets...",
}: {
  query: string;
  setQuery: (query: string) => void;
  placeholder?: string;
}) {
  const searchRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    const handleKeyDown = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "k") {
        e.preventDefault();
        searchRef.current?.focus();
      }

      // Optional: Escape clears focus
      if (e.key === "Escape") {
        searchRef.current?.blur();
      }
    };

    window.addEventListener("keydown", handleKeyDown);

    return () => {
      window.removeEventListener("keydown", handleKeyDown);
    };
  }, []);

  return (
    <div className="search-global !w-full md:!w-2/5 my-3 mt-0">
      <Search size={16} />

      <input
        ref={searchRef}
        placeholder={placeholder}
        value={query}
        onChange={(e) => setQuery(e.target.value)}
      />

      <kbd>{navigator.platform?.toLowerCase().includes("mac") ? "⌘" : "Ctrl"} + K</kbd>
    </div>
  );
}
