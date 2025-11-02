import ExcelToJson from "./components/ExcelToJson.jsx";

function App() {
  const replay = () => window.location.reload();
  return (
    <>
      <header className="app-header panel fade-in">
        <div className="brand">
          <span>FISATEX</span>
        </div>
        <div>
          <button onClick={replay}>Replay</button>
        </div>
      </header>
      <ExcelToJson />
    </>
  );
}

export default App;
