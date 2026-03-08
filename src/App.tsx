import { BrowserRouter, Routes, Route } from 'react-router-dom';
import Login from './pages/Login';
import Redirect from "./pages/Redirect";
import Dashboard from './pages/Dashboard';
import "./App.css"

function App() {
  return (
      <BrowserRouter>
        <Routes>
          <Route path="/" element={<Redirect />} />
          <Route path="/login" element={<Login />} />
          <Route path="/dashboard" element={<Dashboard />} />
        </Routes>
      </BrowserRouter>
  );
}

export default App;