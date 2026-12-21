import { NavLink, Route, Routes } from 'react-router-dom';
import ResourcesPage from './pages/ResourcesPage';
import AssignedPage from './pages/AssignedPage';
import TransactionsPage from './pages/TransactionsPage';

export default function App() {
  return (
    <>
      <nav>
        <strong>Resource Tracking</strong>
        <NavLink to="/">Resources</NavLink>
        <NavLink to="/assigned">Assigned</NavLink>
        <NavLink to="/transactions">Transactions</NavLink>
      </nav>
      <main>
        <Routes>
          <Route path="/" element={<ResourcesPage />} />
          <Route path="/assigned" element={<AssignedPage />} />
          <Route path="/transactions" element={<TransactionsPage />} />
        </Routes>
      </main>
    </>
  );
}