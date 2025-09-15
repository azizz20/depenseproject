import * as React from "react";
import { useEffect, useState } from "react";
import { IListeDepensesProps } from "./IListeDepensesProps";

interface IDepense {
  Id: number;
  Title: string;
  Montant0: number;
  Cat_x00e9_gorie_x0020_: string;
  Date_x0020_de_x0020_d_x00e9_pens: string;
  Description: string;
  Statut: string;
}

const ListeDepenses: React.FC<IListeDepensesProps> = ({ sp }) => {
  const [depenses, setDepenses] = useState<IDepense[]>([]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string>("");

  useEffect(() => { fetchDepenses(); }, []);

  const fetchDepenses = async () => {
    setLoading(true); setError("");
    try {
      const items: IDepense[] = await sp.web.lists
        .getByTitle("demande de dépense")
        .items.select(
          "Id",
          "Title",
          "Montant0",
          "Cat_x00e9_gorie_x0020_",
          "Date_x0020_de_x0020_d_x00e9_pens",
          "Description",
          "Statut"
        )();
      setDepenses(items);
    } catch (err) {
      console.error("Erreur lors du chargement :", err);
      setError("Impossible de charger les dépenses. Vérifiez le nom de la liste et les colonnes.");
    } finally { setLoading(false); }
  };

  const supprimerDepense = async (id: number) => {
    if (!confirm("⚠️ Voulez-vous vraiment supprimer cette dépense ?")) return;
    try {
      await sp.web.lists.getByTitle("demande de dépense").items.getById(id).delete();
      alert("✅ Dépense supprimée avec succès !");
      fetchDepenses();
    } catch (err) {
      console.error("Erreur lors de la suppression :", err);
      alert("Impossible de supprimer la dépense.");
    }
  };

  const modifierDepense = (id: number) => {
    const baseUrl = "https://mohetn.sharepoint.com/sites/depensesproject/SitePages/demande-de-dépense.aspx";
    const url = `${baseUrl}?ID=${id}`; // ✅ MAJUSCULE
    window.location.href = url;
  };

  if (loading) return <p>⏳ Chargement des dépenses...</p>;
  if (error) return <p style={{ color: "red" }}>{error}</p>;

  return (
    <section style={{ padding: "16px", fontFamily: "Arial, sans-serif" }}>
      <h2 style={{ marginBottom: "16px", color: "#333" }}>📌 Liste des demandes de dépenses</h2>
      {depenses.length === 0 ? <p>⚠️ Aucune dépense trouvée.</p> : (
        <table style={{ width: "100%", borderCollapse: "collapse", boxShadow: "0 2px 8px rgba(0,0,0,0.1)" }}>
          <thead>
            <tr style={{ backgroundColor: "#001f3f", color: "#fff" }}>
              <th style={{ padding: "12px", textAlign: "center" }}>Titre</th>
              <th style={{ padding: "12px", textAlign: "center" }}>Montant (€)</th>
              <th style={{ padding: "12px", textAlign: "center" }}>Catégorie</th>
              <th style={{ padding: "12px", textAlign: "center" }}>Date</th>
              <th style={{ padding: "12px", textAlign: "center" }}>Description</th>
              <th style={{ padding: "12px", textAlign: "center" }}>Statut</th>
              <th style={{ padding: "12px", textAlign: "center" }}>Actions</th>
            </tr>
          </thead>
          <tbody>
            {depenses.map((depense, index) => (
              <tr key={depense.Id} style={{ backgroundColor: index % 2 === 0 ? "#fdfdfd" : "#f0f8ff", transition: "background-color 0.3s" }}
                  onMouseEnter={(e) => (e.currentTarget.style.backgroundColor = "#e6f7ff")}
                  onMouseLeave={(e) => (e.currentTarget.style.backgroundColor = index % 2 === 0 ? "#fdfdfd" : "#f0f8ff")}
              >
                <td style={{ padding: "10px", textAlign: "center" }}>{depense.Title}</td>
                <td style={{ padding: "10px", textAlign: "center" }}>{depense.Montant0 ?? "—"}</td>
                <td style={{ padding: "10px", textAlign: "center" }}>{depense.Cat_x00e9_gorie_x0020_ ?? "—"}</td>
                <td style={{ padding: "10px", textAlign: "center" }}>{depense.Date_x0020_de_x0020_d_x00e9_pens?.split("T")[0] ?? "—"}</td>
                <td style={{ padding: "10px", textAlign: "center" }}>{depense.Description ?? "—"}</td>
                <td style={{ padding: "10px", textAlign: "center" }}>{depense.Statut ?? "En attente"}</td>
                <td style={{ padding: "10px", textAlign: "center" }}>
                  <button onClick={() => modifierDepense(depense.Id)} style={{ marginRight: "8px", padding: "6px 12px", backgroundColor: "#001f3f", color: "#fff", border: "none", borderRadius: "4px", cursor: "pointer", transition: "background-color 0.3s" }}
                    onMouseEnter={(e) => (e.currentTarget.style.backgroundColor = "#003366")}
                    onMouseLeave={(e) => (e.currentTarget.style.backgroundColor = "#001f3f")}
                  >
                    ✏️ Modifier
                  </button>
                  <button onClick={() => supprimerDepense(depense.Id)} style={{ padding: "6px 12px", backgroundColor: "#dc3545", color: "#fff", border: "none", borderRadius: "4px", cursor: "pointer", fontSize: "16px", transition: "background-color 0.3s" }}
                    onMouseEnter={(e) => (e.currentTarget.style.backgroundColor = "#c82333")}
                    onMouseLeave={(e) => (e.currentTarget.style.backgroundColor = "#dc3545")}
                    title="Supprimer"
                  >
                    🗑️
                  </button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      )}
    </section>
  );
};

export default ListeDepenses;
