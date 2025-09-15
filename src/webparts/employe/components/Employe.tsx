import * as React from 'react';
import styles from './Employe.module.scss';
import type { IEmployeProps } from './IEmployeProps';
import { getSP } from '../../../spInit';
import "@pnp/sp/items";
import "@pnp/sp/lists";

interface IEmployeState {
  titre: string;
  montant: number;
  categorie: string;
  dateDepense: string;
  description: string;
  statut: string;
  id?: number;
}

export default class Employe extends React.Component<IEmployeProps, IEmployeState> {
  constructor(props: IEmployeProps) {
    super(props);
    this.state = {
      titre: '',
      montant: 0,
      categorie: '',
      dateDepense: '',
      description: '',
      statut: 'En attente',
      id: undefined
    };
  }

  // Chargement de la dépense si modification
  public async componentDidMount(): Promise<void> {
    const params = new URLSearchParams(window.location.search);
    const id = params.get("ID"); // ✅ MAJUSCULE

    if (id) {
      try {
        const sp = getSP();
        const item = await sp.web.lists
          .getByTitle("demande de dépense")
          .items.getById(Number(id))
          .select(
            "Title",
            "Montant0",
            "Cat_x00e9_gorie_x0020_",
            "Date_x0020_de_x0020_d_x00e9_pens",
            "Description",
            "Statut"
          )();

        console.log("Dépense chargée :", item);

        this.setState({
          id: Number(id),
          titre: item.Title ?? '',
          montant: item.Montant0 ?? 0,
          categorie: item.Cat_x00e9_gorie_x0020_ ?? '',
          dateDepense: item.Date_x0020_de_x0020_d_x00e9_pens
            ? item.Date_x0020_de_x0020_d_x00e9_pens.split("T")[0]
            : '',
          description: item.Description ?? '',
          statut: item.Statut ?? 'En attente'
        });
      } catch (err) {
        console.error("Erreur lors du chargement de la dépense :", err);
        alert("Impossible de charger la dépense. Vérifiez les noms internes des colonnes et la liste.");
      }
    }
  }

  // Ajout ou mise à jour d'une dépense
  private ajouterOuModifierDemande = async (e: React.FormEvent<HTMLFormElement>) => {
    e.preventDefault();
    const sp = getSP();

    try {
      const payload = {
        Title: this.state.titre || "",
        Montant0: Number(this.state.montant) || 0,
        Cat_x00e9_gorie_x0020_: this.state.categorie || "",
        Date_x0020_de_x0020_d_x00e9_pens: this.state.dateDepense || "",
        Description: this.state.description || "",
        Statut: this.state.statut || "En attente"
      };

      console.log("Payload envoyé :", payload);

      if (this.state.id) {
        await sp.web.lists.getByTitle("demande de dépense").items.getById(this.state.id).update(payload);
        alert("✅ Demande mise à jour avec succès !");
      } else {
        await sp.web.lists.getByTitle("demande de dépense").items.add(payload);
        alert("✅ Demande ajoutée avec succès !");
      }

      window.location.href = "https://mohetn.sharepoint.com/sites/depensesproject/SitePages/liste-de-demandes.aspx";
    } catch (err) {
      console.error("Erreur lors de l'ajout ou mise à jour :", err);
      alert("Impossible d'ajouter ou modifier la dépense. Vérifiez les noms des colonnes et les types de champs.");
    }
  };

  public render(): React.ReactElement<IEmployeProps> {
    const { userDisplayName } = this.props;

    return (
      <section className={styles.employe} style={{ backgroundColor: "#f5f0e1", padding: "24px", borderRadius: "10px", maxWidth: "700px", margin: "20px auto", boxShadow: "0 3px 15px rgba(0,0,0,0.1)" }}>
        <div className={styles.welcome}>
          <h2 style={{ color: "#001f3f" }}>Bonjour, {userDisplayName} 👋</h2>
        </div>

        <form onSubmit={this.ajouterOuModifierDemande} style={{ marginTop: "20px" }}>
          <h3 style={{ color: "#001f3f", marginBottom: "15px" }}>
            {this.state.id ? "✏️ Modifier une demande" : "➕ Ajouter une demande"}
          </h3>

          {/* Champs du formulaire */}
          <div style={{ marginBottom: "12px" }}>
            <label style={{ fontWeight: "bold" }}>Titre :</label>
            <input type="text" value={this.state.titre} onChange={(e) => this.setState({ titre: e.target.value })} required
              style={{ width: "100%", padding: "8px", borderRadius: "5px", border: "1px solid #ccc", marginTop: "4px" }}
            />
          </div>

          <div style={{ marginBottom: "12px" }}>
            <label style={{ fontWeight: "bold" }}>Montant (€) :</label>
            <input type="number" value={this.state.montant} onChange={(e) => this.setState({ montant: Number(e.target.value) })} required
              style={{ width: "100%", padding: "8px", borderRadius: "5px", border: "1px solid #ccc", marginTop: "4px" }}
            />
          </div>

          <div style={{ marginBottom: "12px" }}>
            <label style={{ fontWeight: "bold" }}>Catégorie :</label>
            <input type="text" value={this.state.categorie} onChange={(e) => this.setState({ categorie: e.target.value })} required
              style={{ width: "100%", padding: "8px", borderRadius: "5px", border: "1px solid #ccc", marginTop: "4px" }}
            />
          </div>

          <div style={{ marginBottom: "12px" }}>
            <label style={{ fontWeight: "bold" }}>Date de dépense :</label>
            <input type="date" value={this.state.dateDepense} onChange={(e) => this.setState({ dateDepense: e.target.value })} required
              style={{ width: "100%", padding: "8px", borderRadius: "5px", border: "1px solid #ccc", marginTop: "4px" }}
            />
          </div>

          <div style={{ marginBottom: "12px" }}>
            <label style={{ fontWeight: "bold" }}>Description :</label>
            <textarea value={this.state.description} onChange={(e) => this.setState({ description: e.target.value })}
              style={{ width: "100%", padding: "8px", borderRadius: "5px", border: "1px solid #ccc", marginTop: "4px" }}
            />
          </div>

          <div style={{ marginBottom: "15px" }}>
            <label style={{ fontWeight: "bold" }}>Statut :</label>
            <select value={this.state.statut} onChange={(e) => this.setState({ statut: e.target.value })}
              style={{ width: "100%", padding: "8px", borderRadius: "5px", border: "1px solid #ccc", marginTop: "4px" }}
            >
              <option>En attente</option>
              <option>Approuvée</option>
              <option>Refusée</option>
            </select>
          </div>

          <button type="submit"
            style={{ backgroundColor: "#001f3f", color: "#fff", border: "none", padding: "10px 20px", borderRadius: "6px", cursor: "pointer", fontSize: "16px", transition: "background-color 0.3s" }}
            onMouseEnter={(e) => (e.currentTarget.style.backgroundColor = "#003366")}
            onMouseLeave={(e) => (e.currentTarget.style.backgroundColor = "#001f3f")}
          >
            {this.state.id ? "💾 Mettre à jour" : "➕ Ajouter"}
          </button>
        </form>
      </section>
    );
  }
}
