// Le serveur local (python -m http.server) donne la liste des ICS sous forme de liens.
// L'aperçu Streamlit, lui, fournit déjà son catalogue complet dans la page.
export async function ajouterEquipesAA(catalogue) {
    const response = await fetch('ics_groupes/', { cache: 'no-store' });
    if (!response.ok) throw new Error(`ics_groupes/ : HTTP ${response.status}`);
    const listing = new DOMParser().parseFromString(await response.text(), 'text/html');
    const teams = new Map();
    for (const link of listing.querySelectorAll('a[href]')) {
        const fileName = link.getAttribute('href').split('/').pop();
        if (!/^M\d+-AA(?:-[A-Z0-9]+)*\.ics$/.test(fileName) || /-GR\d+\.ics$/.test(fileName)) continue;
        teams.set(fileName, { fileName, name: fileName.slice(0, -4), localOnly: true });
    }
    if (!teams.size) return;

    // Conserver les noms et les couleurs du catalogue sans afficher deux fois la même équipe.
    catalogue.sections ??= [];
    for (const section of [catalogue, ...catalogue.sections]) {
        section.groupes = section.groupes.filter(group => {
            if (!teams.has(group.fileName)) return true;
            teams.set(group.fileName, group);
            return false;
        });
    }
    catalogue.sections.unshift({
        title: 'Équipes AA',
        checkedByDefault: true,
        groupes: [...teams.values()].sort((a, b) => a.name.localeCompare(b.name, 'fr', { numeric: true }))
    });
}
