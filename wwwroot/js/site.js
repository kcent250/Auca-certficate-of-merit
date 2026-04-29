// site.js – AUCA Certificate Portal

// Live search hint: highlight matching text in results table
document.addEventListener('DOMContentLoaded', () => {
  const searchInput = document.getElementById('SearchTerm');
  if (!searchInput) return;

  searchInput.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      e.target.closest('form')?.submit();
    }
  });
});
