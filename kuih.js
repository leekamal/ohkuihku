(function () {
  document.head.insertAdjacentHTML('beforeend', `<style>
#menuContainer{display:grid;grid-template-columns:1fr 1fr;gap:10px}
#menuContainer>.loading{grid-column:1/-1}
#menuContainer .menu-card{flex-direction:column;align-items:stretch;justify-content:flex-start;padding:8px;text-align:center}
#menuContainer .item-info{flex:1}
#menuContainer .item-meta,#menuContainer .qty-controls{justify-content:center}
.photo{width:100%;aspect-ratio:1;object-fit:cover;border-radius:8px;cursor:zoom-in}
.sold-out .photo{filter:grayscale(1)}
.summary-card{position:sticky;bottom:8px;z-index:5}
#zoom{position:fixed;inset:0;background:#000d;display:none;place-items:center;z-index:20;padding:16px;cursor:zoom-out}
#zoom img{max-width:100%;max-height:90vh;border-radius:12px}
</style>`);
  document.body.insertAdjacentHTML('beforeend', '<div id="zoom"><img alt=""></div>');
  const zoom = document.getElementById('zoom');
  zoom.onclick = () => zoom.style.display = 'none';

  function decorate() {
    document.querySelectorAll('#menuContainer .menu-card').forEach((card, i) => {
      const m = menuData[i];
      const img = new Image();
      img.className = 'photo';
      img.alt = m.item;
      img.src = 'kuih/' + m.item.trim().toLowerCase().replace(/[^a-z0-9]+/g, '_') + '.jpg';
      img.onerror = () => img.remove();
      img.onclick = () => { zoom.firstChild.src = img.src; zoom.style.display = 'grid'; };
      card.prepend(img);
      if (!(m.price > 0)) {
        card.querySelectorAll('.qty-btn').forEach(b => b.disabled = true);
        card.querySelector('.item-meta span').textContent = 'Harga belum ditetapkan';
      }
    });
  }

  const original = renderMenu;
  renderMenu = function () { original(); decorate(); };
  if (menuData.length) renderMenu();
})();
