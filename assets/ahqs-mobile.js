(function(){
  // Keep the newsletter one tap away in the shared navigation.
  document.querySelectorAll('.ahqs-primary-nav,.ahqs-mobile-links').forEach(function(menu){
    if(menu.querySelector('.ahqs-subscribe-nav'))return;
    var link=document.createElement('a');
    link.className='ahqs-subscribe-nav';
    link.href='/accreditation-intelligence.html?view=subscribe-live#subscribe';
    link.textContent='Subscribe';
    menu.insertBefore(link,menu.classList.contains('ahqs-mobile-links')?menu.firstElementChild:menu.querySelector('.ahqs-nav-cta'));
  });
  // Make the public customer review page discoverable without sign-in.
  function reviewLink(){
    var link=document.createElement('a');
    link.href='/reviews.html';
    link.textContent='Leave a Review';
    return link;
  }
  document.querySelectorAll('.ahqs-primary-nav,.ahqs-mobile-links').forEach(function(menu){
    if(menu.querySelector('a[href="/reviews.html"],a[href="reviews.html"]'))return;
    var link=reviewLink();
    link.className='ahqs-review-nav';
    var contact=Array.from(menu.querySelectorAll('a')).find(function(a){return a.textContent.trim()==='Contact';});
    menu.insertBefore(link,contact?contact.nextSibling:menu.querySelector('.ahqs-nav-cta'));
    if(menu.classList.contains('ahqs-primary-nav')){
      menu.style.setProperty('flex-wrap','wrap','important');
      menu.style.setProperty('min-width','0','important');
      menu.style.justifyContent='flex-end';
    }
  });
  document.querySelectorAll('footer h4').forEach(function(heading){
    if(heading.textContent.trim()!=='Company')return;
    var group=heading.parentElement;
    if(!group.querySelector('a[href="/reviews.html"],a[href="reviews.html"]'))group.appendChild(reviewLink());
  });
  if(location.pathname.split('/').pop()==='products.html'){
    var hero=document.querySelector('.pagehero .container');
    if(hero&&!hero.querySelector('a[href="/reviews.html"]')){
      var link=reviewLink();
      link.className='game-shop-cta';
      link.style.cssText='display:inline-block;background:#f3ce6b;color:#0b263c;padding:10px 16px;border-radius:10px;font-weight:800;text-decoration:none;';
      var prompt=document.createElement('p');
      prompt.style.marginTop='16px';
      prompt.appendChild(document.createTextNode('Used our tools or services? Share your honest feedback. '));
      prompt.appendChild(link);
      hero.appendChild(prompt);
    }
  }
  // Mark the current page in the navigation
  try{
    var path=location.pathname.replace(/\/+$/,'/');var file=path.split('/').pop()||'index.html';
    document.querySelectorAll('.ahqs-primary-nav a,.ahqs-mobile-links a').forEach(function(a){
      if(a.textContent.trim()==='Gap Assessment Radar')a.textContent='Gap Assessment';
      if(a.classList.contains('ahqs-nav-cta'))return;
      var h=(a.getAttribute('href')||'').split('#')[0];if(h==='/'||h==='')h='index.html';
      if(h.split('/').pop()===file)a.setAttribute('aria-current','page');
    });
  }catch(e){}
  // Close the mobile menu after a link is tapped or when tapping outside
  document.addEventListener('click',function(e){
    document.querySelectorAll('details.ahqs-mobile-menu[open]').forEach(function(d){
      if(!d.contains(e.target)||e.target.closest('.ahqs-mobile-links a'))d.removeAttribute('open');
    });
  });
  // Back-to-top button for long pages
  var b=document.createElement('button');b.type='button';b.className='ahqs-to-top';b.setAttribute('aria-label','Back to top of page');b.textContent='\u2191';
  b.addEventListener('click',function(){window.scrollTo({top:0,behavior:'smooth'})});
  document.addEventListener('DOMContentLoaded',function(){document.body.appendChild(b)});
  if(document.body)document.body.appendChild(b);
  window.addEventListener('scroll',function(){b.classList.toggle('show',window.scrollY>900)},{passive:true});
})();

// AHQS public marketing pages only: keep the Gabster widget away from
// payment, account, feedback and interactive assessment pages.
(function () {
  if (location.hostname !== 'ahqshealthcare.com') return;
  var publicPaths = [
    '/', '/index.html', '/about.html', '/services.html', '/products.html',
    '/faq.html', '/experience-outcomes.html',
    '/aabb-transfusion-medicine-consulting.html',
    '/aabb-transfusion-service-audit-preparation.html',
    '/cap-accreditation-consulting.html', '/cap-accreditation-landing.html',
    '/cap-laboratory-inspection-readiness-guide.html', '/clinical-audit-consulting.html',
    '/healthcare-excellence-consulting.html', '/healthcare-quality-consulting.html',
    '/hospital-accreditation-consulting.html', '/hospital-accreditation-readiness-guide.html',
    '/iso-15189-consulting.html', '/iso-15189-consulting-landing.html',
    '/iso-15189-gap-analysis-checklist.html', '/jci-accreditation-consulting.html',
    '/jci-accreditation-landing.html', '/laboratory-capa-root-cause-analysis.html',
    '/laboratory-inspection-readiness-common-gaps.html',
    '/laboratory-inspection-readiness-toolkit.html', '/laboratory-quality-management.html',
    '/patient-safety-risk-management.html'
  ];
  if (publicPaths.indexOf(location.pathname) === -1) return;
  function loadGabster() {
    if (!document.body || document.querySelector('script[data-gabster-widget]')) return;
    var script = document.createElement('script');
    script.setAttribute('data-gabster-widget', '');
    script.setAttribute('data-embed-type', 'widget');
    script.src = 'https://widget.gabster.ai/loader?cbid=6b2af54d5ef6cd8574600b0c';
    script.async = true;
    script.referrerPolicy = 'strict-origin';
    document.body.appendChild(script);
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', loadGabster, {once:true});
  else loadGabster();
})();
