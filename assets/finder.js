(() => {
  const box=document.querySelector('.finder');
  const field=box.querySelector('input'),status=box.querySelector('[role=status]'),reset=box.querySelector('button');
  const normalize=text=>text.toLowerCase().replace(/[\s-]+/g,'');
  const cards=Array.from(document.querySelectorAll('.product-grid .product-card'),card=>({
    card, key:normalize(card.querySelector('h2').textContent+' '+card.querySelector('a').pathname.split('/')[2])
  }));
  function filter(){
    const query=normalize(field.value);
    let count=0;
    for(const {card,key} of cards){
      card.hidden=!key.includes(query);
      if(!card.hidden)count++;
    }
    status.textContent=count?count+'개 상품':'검색 결과가 없습니다';
    reset.hidden=!field.value;
  }
  field.addEventListener('input',filter);
  reset.onclick=()=>{field.value='';filter();field.focus()};
  filter();
})();
