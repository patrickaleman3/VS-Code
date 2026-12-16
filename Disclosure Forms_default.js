async function Button1_click(handle) { 
  let app = await elli.script.getObject("application");
  
  const le1Options = {
    'type': 'form',
    'size': 'lg',
    'name': 'Loan Estimate Page 1',
    'showFooter': true,
    'formType': 'STANDARD_FORM'
  };
  
  const navResp = await app.openModal(le1Options);
}


async function Button2_click(handle) { 
  let app = await elli.script.getObject("application");
  
  const le2Options = {
    'type': 'form',
    'size': 'lg',
    'name': 'Loan Estimate Page 2',
    'showFooter': true,
    'formType': 'STANDARD_FORM'
  };
  
  const navResp = await app.openModal(le2Options);
}


async function Button3_click(handle) { 
  let app = await elli.script.getObject("application");
  
  const le3Options = {
    'type': 'form',
    'size': 'lg',
    'name': 'Loan Estimate Page 3',
    'showFooter': true,
    'formType': 'STANDARD_FORM'
  };
  
  const navResp = await app.openModal(le3Options);
}


async function Button4_click(handle) { 
  let app = await elli.script.getObject("application");
  
  const cd1Options = {
    'type': 'form',
    'size': 'lg',
    'name': 'Closing Disclosure Page 1',
    'showFooter': true,
    'formType': 'STANDARD_FORM'
  };
  
  const navResp = await app.openModal(cd1Options);
}


async function Button5_click(handle) { 
  let app = await elli.script.getObject("application");
  
  const cd2Options = {
    'type': 'form',
    'size': 'lg',
    'name': 'Closing Disclosure Page 2',
    'showFooter': true,
    'formType': 'STANDARD_FORM'
  };
  
  const navResp = await app.openModal(cd2Options);
}

async function Button6_click(handle) { 
  let app = await elli.script.getObject("application");
  
  const cd3Options = {
    'type': 'form',
    'size': 'lg',
    'name': 'Closing Disclosure Page 3',
    'showFooter': true,
    'formType': 'STANDARD_FORM'
  };
  
  const navResp = await app.openModal(cd3Options);
}

async function Button7_click(handle) { 
  let app = await elli.script.getObject("application");
  
  const cd4Options = {
    'type': 'form',
    'size': 'lg',
    'name': 'Closing Disclosure Page 4',
    'showFooter': true,
    'formType': 'STANDARD_FORM'
  };
  
  const navResp = await app.openModal(cd4Options);
}

async function Button8_click(handle) { 
  let app = await elli.script.getObject("application");
  
  const cd5Options = {
    'type': 'form',
    'size': 'lg',
    'name': 'Closing Disclosure Page 5',
    'showFooter': true,
    'formType': 'STANDARD_FORM'
  };
  
  const navResp = await app.openModal(cd5Options);
}
