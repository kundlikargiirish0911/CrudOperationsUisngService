import * as React from 'react';
import { useState } from 'react';
//import styles from './Myfirstfunctioncmp.module.scss';
import type { IMyfirstfunctioncmpProps } from './IMyfirstfunctioncmpProps';
import { IStateVariables } from '../../../CommonMethods/IStateVariables';
import { CrudOperationServiceClass} from '../../../CommonService/CrudOperationService';
//import { escape } from '@microsoft/sp-lodash-subset';
import {sp} from'@pnp/sp/presets/all';

//import { spfi } from "@pnp/sp"; 
//import { SPFx } from "@pnp/sp"; 
import "@pnp/sp/presets/all";
import { PrimaryButton, TextField} from '@fluentui/react';

const Myfirstfunctioncmp :React.FC<IMyfirstfunctioncmpProps>=(props)=>{
const [pagedata,setPagedata]=useState<IStateVariables>({
  Title:"",	
  FirstName:"",	
  LastName:"",	
  BirthdayDate:"",
  InWhichClass:"",
  Loginname:"",
});

// //works as componnent did mout
// React.useEffect(()=>{
//   const sp = spfi().using(SPFx(props.SharedContext));
//   console.log(sp);
//   // sp.setup({
//   //   spfxContext:props.SharedContext as any
//   // })
// },[]);

React.useEffect(()=>{
  sp.setup({
    spfxContext:props.SharedContext as any
  })
},[]);


//creating function to insert page data
const subimitpagedata =async()=>{
  try{

    //creating object of class CrudOperationServiceClass to access its public methods

    const Objectofclass = new CrudOperationServiceClass(props.SharedSiteUrl);
    const pageresult = await Objectofclass.AddEntries(pagedata);
    alert("Item created with id :"+ pageresult.data.Id);
    console.log("Result:"+ pageresult);
    setPagedata({
      Title:"",	
      FirstName:"",	
      LastName:"",	
      BirthdayDate:"",
      InWhichClass:"",
      Loginname:"",
    });
  
  }
  catch(pageerror){
    console.log("Page Error:",pageerror);
  }
}



// Handle event handller for submitting data to sp list 
const handlesubmitdata =React.useCallback((field:keyof IStateVariables,value:string):void=>{
setPagedata(event=>({...event,[field]:value}))

},[]);

const clearpagedata =()=>{
  setPagedata({
    Title:"",	
  FirstName:"",	
  LastName:"",	
  BirthdayDate:"",
  InWhichClass:"",
  Loginname:"",
  });

}

return(
  <>
  <div>Weclome to React Function component</div>
  
  <TextField
  label='Name'
  value={pagedata.Title}
  onChange={(_,e)=>handlesubmitdata("Title",e||'')}
  iconProps={{iconName:'pencil'}}
  />
   <TextField
  label='First name'
  value={pagedata.FirstName}
  onChange={(_,e)=>handlesubmitdata("FirstName",e||'')}
  iconProps={{iconName:'mail'}}
  />
   <TextField
  label='Last name'
  value={pagedata.LastName}
  onChange={(_,e)=>handlesubmitdata("LastName",e||'')}
  />
   <TextField
  label='In Which Class'
  value={pagedata.InWhichClass}
  onChange={(_,e)=>handlesubmitdata("InWhichClass",e||'')}
  prefix='$' suffix='#'
  />

<TextField
  label='Birthday Date'
  value={pagedata.BirthdayDate}
  onChange={(_,e)=>handlesubmitdata("BirthdayDate",e||'')}
  
  />

<TextField
  label='Login Name'
  value={pagedata.Loginname}
  onChange={(_,e)=>handlesubmitdata("Loginname",e||'')}
  
  />
  
  <br/>
  <PrimaryButton
  text='Save'
  onClick={subimitpagedata}
  iconProps={{iconName:'save'}}
  />

<PrimaryButton
  text='cancel'
  onClick={clearpagedata}
  iconProps={{iconName:'save'}}
  />
  </>


)
}


export default Myfirstfunctioncmp;

