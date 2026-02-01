import { Web} from "@pnp/sp/presets/all";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import {IStateVariables} from '../CommonMethods/IStateVariables';
import {EnumListNames} from '../CommonEnum/ListNamesNums';
export class CrudOperationServiceClass{
    private SPweb; 
    constructor(weburl:string){
        this.SPweb=Web(weburl);
    }
    
public async AddEntries(DataToAdd:IStateVariables):Promise<any>{
    try{
       alert('List Name :'+ EnumListNames.DemoList);
    console.log(this.SPweb);
       const SourceList = this.SPweb.lists.getByTitle(EnumListNames.DemoList);
       const Sourcelistitems =await SourceList.items.add({
        Title:DataToAdd.Title,
        FirstName:DataToAdd.FirstName,
        LastName:DataToAdd.LastName,
        BirthdayDate:DataToAdd.BirthdayDate.toString(),
        InWhichClass:DataToAdd.InWhichClass,
        Loginname:DataToAdd.Loginname
       });
       return Sourcelistitems;
    }
   catch(Error){
    console.log("Error Occured Duing Adding Entires:",Error);
   }
}
}