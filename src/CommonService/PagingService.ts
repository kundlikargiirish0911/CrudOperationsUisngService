import { sp } from "@pnp/sp/presets/all";
import { IPaginationfieldState } from "../CommonMethods/IStateVariables";
import { EnumListNames } from "../CommonEnum/ListNamesNums";

export default class PaginatedServiceClass {

    public static async Getallsplistpageditems(): Promise<IPaginationfieldState[]> {


        try {

            let ListItems: any[] = [];
            let Pageditems = await sp.web.lists.getByTitle(EnumListNames.EmpData)
                .items
                .select("Id", "Title", "field_1", "field_2", "field_3", "field_4", "field_5", "field_9", "field_12")
                .top(100)
                .getPaged();

            //First Iteration 
            ListItems.push(...Pageditems.results);
            console.log(`1st Iteration Batch ${Pageditems.results.length}`);

            //Continue Iternation for next items post 100 like 101..
            while (Pageditems.hasNext) {
                Pageditems = await Pageditems.getNext();
                ListItems.push(...Pageditems.results);
                console.log(`Next Iteration ${Pageditems.results.length}`);
            }

            console.log(`Total Batach ${ListItems.length}`);

            return ListItems.map((item: any) => ({
                Title: item.Title,   //EEID
                field_1: item.field_1,	//FullName
                field_2: item.field_2,	 //JobTitle
                field_3: item.field_3,	 //Department
                field_4: item.field_4,	 //BusinessUnit
                field_5: item.field_5,	 //Gender	
                field_9: item.field_9,//AnnualSalary
                field_12: item.field_12   //city

            }));
        }
        catch (PagingErr) {
            console.log("Error in Paging webPart While Fetching Items:", PagingErr);
            return [];
        }


    }



}
