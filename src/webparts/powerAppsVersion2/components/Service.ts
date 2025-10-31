import {sp} from "@pnp/sp/presets/all";
import "@pnp/sp/webs";
import "@pnp/sp/folders";
import "@pnp/sp/lists";
import "@pnp/sp/views";
import "@pnp/sp/items";
import "@pnp/sp/site-users/web";
import "@pnp/sp/fields";
import "@pnp/sp/attachments";
import "@pnp/sp/files";

export default class Service {

    public mysitecontext: any;

    public constructor(siteUrl: string, Sitecontext: any) {
        this.mysitecontext = Sitecontext;


        sp.setup({
            sp: {
                baseUrl: siteUrl

            },
        });

    }

   

    public async getUserByLogin(LoginName:string):Promise<any>{
        try{
            const user = await sp.web.siteUsers.getByLoginName(LoginName).get();
            return user;
        }catch(error){
            console.log(error);
        }
    }

  

    public Test()
    {
 
        //console.log(this.Save("","","2","","","","","","","","","",2,"","","","","","","",2,""));
    console.log(this.EMPdetails("","","","","",""));
     
 
    }


private async EMPdetails(
     MySystemorTechnicalOwnerNames:string,
      MyBusinessPurpose:string,
      MyActivestatus:string,
     MyPowerAppAudience:string,
    MySupportingDocumenation:string,
    acceptedFiles:any) {

    
        
        
        let Myval='Completed';

        let MyListTitle='PowerApp Survey';

        let file=acceptedFiles;

        try
        {
    
       // let Filemal=[];
    
        
        let Varmyval= await sp.web.lists.getByTitle(MyListTitle).items.add({
        
        Title:"Employee Submitted Record",
        ActiveStatus:MyActivestatus,
        BusinessPurpose:MyBusinessPurpose,
        PowerAppAudience:MyPowerAppAudience,
        SupportingDocumenation:MySupportingDocumenation,
        //SystemorTechnicalOwnernamesId:{ results: MySystemOwner.map((u: any) => Number(u.Id ? u.Id : u))},
        SystemorTechnicalOwnernamess:MySystemorTechnicalOwnerNames,
        
        
        }).then (async r => {

            for(var count=0;count<file.length;count++)
            {
             await r.item.attachmentFiles.add(file[count].name, file[count]).then(result => {
            console.log(result);
            
        
              })
        
            }

          
        return Myval;
    
        })
    
       return Varmyval;
    
        
      }
    
    
    
      catch (error) {
        console.log(error);
      }

    }

}
