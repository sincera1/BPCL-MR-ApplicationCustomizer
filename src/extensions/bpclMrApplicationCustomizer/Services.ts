import { SPFI } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/site-groups/web";
import "@pnp/sp/site-users/web";

export interface IMenuItem {
    Id: number;
    LinkTitle: string;
    TitleHindi: string;
    TitleMarathi: string;
    IconClass: string;
    RedirectURL: {
        Url: string;
        Description: string;
    };
    Sequence: number;
    IsActive: boolean;
    ParentMenu?: {
        Id: number;
        Title: string;
    } | null;
}

export default class Services {

    private _sp: SPFI;

    constructor(sp: SPFI) {
        this._sp = sp;
    }

    public async getMasterMenu(): Promise<IMenuItem[]> {

        const items: IMenuItem[] = await this._sp.web.lists
            .getByTitle("MR_SL_MasterMenu")
            .items
            .select(
                "Id",
                "LinkTitle",
                "TitleHindi",
                "TitleMarathi",
                "RedirectURL",
                "IconClass",
                "Sequence",
                "IsActive",
                "ParentMenu/Id",
                "ParentMenu/Title"
            )
            .expand("ParentMenu")
            .top(500)
            .filter("IsActive eq 1")
            .orderBy("Sequence", true)();

        return items;
    }

    public async getVisitorsGroupCount(): Promise<number> {
    try {
        const visitors = await this._sp.web
            .associatedVisitorGroup
            .users
            .select("Id")();

        return visitors.length;
    }
    catch (error) {
        console.error("Error fetching Visitors Group count:", error);
        return 0;
    }
}
}