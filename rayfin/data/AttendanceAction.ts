import { authenticated, date, entity, set, text, uuid } from "@microsoft/rayfin-core";

@entity()
@authenticated(["create", "read", "update"])
export class AttendanceAction {
    @uuid() id!: string;
    @text({ max: 120 }) title!: string;
    @text({ max: 100 }) department!: string;
    @set("absence", "punctuality", "dataQuality", "other") category!: "absence" | "punctuality" | "dataQuality" | "other";
    @date() period!: Date;
    @text({ max: 100 }) ownerTeam!: string;
    @text({ max: 800, optional: true }) notes?: string;
    @set("open", "inProgress", "completed") status!: "open" | "inProgress" | "completed";
    @date({ optional: true }) dueDate?: Date;
    @date() createdAt!: Date;
    @date() updatedAt!: Date;
}
