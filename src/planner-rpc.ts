/**
 * Private entrypoint for the projects planner Worker. Only a Worker on this Cloudflare account with a service
 * binding to `onenote-todo` and `entrypoint = "PlannerTodo"` can call these; there is no HTTP route.
 * See src/planner.ts.
 */
import { WorkerEntrypoint } from "cloudflare:workers";
import type { Env } from "./env";
import { contactsStatus, listContacts } from "./contacts";
import { createTask, deleteTask, ensureList, listTasks, updateTask, type PlannerTodoFields } from "./planner";

export class PlannerTodo extends WorkerEntrypoint<Env> {
	/** false until someone has signed in to this app with Microsoft. */
	async signedIn(): Promise<boolean> {
		return !!(await this.env.DB.prepare("SELECT 1 FROM auth WHERE id = 1").first());
	}
	contactsStatus() { return contactsStatus(this.env); }
	listContacts() { return listContacts(this.env); }
	ensureList(name: string) { return ensureList(this.env, name); }
	listTasks(listId: string) { return listTasks(this.env, listId); }
	createTask(listId: string, fields: PlannerTodoFields) { return createTask(this.env, listId, fields); }
	updateTask(listId: string, id: string, fields: PlannerTodoFields) { return updateTask(this.env, listId, id, fields); }
	deleteTask(listId: string, id: string) { return deleteTask(this.env, listId, id); }
}
