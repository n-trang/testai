const { TeamsActivityHandler, CardFactory, MessageFactory, TurnContext } = require('botbuilder');
const { createJiraCard } = require('./jiraHandler');
const { createSalesforceCard } = require('./salesforceHandler');

class TeamsBot extends TeamsActivityHandler {
    constructor() {
        super();
        this.conversationReferences = {};

        this.onMessage(async (context, next) => {
            this.addConversationReference(context.activity);
            await context.sendActivity(`You said '${context.activity.text}'. Conversation reference saved for notifications.`);
            await next();
        });

        this.onMembersAdded(async (context, next) => {
            const membersAdded = context.activity.membersAdded;
            for (let cnt = 0; cnt < membersAdded.length; cnt++) {
                if (membersAdded[cnt].id !== context.activity.recipient.id) {
                    this.addConversationReference(context.activity);
                }
            }
            await next();
        });
    }

    addConversationReference(activity) {
        const conversationReference = TurnContext.getConversationReference(activity);
        this.conversationReferences[conversationReference.conversation.id] = conversationReference;
    }

    async handleJiraNotification(adapter, jiraData) {
        const card = createJiraCard(jiraData);
        for (const conversationReference of Object.values(this.conversationReferences)) {
            await adapter.continueConversationAsync(process.env.MicrosoftAppId, conversationReference, async (context) => {
                await context.sendActivity({ attachments: [card] });
            });
        }
    }

    async handleSalesforceNotification(adapter, sfData) {
        const card = createSalesforceCard(sfData);
        for (const conversationReference of Object.values(this.conversationReferences)) {
            await adapter.continueConversationAsync(process.env.MicrosoftAppId, conversationReference, async (context) => {
                await context.sendActivity({ attachments: [card] });
            });
        }
    }
}

module.exports.TeamsBot = TeamsBot;
