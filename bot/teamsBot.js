// Copyright (c) Microsoft Corporation. All rights reserved.
// Licensed under the MIT License.

const {
  TeamsActivityHandler,
  TurnContext,
  MessageFactory,
  CardFactory
} = require("botbuilder");
const path = require('path');

// Read botFilePath and botFileSecret from .env file.
require('dotenv').config({ path: path.resolve(__dirname, '../env/.env.local') }); // If deploying or provisioning the sample, please replace this with .env.dev

/**
 * TeamsBot class extends TeamsActivityHandler to handle Teams-specific activities.
*/
class TeamsBot extends TeamsActivityHandler {

  /**
   * Constructor for TeamsBot.
   * @param {Object} conversationReferences - Dictionary for storing ConversationReference objects.
   * @param {string} externalServiceUrl
   */
  constructor(serviceurl, conversationReferences) {
    super();
    this.externalServiceUrl = serviceurl
    this.conversationReferences = conversationReferences;

    this.onConversationUpdate(async (context, next) => {
      this.addConversationReference(context.activity);
      await next();
    });

    this.onMessage(async (context, next) => {

      const text = TurnContext.removeRecipientMention(context.activity)?.trim() || context.activity.text?.trim() || "";
      const lower = text.toLowerCase();

      const value = context.activity.value || {};
      const verb = value?.action?.verb;


      console.log(lower);
      
      if (lower.startsWith("link")) {
        await this.handleLink(context);
      } else if (lower.startsWith("unlink")) {
        await this.handleUnlink(context);
      } else if (lower.startsWith("help")) {
        await context.sendActivity(
          MessageFactory.text(
            "Commands:\n- link <your-id>: Links this chat to your external ID.\n- unlink: Removes any existing link.\n- help: Show this message."
          )
        );
      } else if (lower.startsWith("mentionme")) {
        await this.handleMessageMentionMeOneOnOne(context);
      } else if(!verb){
        await context.sendActivity(
          MessageFactory.text(
            `You said : ${text} . Send 'help' to see all commands.`
          ));
      }

      if(verb)
      switch (verb) {
        case "openLink":
          await context.sendActivity("Opening link… (handled client-side)");
          break;

        case "acknowledge": {
          const notifId = value?.id;
          await context.sendActivity(`Acknowledged ✅ (id: ${notifId})`);
          break;
        }

        default:
          await context.sendActivity(`Unknown action: ${verb}`);
      }

      this.addConversationReference(context.activity);
      // await context.sendActivity(`You sent '${context.activity.text}'. Navigate to ${process.env.PROVISIONOUTPUT__BOTOUTPUT__SITEENDPOINT}/api/notify to proactively message everyone who has previously messaged this bot.`);
      await next();
    });

    this.onMembersAdded(async (context, next) => {
      const membersAdded = context.activity.membersAdded || [];
      for (const member of membersAdded) {
        if (member.id !== context.activity.recipient.id) {
          await context.sendActivity(
            "Welcome to the Notifications Bot! \n Send 'link <your-id>' to connect this chat. Use 'help' for details."
          );
        }
      }
      await next();
    });

    this.onInvokeActivity = async (context) => {
      console.log("AdaptiveCard invoke:", JSON.stringify(context.activity, null, 2));

      const value = context.activity.value || {};
      const verb = value?.action?.verb;

      if (!verb) {
        await context.sendActivity("No action verb found.");
        return { status: 200 };
      }

      switch (verb) {
        case "openLink":
          await context.sendActivity("Opening link… (handled client-side)");
          break;

        case "acknowledge": {
          const notifId = value?.id;
          await context.sendActivity(`Acknowledged ✅ (id: ${notifId})`);
          break;
        }

        default:
          await context.sendActivity(`Unknown action: ${verb}`);
      }

      return { status: 200 };
    };
  }

  /**
   * Adds a conversation reference to the dictionary.
   * @param {Object} activity - The activity object from the context.
   */
  addConversationReference(activity) {
    const conversationReference = TurnContext.getConversationReference(activity);
    this.conversationReferences[conversationReference.conversation.id] = conversationReference;
  }

  getConversationReference(context) {
    return TurnContext.getConversationReference(context.activity);
  }

  async handleMessageMentionMeOneOnOne(context) {

    const mention = {
      mentioned: context.activity.from,
      text: `<at>${context.activity.from.name}</at>`,
      type: "mention"
    };

    const replyActivity = MessageFactory.text(`Hello ${mention.text}! You asked me to mention you.`);
    replyActivity.entities = [mention];

    await context.sendActivity(replyActivity);
  }

  async handleLink(context) {

    const user = context.activity.from
    if (!this.externalServiceUrl) {
      await context.sendActivity("Server missing external service URL configuration.");
      return;
    }

    const reference = this.getConversationReference(context);
    try {
      const res = await fetch(`${this.externalServiceUrl}/subscriptions`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ user, reference }),
      });
      const data = (await res.json());
      if (!res.ok) {
        throw new Error(data?.message || `Failed with ${res.status}`);
      }

      const name = user.name
      await context.sendActivity(`Linked as ${name}`);

      // Confirm with a small adaptive card
      const card = CardFactory.adaptiveCard({
        type: "AdaptiveCard",
        $schema: "http://adaptivecards.io/schemas/adaptive-card.json",
        version: "1.5",
        body: [
          { type: "TextBlock", text: "Subscription linked", weight: "Bolder", size: "Medium" },
          { type: "TextBlock", text: `Name: ${name}`, wrap: true }
        ],
        actions: [
          { type: "Action.Submit", title: "OK", data: { action: { verb: "acknowledge" }, name } }
        ]
      });
      await context.sendActivity({ attachments: [card] });
    } catch (e) {
      await context.sendActivity(`Link failed: ${e.message}`);
    }
  }

  async handleUnlink(context) {
    if (!this.externalServiceUrl) {
      await context.sendActivity("Server missing external service URL configuration.");
      return;
    }
    const reference = this.getConversationReference(context);
    try {
      const res = await fetch(`${this.externalServiceUrl}/subscriptions`, {
        method: "DELETE",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ reference }),
      });
      if (!res.ok) {
        const data = await res.json().catch(() => undefined);
        throw new Error(data?.message || `Failed with ${res.status}`);
      }
      await context.sendActivity("Unlinked this chat from any IDs.");
    } catch (e) {
      await context.sendActivity(`Unlink failed: ${e.message}`);
    }
  }
}

module.exports.TeamsBot = TeamsBot;