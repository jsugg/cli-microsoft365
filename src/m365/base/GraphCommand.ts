import auth, { AuthType } from '../../Auth.js';
import Command, { CommandArgs, CommandError } from '../../Command.js';
import { Logger } from '../../cli/Logger.js';

export default abstract class GraphCommand extends Command {
  protected get resource(): string {
    return 'https://graph.microsoft.com';
  }

  protected async initAction(args: CommandArgs, logger: Logger): Promise<void> {
    await super.initAction(args, logger);

    // Session-file connections load no token when theirs is missing or expired; report why
    if (auth.connection.active && !auth.connection.accessTokens[this.resource] &&
      (auth.connection.authType === AuthType.FedAuth || auth.connection.authType === AuthType.AccessToken)) {
      try {
        await auth.ensureAccessToken(this.resource, logger, this.debug);
      }
      catch (err: any) {
        throw new CommandError(err.message);
      }
    }
  }
}
