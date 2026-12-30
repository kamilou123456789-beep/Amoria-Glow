import { versHash } from './navigation';
export default ({ href, ...r }) => <a href={'#' + versHash(href)} {...r} />;
