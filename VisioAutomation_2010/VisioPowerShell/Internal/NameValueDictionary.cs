using System.Collections.Generic;

namespace VisioPowerShell.Internal
{
    public class NameValueDictionary<T>
    {
        private readonly Dictionary<string, T> _dic;
        private readonly System.Text.RegularExpressions.Regex _regex_name;
        private readonly System.Text.RegularExpressions.Regex _regex_name_wildcard;

        public NameValueDictionary()
        {
            this._regex_name = new System.Text.RegularExpressions.Regex("^[a-zA-Z]*$");
            this._regex_name_wildcard = new System.Text.RegularExpressions.Regex("^[a-zA-Z\\*\\?]*$");
            var compare = System.StringComparer.InvariantCultureIgnoreCase;
            this._dic = new Dictionary<string, T>(compare);
        }

        public T this[string name]
        {
            get { return this._dic[name]; }
            set
            {
                this._AssertKeyIsValid(name);

                if (this._dic.ContainsKey(name))
                {
                    string msg = string.Format("Dictionary already contains a key called \"{0}\"", name);
                    throw new System.ArgumentOutOfRangeException(msg);
                }

                this._dic[name] = value;
            }
        }

        public Dictionary<string, T>.KeyCollection Keys
        {
            get { return this._dic.Keys; }
        }

        private bool _IsValidKey(string name)
        {
            return this._regex_name.IsMatch(name);
        }

        private bool _IsValidKeyWithWildCard(string name)
        {
            return this._regex_name_wildcard.IsMatch(name);
        }

        private void _AssertKeyIsValid(string name)
        {
            if (this._IsValidKey(name))
            {
                return;
            }

            string msg = string.Format("Key name \"{0}\" is not valid", name);
            throw new System.ArgumentOutOfRangeException(msg);
        }

        private void _CheckNameWildcard(string name)
        {
            if (this._IsValidKeyWithWildCard(name))
            {
                return;
            }

            string msg = string.Format("wildcard pattern \"{0}\" is not valid", name);
            throw new System.ArgumentException(msg, nameof(name));
        }

        public IEnumerable<string> ExpandKeyWildcard(string key)
        {
            string str_asterisk = "*";
            string str_questionmark = "?";

            if (key.Contains(str_asterisk) || key.Contains(str_questionmark))
            {
                this._CheckNameWildcard(key);

                var regex = NameValueDictionary<T>._get_regex_for_wild_card_pattern(key);

                foreach (string k in this.Keys)
                {
                    if (regex.IsMatch(k))
                    {
                        yield return k;
                    }
                }
            }
            else
            {
                this._AssertKeyIsValid(key);
                if (this._dic.ContainsKey(key))
                {
                    // found the exact cell name, yield it
                    yield return key;
                }
                else
                {
                    // Coudn't find the exact cell name, yield nothing
                    yield break;
                }
            }
        }

        // Turns names and wildcard patterns into the list of matching key names, without duplicates and
        // in the order given. Anything that matches no key goes into "unmatched".
        public List<string> ExpandNames(IEnumerable<string> names, out List<string> unmatched)
        {
            var expanded = new List<string>();
            var seen = new HashSet<string>(this._dic.Comparer);
            unmatched = new List<string>();

            foreach (string name in names)
            {
                bool matched = false;
                if (this._IsValidKeyWithWildCard(name))
                {
                    foreach (string key in this.ExpandKeyWildcard(name))
                    {
                        matched = true;
                        if (seen.Add(key))
                        {
                            expanded.Add(key);
                        }
                    }
                }

                if (!matched)
                {
                    unmatched.Add(name);
                }
            }

            return expanded;
        }

        private static System.Text.RegularExpressions.Regex _get_regex_for_wild_card_pattern(string s)
        {
            string pat = "^" + System.Text.RegularExpressions.Regex.Escape(s).Replace(@"\*", ".*").Replace(@"\?", ".") + "$";
            var regex_options = System.Text.RegularExpressions.RegexOptions.IgnoreCase;
            var regex = new System.Text.RegularExpressions.Regex(pat, regex_options);
            return regex;
        }

        public bool ContainsKey(string key)
        {
            return this._dic.ContainsKey(key);
        }
    }
}