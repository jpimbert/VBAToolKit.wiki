### Link Commits and Issues
When there is `#<IssueNb>` (with blank before and after and without \< and \>, for example `#5`) in the Title of a Commit, a comment with the same message as the commit is automatically added by GitHub and attached to the issue with the same number.

### Mergetool and conflicts
Be careful with mergetool utilities. Some of same may change the end of line characters (Unix convention vs Windows convention) and the source file produced could be corrupted from a Windows perspective.  
We can use WinMerge to visually edit a git diff file.  
`git checkout --ours <file>` will keep our local file when merging from another branch.  
`git checkout --theirs <file>` will keep the file from the other branch.  
When there is a conflict with a binary file, the local file is kept in the working directory, use `git checkout --theirs <file>` to keep the file from the other branch.

### Orphan branch
In the VBAToolkit repository, the _publication_ branch is an orphan one. This means that there is no parent relationship between _publication_ and other branches, including _master_. So the _publication_ branch may stay simple. _publication_ and _master_ are both tagged with publication version numbers. The _publication_ branch contains the VBAToolKit.xlam in the Delivery folder, and Documentation in the dedicated folder. Images for the Wiki are in the Images subfolder of Documentation folder.

An orphan branch was created with the command `git checkout --orphan publication`.

***
### Forks synchronisation
It is recommended to frequently synchronize your work with the *master* branch of the parent remote repository. Assuming that you created your own fork of *VBAToolkit* on GitHub, then cloned your fork locally on your system, and assuming you are working on a branch name *current-work*. The first thing to do is to declare the parent repository, for example under the name *upstream*: `git remote add upstream https://github.com/jpimbert/VBAToolKit.git`. Then you can synchronize your work with the *master* branch of the parent remote repository. Do it each time this *master* branch is modified: 

1. Complete your current incremental work and commit on the *current-work* branch and change your working space for your *master* branch with `git checkout master`
2. Synchronize your *master* branch with the parent remote repository with `git fetch upstream` then `git merge upstream/master`. Normally there is no or very few conflicts at this step (your *master* branch does not have to be a working branch, just a replicate of the parent remote master).
3. Return your working space to your working branch with `git checkout current-work`
4. Merge the *master* branch to your current work in order to complete it with the last up-to-date version of the code: `git merge master`
5. Complete the merge: recreate the Excel files with the merged source modules 
6. Resolve the conflicts: fix the conflicted modules in the Excel project then re-export the modules. 
7. Run all the Tests to finalize the conflict resolution, then Commit to inform Git that the conflicts were resolved.

**Recommandations**:
* don't wait to synchronize. Frequent synchronization is less work to do.

***
### *Rebase* an alternative to *Merge*
In order to keep the commit network as simpler as possible, it is recommended to:  
* Use *Merge* when pushing a completed work from a branch to the *master* branch. The commit chains of both branches are kept un changed, a new commit is added for the merge.
* Use *Rebase* when pulling the *master* branch to a branch for a work in progress. The commit chain of the *master* branch is unchanged, and the commit chain of the working branch is completely rewritten to start at the head of the *master* branch

To do a *rebase* type:

    git checkout master
    git pull                      ' get the last commit from remote repository
    git checkout myWork
    git rebase master

The rebase process can take a while. Since each commit is rebuilt, some conflicts may appear. You have to resolve them reindex the files modified and type `git rebase --continue` to continue the rebase process. You can abort the whole process with `git rebase --abort` or skip a specific commit with `git rebase --skip`.

**Caution** Avoid to rebase when binary files are involved in the commits to rebase.

***
### Keep local modification when switching between branches
If you are working on a branch, and you want to commit your local modifications to another branch, you can switch to this new branch and simultaneously merge your local modifications in it with `git checkout --merge -b <new-branch>`. This way your modifications will be applied to the branch \<new-branch\> (-b option is mandatory to create a new branch).

Another problem is to temporarily checkout to another existing branch but keep somewhere your current modifications that are not ready to be committed in your current branch. You can use the *stash* on your \<current-branch\>.

    git stash
    git checkout <another-branch>
        ------ Work on another branch
    git checkout <current-branch>
    git stash pop

***
### Get the previous version of a file

`git checkout <branch> -- <filePath>`

***
### Relocate a branch HEAD to another commit

We have to be on another branch to do this

    git branch -f <branch> <commit-number>`
    git push -f origin <branch>`

***
### Return to a version
1. Clone the project to local directory if he don't exist , ou if you have a problem with git GUI.
2. ##  cd.." project directory"
3.  choose the 'sha' commit that you wanna to delete it .
4.  tape this command ## `git revert sha -n `
5.  +- the update will be maded on local repository.
6. push code to server ## `git push` 
7.  commit change ## `git comit -m 'the message without space' -a`

***
### Git useful commands 

* `git status` to get change maded
* `git commit -m "message without space" -a` commit change and index files
* `git push` publish the new version
* `git remote prune origin` propagate the branch deletion from the remote origin to the local repository

***
### Remove commit

1. `git reset --hard HEAD~1`
2. `git push -f`

***
### Other remotes tracking
To follow a work performed on another remote which is a fork of the origin repository, we must declare the fork remote in our local repository and optionally create a branch if we want to commit our modifications: `git remote [-t <branch>] add <name> <url>`. \<name\> is the local name of the tracked remote repository, choose it at your convenience. \<url\> is the URL of the tracked remote repository. \<branch\> is the name of the branch created for the remote master branch tracking.

To follow and work on another branch of the same remote: `git checkout -b \<new-branch\> \<name\>/\<branch-to-follow\>`